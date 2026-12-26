from __future__ import annotations

import argparse
import ctypes
import json
import os
from pathlib import Path
import shutil
import socket
import subprocess
import sys
import threading
import time
import urllib.request
import uvicorn

from tpv_auto.sandbox_service import ensure_bundled_dir, resolve_writable_app_data_dir
from tpv_auto.updater import cleanup_stale_old_executables
from tpv_auto.webapp.app import create_app

WINDOW_TITLE = "CustomsHub — Hệ Thống Chứng Từ Xuất Hàng"
APP_USER_MODEL_ID = "Vonmax.CustomsHub.TPV.1"
_STDIO_HANDLES: list = []
_LOOPBACK_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def resolve_app_icon_path(app_data_dir: Path | None = None) -> Path | None:
    """Resolve and persist a real on-disk .ico file for both dev and frozen (--onefile/--onedir) modes."""
    candidates: list[Path] = []
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            candidates.append(Path(getattr(sys, "_MEIPASS")) / "assets" / "app_icon.ico")
        exe_dir = Path(sys.executable).resolve().parent
        candidates.append(exe_dir / "app_icon.ico")
        candidates.append(exe_dir / "customshub_icon.ico")
    candidates.append(Path(__file__).resolve().parents[2] / "assets" / "app_icon.ico")

    src_ico = next((p for p in candidates if p.is_file()), None)
    if src_ico is None:
        return None

    if getattr(sys, "frozen", False):
        target_adata = app_data_dir or resolve_writable_app_data_dir()
        target_adata.mkdir(parents=True, exist_ok=True)
        persisted_ico = target_adata / "app_icon.ico"
        try:
            if not persisted_ico.is_file() or persisted_ico.stat().st_size != src_ico.stat().st_size:
                shutil.copy2(src_ico, persisted_ico)
            return persisted_ico
        except OSError:
            return src_ico
    return src_ico


def _apply_win32_window_icons(title: str, ico_path: Path | None) -> None:
    if sys.platform != "win32" or ico_path is None or not ico_path.is_file():
        return
    try:
        user32 = ctypes.windll.user32
        hwnd = user32.FindWindowW(None, title)
        if not hwnd:
            return
        IMAGE_ICON = 1
        LR_LOADFROMFILE = 0x0010
        WM_SETICON = 0x0080
        ICON_SMALL = 0
        ICON_BIG = 1
        h_small = user32.LoadImageW(None, str(ico_path), IMAGE_ICON, 16, 16, LR_LOADFROMFILE)
        h_big = user32.LoadImageW(None, str(ico_path), IMAGE_ICON, 48, 48, LR_LOADFROMFILE)
        if h_small:
            user32.SendMessageW(hwnd, WM_SETICON, ICON_SMALL, h_small)
        if h_big:
            user32.SendMessageW(hwnd, WM_SETICON, ICON_BIG, h_big)
    except Exception:
        pass


def ensure_windowed_stdio(log_dir: Path) -> Path:
    """Redirect None stdout/stderr in PyInstaller --noconsole mode to a UTF-8 log file."""
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / "desktop_app.log"
    if not log_file.exists():
        log_file.write_text("", encoding="utf-8")
    if sys.stdout is None or sys.stderr is None:
        fh = log_file.open("a", encoding="utf-8", buffering=1)
        _STDIO_HANDLES.append(fh)
        if sys.stdout is None:
            sys.stdout = fh
        if sys.stderr is None:
            sys.stderr = fh
    return log_file


def pick_server_port(preferred_port: int = 8765) -> int:
    if preferred_port > 0:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", preferred_port))
                return preferred_port
            except OSError:
                pass
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


class BackgroundUvicornServer:
    def __init__(self, app, port: int, host: str = "127.0.0.1") -> None:
        self.host = host
        self.port = port
        self.base_url = f"http://{host}:{port}"
        self._config = uvicorn.Config(
            app=app,
            host=host,
            port=port,
            log_config=None,
            access_log=False,
        )
        self._server = uvicorn.Server(self._config)
        self._thread = threading.Thread(target=self._server.run, name="tpv-uvicorn", daemon=True)

    def start(self, timeout_sec: float = 15.0) -> None:
        self._thread.start()
        deadline = time.monotonic() + timeout_sec
        health_url = f"{self.base_url}/api/health"
        last_err: Exception | None = None
        while time.monotonic() < deadline:
            remaining = deadline - time.monotonic()
            probe_timeout = min(5.0, max(1.0, remaining))
            try:
                with _LOOPBACK_OPENER.open(health_url, timeout=probe_timeout) as resp:
                    if resp.status == 200:
                        return
            except Exception as exc:
                last_err = exc
                if not self._thread.is_alive():
                    break
                time.sleep(0.1)
        raise RuntimeError(f"Embedded server did not become ready at {health_url}: {last_err}")

    def stop(self, timeout_sec: float = 5.0) -> None:
        self._server.should_exit = True
        if self._thread.is_alive():
            self._thread.join(timeout=timeout_sec)


def _focus_existing_window_if_running(app_data_dir: Path) -> bool:
    inst_file = app_data_dir / "desktop_instance.json"
    if not inst_file.is_file():
        return False
    try:
        info = json.loads(inst_file.read_text(encoding="utf-8"))
        port = int(info.get("port", 0))
        if port <= 0:
            return False
        with _LOOPBACK_OPENER.open(f"http://127.0.0.1:{port}/api/health", timeout=2.5) as resp:
            if resp.status != 200:
                return False
    except Exception:
        return False

    if sys.platform == "win32":
        try:
            user32 = ctypes.windll.user32
            hwnd = user32.FindWindowW(None, WINDOW_TITLE)
            if hwnd:
                user32.ShowWindow(hwnd, 9)  # SW_RESTORE
                user32.SetForegroundWindow(hwnd)
                return True
        except Exception:
            pass
    return False


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="CustomsHub Desktop Application")
    parser.add_argument(
        "--smoke-test",
        action="store_true",
        help="Mở cửa sổ kiểm tra khởi động tự động trong 2 giây rồi đóng sạch để kiểm định gói .exe",
    )
    args = parser.parse_args(argv)

    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_USER_MODEL_ID)
        except Exception:
            pass

    if getattr(sys, "frozen", False):
        cleanup_stale_old_executables(Path(sys.executable))

    app_data_dir = resolve_writable_app_data_dir()
    ensure_windowed_stdio(app_data_dir / "logs")
    icon_path = resolve_app_icon_path(app_data_dir=app_data_dir)

    if not args.smoke_test and _focus_existing_window_if_running(app_data_dir):
        return 0

    bundled_dir = ensure_bundled_dir(
        (app_data_dir / "bundled") if getattr(sys, "frozen", False) else None
    )
    jobs_dir = app_data_dir / "jobs"
    ledger_dir = app_data_dir / "po_ledger"

    window_holder: dict[str, object] = {"win": None}
    restart_state: dict[str, Path | None] = {"target_exe": None}

    def _schedule_restart(target_exe: Path) -> None:
        restart_state["target_exe"] = target_exe

        def _close_after_response() -> None:
            time.sleep(0.35)
            win = window_holder.get("win")
            if win is not None:
                try:
                    win.destroy()
                except Exception:
                    pass

        threading.Thread(target=_close_after_response, name="tpv-updater-restart", daemon=True).start()

    app = create_app(
        bundled_dir=bundled_dir,
        jobs_root=jobs_dir,
        ledger_dir=ledger_dir,
        app_data_dir=app_data_dir,
        icon_path=icon_path,
        restart_callback=_schedule_restart,
    )
    port = pick_server_port(0 if args.smoke_test else 8765)
    bg_server = BackgroundUvicornServer(app=app, port=port)
    bg_server.start(timeout_sec=20.0)

    inst_file = app_data_dir / "desktop_instance.json"
    if not args.smoke_test:
        inst_file.write_text(
            json.dumps({"pid": os.getpid(), "port": port, "url": bg_server.base_url}),
            encoding="utf-8",
        )

    try:
        import webview

        webview.settings["ALLOW_DOWNLOADS"] = True
        window = webview.create_window(
            title=WINDOW_TITLE,
            url=f"{bg_server.base_url}/",
            width=1440,
            height=900,
            min_size=(960, 640),
            text_select=True,
        )
        window_holder["win"] = window
        window.events.shown += lambda: _apply_win32_window_icons(WINDOW_TITLE, icon_path)

        icon_arg = str(icon_path) if icon_path is not None and icon_path.is_file() else None

        if args.smoke_test:
            def _smoke_worker(win) -> None:
                _apply_win32_window_icons(WINDOW_TITLE, icon_path)
                time.sleep(1.8)
                with _LOOPBACK_OPENER.open(f"{bg_server.base_url}/api/health", timeout=5.0) as resp:
                    health_payload = json.loads(resp.read().decode("utf-8"))
                title_js = win.evaluate_js("document.title")
                has_po_btn = bool(win.evaluate_js("Boolean(document.getElementById('btn-inspect-po'))"))
                has_update_btn = bool(win.evaluate_js("Boolean(document.getElementById('btn-check-update'))"))
                (app_data_dir / "smoke_test_ok.json").write_text(
                    json.dumps(
                        {
                            "ok": True,
                            "frozen": bool(getattr(sys, "frozen", False)),
                            "port": port,
                            "title": title_js,
                            "has_po_btn": has_po_btn,
                            "has_update_btn": has_update_btn,
                            "icon_exists": bool(icon_path and icon_path.is_file()),
                            "health": health_payload,
                        },
                        ensure_ascii=False,
                        indent=2,
                    ),
                    encoding="utf-8",
                )
                win.destroy()

            webview.start(_smoke_worker, window, gui="edgechromium", icon=icon_arg)
        else:
            webview.start(gui="edgechromium", icon=icon_arg)
    finally:
        if not args.smoke_test:
            inst_file.unlink(missing_ok=True)
        bg_server.stop()

    target_exe = restart_state.get("target_exe")
    if target_exe is not None and target_exe.is_file():
        subprocess.Popen([str(target_exe)], cwd=str(target_exe.parent))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
