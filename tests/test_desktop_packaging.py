import shutil
import sys
import time
from pathlib import Path
import httpx
from fastapi.testclient import TestClient

from tpv_auto.desktop import (
    BackgroundUvicornServer,
    ensure_windowed_stdio,
    pick_server_port,
)
from tpv_auto.po_ledger import append_new_pos_to_ledger, get_po_ledger_detail, init_po_ledger
from tpv_auto.sandbox_service import (
    ensure_bundled_dir,
    resolve_writable_app_data_dir,
)
from tpv_auto.webapp.app import create_app


def test_resolve_writable_app_data_dir_portable_and_fallback(tmp_path: Path):
    fake_exe = tmp_path / "portable_pkg" / "TPV_Chung_Tu.exe"
    fake_exe.parent.mkdir(parents=True)
    fake_exe.write_bytes(b"MZ")

    app_data = resolve_writable_app_data_dir(frozen=True, exe_path=fake_exe)
    assert app_data == fake_exe.parent / "app_data"
    assert app_data.is_dir()

    # Seed writable bundled dir from seed templates
    seeded = ensure_bundled_dir(app_data / "bundled")
    assert (seeded / "template_tong_hop.xlsx").is_file()
    assert (seeded / "template_hang_xuat.xlsx").is_file()
    assert (seeded / "Chữ ký Yokewin.png").is_file()


def test_background_uvicorn_server_runs_with_none_stdio_and_stops_cleanly(tmp_path: Path, monkeypatch):
    log_dir = tmp_path / "logs"
    monkeypatch.setattr(sys, "stdout", None)
    monkeypatch.setattr(sys, "stderr", None)

    log_file = ensure_windowed_stdio(log_dir)
    assert sys.stdout is not None
    assert sys.stderr is not None
    assert log_file.is_file()

    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    port = pick_server_port(preferred_port=0)
    srv = BackgroundUvicornServer(app=app, port=port)
    srv.start(timeout_sec=10.0)
    try:
        r = httpx.get(f"{srv.base_url}/api/health", timeout=5.0)
        assert r.status_code == 200
        assert r.json()["ok"] is True
        assert r.json()["catalog_count"] >= 100

        r_ui = httpx.get(f"{srv.base_url}/", timeout=5.0)
        assert r_ui.status_code == 200
        assert "PIONEER TPV" in r_ui.text
    finally:
        srv.stop()


def test_open_job_folder_endpoint_validation(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)

    r_bad = client.post("/api/jobs/../../evil/open-folder")
    assert r_bad.status_code in (400, 404)

    r_missing = client.post("/api/jobs/20261225_000000_deadbeef/open-folder")
    assert r_missing.status_code == 404


def test_background_server_starts_fast_with_full_14_sheet_po_balance_ledger(tmp_path: Path):
    """Regression test: loading full multi-sheet PO balance 2026.xlsx must not stall /api/health >1s on startup."""
    ledger_dir = tmp_path / "po_ledger"
    src_po = Path(r"D:\TPV\PO balance 2026.xlsx")
    src_new_po = Path(r"D:\TPV\New PO\PO HÀNG TUẦN\2026\202612\PO VONMAX 2026.12.21.xlsx")

    init_po_ledger(src_po, ledger_dir, source_filename="PO balance 2026.xlsx")
    append_new_pos_to_ledger(src_new_po, ledger_dir, source_filename="PO VONMAX 2026.12.21.xlsx")

    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=ledger_dir,
    )
    port = pick_server_port(preferred_port=0)
    srv = BackgroundUvicornServer(app=app, port=port)
    # Previously raised RuntimeError: Embedded server did not become ready at .../api/health: timed out
    srv.start(timeout_sec=5.0)
    try:
        t0 = time.perf_counter()
        r = httpx.get(f"{srv.base_url}/api/health", timeout=2.0)
        health_elapsed = time.perf_counter() - t0
        assert r.status_code == 200
        body = r.json()
        assert body["ok"] is True
        assert body["ledger_initialized"] is True
        assert body["catalog_count"] >= 100
        assert health_elapsed < 0.15

        t1 = time.perf_counter()
        detail = get_po_ledger_detail(ledger_dir)
        ledger_elapsed = time.perf_counter() - t1
        assert detail["initialized"] is True
        assert detail["total_po_rows"] == 339
        assert ledger_elapsed < 0.75
    finally:
        srv.stop()


def test_build_clean_preserves_existing_portable_app_data(tmp_path: Path):
    import importlib.util

    script_path = Path(__file__).resolve().parents[1] / "scripts" / "build_desktop_exe.py"
    spec = importlib.util.spec_from_file_location("build_desktop_exe", script_path)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)

    target_out = tmp_path / "dist" / "PIONEER_TPV_Chung_Tu"
    ledger_file = target_out / "app_data" / "po_ledger" / "active_po_balance.xlsx"
    old_exe = target_out / "PIONEER_TPV_Chung_Tu.exe"
    ledger_file.parent.mkdir(parents=True)
    ledger_file.write_bytes(b"PRECIOUS_PO_LEDGER_DATA")
    old_exe.write_bytes(b"OLD_EXE")

    with mod.preserve_app_data_during_clean(target_out):
        assert not target_out.exists()
        target_out.mkdir(parents=True)
        (target_out / "PIONEER_TPV_Chung_Tu.exe").write_bytes(b"NEW_EXE")

    assert (target_out / "PIONEER_TPV_Chung_Tu.exe").read_bytes() == b"NEW_EXE"
    assert ledger_file.is_file()
    assert ledger_file.read_bytes() == b"PRECIOUS_PO_LEDGER_DATA"


def test_desktop_window_launches_maximized_and_refocus_preserves_maximized_state(
    tmp_path: Path, monkeypatch
):
    import json
    import types
    from tpv_auto import desktop

    created_kwargs: dict[str, object] = {}

    class _FakeEventHook:
        def __init__(self) -> None:
            self.handlers: list = []

        def __iadd__(self, fn):
            self.handlers.append(fn)
            return self

    class _FakeEvents:
        def __init__(self) -> None:
            self.shown = _FakeEventHook()

    class _FakeWin:
        def __init__(self) -> None:
            self.events = _FakeEvents()

        def destroy(self) -> None:
            pass

    def _fake_create_window(**kwargs):
        created_kwargs.update(kwargs)
        return _FakeWin()

    fake_webview = types.SimpleNamespace(
        settings={},
        create_window=_fake_create_window,
        start=lambda *a, **kw: None,
    )
    monkeypatch.setitem(sys.modules, "webview", fake_webview)
    real_pick = desktop.pick_server_port
    real_focus = desktop._focus_existing_window_if_running
    monkeypatch.setattr(desktop, "resolve_writable_app_data_dir", lambda: tmp_path / "app_data")
    monkeypatch.setattr(desktop, "_focus_existing_window_if_running", lambda _ad: False)
    monkeypatch.setattr(desktop, "pick_server_port", lambda preferred_port=8765: real_pick(0))

    rc = desktop.main([])
    assert rc == 0
    assert created_kwargs.get("maximized") is True

    # Also verify _focus_existing_window_if_running uses SW_MAXIMIZE (3) when not minimized,
    # and SW_RESTORE (9) when minimized (IsIconic != 0)
    app_data = tmp_path / "focus_app_data"
    app_data.mkdir(parents=True, exist_ok=True)
    port = pick_server_port(preferred_port=0)
    srv = BackgroundUvicornServer(
        app=create_app(
            bundled_dir=tmp_path / "b",
            jobs_root=tmp_path / "j",
            ledger_dir=tmp_path / "l",
        ),
        port=port,
    )
    srv.start(timeout_sec=10.0)
    try:
        (app_data / "desktop_instance.json").write_text(
            json.dumps({"pid": 99999, "port": port, "url": srv.base_url}),
            encoding="utf-8",
        )
        show_calls: list[tuple[int, int]] = []

        class _FakeUser32:
            def __init__(self, iconic: int) -> None:
                self._iconic = iconic

            def FindWindowW(self, _cls, _title):
                return 12345

            def IsIconic(self, _hwnd):
                return self._iconic

            def ShowWindow(self, hwnd, cmd):
                show_calls.append((hwnd, cmd))
                return 1

            def SetForegroundWindow(self, _hwnd):
                return 1

        monkeypatch.setattr(desktop, "_focus_existing_window_if_running", real_focus)
        monkeypatch.setattr(desktop.ctypes, "windll", types.SimpleNamespace(user32=_FakeUser32(iconic=0)))
        assert real_focus(app_data) is True
        assert show_calls[-1] == (12345, 3)  # SW_MAXIMIZE, never un-maximizing via SW_RESTORE

        monkeypatch.setattr(desktop.ctypes, "windll", types.SimpleNamespace(user32=_FakeUser32(iconic=1)))
        assert real_focus(app_data) is True
        assert show_calls[-1] == (12345, 9)  # SW_RESTORE from taskbar minimize
    finally:
        srv.stop()
