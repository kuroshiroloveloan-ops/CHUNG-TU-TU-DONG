from __future__ import annotations

import argparse
import contextlib
from pathlib import Path
import re
import shutil
import subprocess
import sys
import time
import uuid
import PyInstaller.__main__


def _stop_running_app_if_needed(exe_name: str) -> None:
    if sys.platform != "win32":
        return
    res = subprocess.run(
        ["taskkill", "/IM", exe_name, "/T", "/F"],
        capture_output=True,
        text=True,
        check=False,
    )
    if res.returncode == 0:
        time.sleep(0.8)


@contextlib.contextmanager
def stamp_package_version(init_path: Path, version: str | None):
    """Temporarily stamp __version__ in src/tpv_auto/__init__.py during PyInstaller builds."""
    clean_ver = (version or "").strip().lstrip("vV")
    if not clean_ver:
        yield
        return
    original_text = init_path.read_text(encoding="utf-8")
    updated_text, count = re.subn(
        r'__version__\s*=\s*"[^"]*"',
        f'__version__ = "{clean_ver}"',
        original_text,
        count=1,
    )
    if count == 0:
        raise ValueError(f"Could not locate __version__ assignment in {init_path}")
    init_path.write_text(updated_text, encoding="utf-8")
    try:
        yield
    finally:
        init_path.write_text(original_text, encoding="utf-8")


@contextlib.contextmanager
def preserve_app_data_during_clean(target_out: Path):
    """Preserve portable app_data/ across PyInstaller --onedir clean rebuilds."""
    existing_app_data = target_out / "app_data"
    stash_dir: Path | None = None
    if existing_app_data.is_dir():
        stash_dir = target_out.parent / f".preserve_app_data_{uuid.uuid4().hex[:8]}"
        if stash_dir.exists():
            shutil.rmtree(stash_dir)
        shutil.copytree(str(existing_app_data), str(stash_dir), dirs_exist_ok=True)
    try:
        if target_out.exists():
            shutil.rmtree(target_out)
        yield
    finally:
        if stash_dir is not None and stash_dir.is_dir():
            target_out.mkdir(parents=True, exist_ok=True)
            restored = target_out / "app_data"
            shutil.copytree(str(stash_dir), str(restored), dirs_exist_ok=True)
            shutil.rmtree(stash_dir, ignore_errors=True)


def _common_pyinstaller_args(
    proj: Path,
    dist_dir: Path,
    build_dir: Path,
    exe_stem: str,
    mode_flag: str,
) -> list[str]:
    return [
        str(proj / "desktop_launcher.py"),
        "--noconfirm",
        "--clean",
        mode_flag,
        "--noconsole",
        f"--name={exe_stem}",
        f"--distpath={dist_dir}",
        f"--workpath={build_dir}",
        f"--specpath={build_dir}",
        f"--icon={proj / 'assets' / 'app_icon.ico'}",
        f"--paths={proj / 'src'}",
        f"--add-data={proj / 'assets' / 'bundled'};assets/bundled",
        f"--add-data={proj / 'assets' / 'app_icon.ico'};assets",
        f"--add-data={proj / 'src' / 'tpv_auto' / 'webapp' / 'static'};tpv_auto/webapp/static",
        "--collect-all=webview",
        "--collect-all=pythonnet",
        "--collect-all=clr_loader",
        "--hidden-import=pythoncom",
        "--hidden-import=pywintypes",
        "--hidden-import=win32com.client",
        "--hidden-import=win32timezone",
        "--hidden-import=multipart",
        "--hidden-import=python_multipart",
        "--exclude-module=pytest",
        "--exclude-module=tkinter",
    ]


def get_onefile_pyinstaller_args(
    proj: Path,
    dist_dir: Path,
    build_dir: Path,
    exe_stem: str = "CustomsHub-TPV",
) -> list[str]:
    return _common_pyinstaller_args(
        proj=proj,
        dist_dir=dist_dir,
        build_dir=build_dir,
        exe_stem=exe_stem,
        mode_flag="--onefile",
    )


def build_onefile(exe_stem: str = "CustomsHub-TPV", version: str | None = None) -> Path:
    proj = Path(__file__).resolve().parents[1]
    init_file = proj / "src" / "tpv_auto" / "__init__.py"
    release_dir = proj / "dist" / "release"
    build_dir = proj / "build" / "onefile"
    release_dir.mkdir(parents=True, exist_ok=True)
    build_dir.mkdir(parents=True, exist_ok=True)

    exe_path = release_dir / f"{exe_stem}.exe"
    if exe_path.exists():
        exe_path.unlink()

    args = get_onefile_pyinstaller_args(
        proj=proj,
        dist_dir=release_dir,
        build_dir=build_dir,
        exe_stem=exe_stem,
    )
    with stamp_package_version(init_file, version):
        PyInstaller.__main__.run(args)

    if not exe_path.is_file():
        raise FileNotFoundError(f"Single-file build failed: {exe_path} was not created")

    size_mb = exe_path.stat().st_size / (1024 * 1024)
    print(f"SUCCESS: Built standalone single-file desktop app at {exe_path} ({size_mb:.2f} MB)")
    return exe_path


def build(version: str | None = None) -> Path:
    proj = Path(__file__).resolve().parents[1]
    init_file = proj / "src" / "tpv_auto" / "__init__.py"
    dist_dir = proj / "dist"
    build_dir = proj / "build"
    app_name = "PIONEER_TPV_Chung_Tu"
    _stop_running_app_if_needed(f"{app_name}.exe")

    target_out = dist_dir / app_name
    args = _common_pyinstaller_args(
        proj=proj,
        dist_dir=dist_dir,
        build_dir=build_dir,
        exe_stem=app_name,
        mode_flag="--onedir",
    )
    with stamp_package_version(init_file, version), preserve_app_data_during_clean(target_out):
        PyInstaller.__main__.run(args)

    exe_path = target_out / f"{app_name}.exe"
    if not exe_path.is_file():
        raise FileNotFoundError(f"Build failed: {exe_path} was not created")

    src_ico = proj / "assets" / "app_icon.ico"
    if src_ico.is_file():
        shutil.copy2(src_ico, target_out / "app_icon.ico")
        shutil.copy2(src_ico, target_out / "customshub_icon.ico")

    readme = target_out / "HUONG_DAN_SU_DUNG_PORTABLE.txt"
    readme.write_text(
        "CUSTOMSHUB — HỆ THỐNG TỰ ĐỘNG HÓA CHỨNG TỪ XUẤT HÀNG (BẢN WINDOWS)\n"
        "=====================================================================\n\n"
        "1. CÁCH CHẠY PHẦN MỀM:\n"
        "   - Bấm đúp vào file: PIONEER_TPV_Chung_Tu.exe\n"
        "   - Phần mềm mở bằng cửa sổ Windows riêng (không cần trình duyệt, không hiện màn hình đen).\n"
        "   - Đóng cửa sổ (nút X) để thoát hoàn toàn phần mềm.\n\n"
        "2. DỮ LIỆU SỔ CÁI TỒN PO & LỊCH SỬ:\n"
        "   - Toàn bộ Sổ Cái Tồn PO, bản sao lưu hoàn tác, danh mục mã hàng và các bộ chứng từ đã xuất\n"
        "     được lưu tự động trong thư mục con 'app_data' nằm ngay cạnh file .exe này.\n\n"
        "3. KHI COPY SANG MÁY TÍNH KHÁC:\n"
        "   - Copy nguyên cả thư mục 'PIONEER_TPV_Chung_Tu' này sang máy Windows 10/11 khác.\n"
        "   - Máy tính mới chỉ cần có sẵn WPS Office hoặc Microsoft Excel (để tính công thức & đóng dấu PDF)\n"
        "     là mở PIONEER_TPV_Chung_Tu.exe chạy ngay, không cần cài Python.\n",
        encoding="utf-8",
    )
    print(f"SUCCESS: Built portable desktop app at {exe_path}")
    return exe_path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build CustomsHub TPV Windows Desktop executable")
    parser.add_argument(
        "--onefile",
        action="store_true",
        help="Đóng gói thành 1 file .exe độc lập duy nhất (dist/release/CustomsHub-TPV.exe)",
    )
    parser.add_argument(
        "--name",
        default="CustomsHub-TPV",
        help="Tên file .exe đầu ra khi dùng --onefile",
    )
    parser.add_argument(
        "--version",
        default="",
        help="Số phiên bản nhúng vào gói .exe (ví dụ: 1.0.2)",
    )
    parsed = parser.parse_args(argv)
    if parsed.onefile:
        build_onefile(exe_stem=parsed.name, version=parsed.version or None)
    else:
        build(version=parsed.version or None)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
