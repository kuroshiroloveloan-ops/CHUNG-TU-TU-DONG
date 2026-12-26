from __future__ import annotations

import importlib.util
from pathlib import Path
import sys

from tpv_auto.sandbox_service import (
    ensure_bundled_dir,
    get_seed_bundled_dir,
    resolve_writable_app_data_dir,
)


def _load_build_script():
    script_path = Path(__file__).resolve().parents[1] / "scripts" / "build_desktop_exe.py"
    spec = importlib.util.spec_from_file_location("build_desktop_exe", script_path)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def test_onefile_pyinstaller_args_bundle_runtime_and_ui_without_user_app_data(tmp_path: Path):
    proj_root = Path(__file__).resolve().parents[1]
    out_dir = tmp_path / "release"
    work_dir = tmp_path / "build_onefile"

    mod = _load_build_script()
    args = mod.get_onefile_pyinstaller_args(
        proj=proj_root,
        dist_dir=out_dir,
        build_dir=work_dir,
        exe_stem="CustomsHub-TPV",
    )

    assert "--onefile" in args
    assert "--noconsole" in args
    assert "--onedir" not in args
    assert "--name=CustomsHub-TPV" in args
    assert f"--distpath={out_dir}" in args

    add_data_args = [a for a in args if a.startswith("--add-data=")]
    assert any("assets/bundled" in a.replace("\\", "/") for a in add_data_args)
    assert any("tpv_auto/webapp/static" in a.replace("\\", "/") for a in add_data_args)
    assert any("app_icon.ico" in a for a in add_data_args)
    # Must never bundle live app_data (PO ledger or previous jobs) into the release binary
    assert not any("app_data" in a for a in add_data_args)


def test_onefile_runtime_reads_seed_from_meipass_and_persists_app_data_next_to_exe(
    tmp_path: Path, monkeypatch
):
    fake_meipass = tmp_path / "_MEI99999"
    meipass_bundled = fake_meipass / "assets" / "bundled"
    meipass_bundled.mkdir(parents=True)
    for fname in ("template_tong_hop.xlsx", "template_hang_xuat.xlsx", "Chữ ký Yokewin.png"):
        (meipass_bundled / fname).write_bytes(f"SEED:{fname}".encode("utf-8"))

    downloads_dir = tmp_path / "UserDownloads"
    downloads_dir.mkdir(parents=True)
    downloaded_exe = downloads_dir / "CustomsHub-TPV.exe"
    downloaded_exe.write_bytes(b"MZ")

    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "_MEIPASS", str(fake_meipass), raising=False)
    monkeypatch.setattr(sys, "executable", str(downloaded_exe), raising=False)

    seed_dir = get_seed_bundled_dir()
    assert seed_dir == meipass_bundled

    app_data_dir = resolve_writable_app_data_dir()
    assert app_data_dir == downloads_dir / "app_data"
    assert fake_meipass not in app_data_dir.parents

    seeded = ensure_bundled_dir(app_data_dir / "bundled")
    assert (seeded / "Chữ ký Yokewin.png").read_bytes() == "SEED:Chữ ký Yokewin.png".encode("utf-8")
