from __future__ import annotations

import hashlib
import importlib.util
from pathlib import Path
import sys

from fastapi.testclient import TestClient
import pytest

from tpv_auto.updater import (
    UpdaterError,
    atomic_swap_running_executable,
    cleanup_stale_old_executables,
    is_newer_version,
    parse_github_release_payload,
    parse_version_tuple,
    verify_downloaded_pe_bytes,
)
from tpv_auto.webapp.app import create_app


def test_parse_version_and_compare_tags():
    assert parse_version_tuple("1.0.0") == (1, 0, 0, 0)
    assert parse_version_tuple("v1.0.2") == (1, 0, 2, 0)
    assert parse_version_tuple("V1.2.3.4-beta1") == (1, 2, 3, 4)
    assert parse_version_tuple("invalid") is None

    assert is_newer_version("1.0.0", "v1.0.2") is True
    assert is_newer_version("v1.0.2", "v1.0.2") is False
    assert is_newer_version("1.0.5", "v1.0.2") is False


def test_parse_github_release_payload_extracts_exe_asset_and_sha256():
    sample_sha = "b44642afd920c0a8db8962e8285e8b6bf6d25cd542a53a56c9678540f4a81251"
    payload = {
        "tag_name": "v1.0.4",
        "name": "CustomsHub — Chứng Từ Xuất Hàng PIONEER TPV v1.0.4",
        "html_url": "https://github.com/kuroshiroloveloan-ops/CHUNG-TU-TU-DONG/releases/tag/v1.0.4",
        "published_at": "2026-12-26T08:00:00Z",
        "body": f"### Kiểm tra toàn vẹn file (`SHA-256`):\n- `CustomsHub-TPV.exe`: `{sample_sha.upper()}`\n",
        "assets": [
            {
                "name": "CustomsHub-TPV.exe",
                "size": 31457280,
                "url": "https://api.github.com/repos/kuroshiroloveloan-ops/CHUNG-TU-TU-DONG/releases/assets/999",
                "browser_download_url": "https://github.com/kuroshiroloveloan-ops/CHUNG-TU-TU-DONG/releases/download/v1.0.4/CustomsHub-TPV.exe",
            }
        ],
    }
    info = parse_github_release_payload(payload)
    assert info["tag_name"] == "v1.0.4"
    assert info["asset_name"] == "CustomsHub-TPV.exe"
    assert info["asset_size"] == 31457280
    assert info["expected_sha256"] == sample_sha
    assert info["download_url"].endswith("/CustomsHub-TPV.exe")
    assert info["api_asset_url"].endswith("/assets/999")


def test_verify_downloaded_pe_bytes_checks_mz_header_size_and_sha256():
    good_bytes = b"MZ" + (b"\x90" * 2048)
    good_sha = hashlib.sha256(good_bytes).hexdigest()

    verify_downloaded_pe_bytes(good_bytes, min_bytes=1024, expected_sha256=good_sha)

    with pytest.raises(UpdaterError, match="PE|định dạng"):
        verify_downloaded_pe_bytes(b"<!DOCTYPE html>Error", min_bytes=10)

    with pytest.raises(UpdaterError, match="kích thước|gián đoạn"):
        verify_downloaded_pe_bytes(b"MZ123", min_bytes=1024)

    with pytest.raises(UpdaterError, match="SHA-256"):
        verify_downloaded_pe_bytes(good_bytes, min_bytes=1024, expected_sha256="0" * 64)


def test_atomic_swap_executable_preserves_app_data_and_cleans_old(tmp_path: Path):
    install_dir = tmp_path / "CustomsHubDir"
    ledger_file = install_dir / "app_data" / "po_ledger" / "active_po_balance.xlsx"
    ledger_file.parent.mkdir(parents=True)
    ledger_file.write_bytes(b"PRECIOUS_LIVE_PO_LEDGER")

    current_exe = install_dir / "CustomsHub-TPV.exe"
    current_exe.write_bytes(b"MZ_OLD_BINARY_V1")

    staged_exe = tmp_path / "downloaded_v2.exe"
    staged_exe.write_bytes(b"MZ_NEW_BINARY_V2")

    backup_exe = atomic_swap_running_executable(current_exe, staged_exe)
    assert current_exe.read_bytes() == b"MZ_NEW_BINARY_V2"
    assert backup_exe.is_file()
    assert backup_exe.read_bytes() == b"MZ_OLD_BINARY_V1"
    assert ledger_file.read_bytes() == b"PRECIOUS_LIVE_PO_LEDGER"

    cleanup_stale_old_executables(current_exe)
    assert not backup_exe.exists()
    assert current_exe.read_bytes() == b"MZ_NEW_BINARY_V2"


def test_updater_api_and_ui_contract_check_token_and_apply(tmp_path: Path, monkeypatch):
    import tpv_auto.updater as updater_mod

    fake_new_exe = b"MZ" + (b"\x00" * 4096)
    fake_sha = hashlib.sha256(fake_new_exe).hexdigest()

    def _fake_fetch_latest(repo_slug=None):
        return {
            "tag_name": "v9.9.9",
            "release_title": "CustomsHub v9.9.9",
            "html_url": "https://github.com/kuroshiroloveloan-ops/CHUNG-TU-TU-DONG/releases/tag/v9.9.9",
            "published_at": "2026-12-26T09:00:00Z",
            "asset_name": "CustomsHub-TPV.exe",
            "asset_size": len(fake_new_exe),
            "download_url": "https://example.invalid/CustomsHub-TPV.exe",
            "api_asset_url": "https://api.example.invalid/assets/1",
            "expected_sha256": fake_sha,
            "body": "Test release notes",
        }

    def _fake_download(release_info, dst_dir, min_bytes=1024):
        out = dst_dir / "CustomsHub-TPV.exe.download"
        out.write_bytes(fake_new_exe)
        return out

    monkeypatch.setattr(updater_mod, "fetch_latest_github_release", _fake_fetch_latest)
    monkeypatch.setattr(updater_mod, "download_verified_release_exe", _fake_download)

    restarted_targets: list[Path] = []
    app_data_dir = tmp_path / "app_data"
    app = create_app(
        bundled_dir=app_data_dir / "bundled",
        jobs_root=app_data_dir / "jobs",
        ledger_dir=app_data_dir / "po_ledger",
        app_data_dir=app_data_dir,
        restart_callback=lambda exe_p: restarted_targets.append(exe_p),
    )
    client = TestClient(app)

    # 1. UI HTML contract (clean 1-click dialog WITHOUT GitHub token clutter)
    html = client.get("/").text
    assert 'id="btn-check-update"' in html
    assert 'id="updater-dialog"' in html
    assert 'id="version-badge"' in html
    assert "updater-token-details" not in html
    assert "input-github-token" not in html
    assert "btn-save-github-token" not in html

    # 2. Health includes version & app icon route serves real .ico bytes
    h = client.get("/api/health").json()
    assert h["ok"] is True
    assert "version" in h

    ico_resp = client.get("/api/app-icon.ico")
    assert ico_resp.status_code == 200
    assert len(ico_resp.content) > 5_000

    # 3. Check for update detects v9.9.9 > current
    chk = client.get("/api/updater/check").json()
    assert chk["ok"] is True
    assert chk["update_available"] is True
    assert chk["latest"]["tag_name"] == "v9.9.9"

    # 4. Token endpoint must not exist anymore
    tok_res = client.post("/api/updater/token", json={"github_token": "ghp_testtoken123"})
    assert tok_res.status_code == 404

    # 5. Guard against overwriting python.exe when not frozen
    monkeypatch.setattr(sys, "frozen", False, raising=False)
    dev_apply = client.post("/api/updater/apply")
    assert dev_apply.status_code == 409
    assert dev_apply.json()["ok"] is False

    # 6. Frozen mode performs atomic swap, preserves app_data, and triggers restart callback
    fake_running_exe = tmp_path / "CustomsHub-TPV.exe"
    fake_running_exe.write_bytes(b"MZ_OLD_FROZEN")
    precious = app_data_dir / "po_ledger" / "active_po_balance.xlsx"
    precious.parent.mkdir(parents=True, exist_ok=True)
    precious.write_bytes(b"DO_NOT_LOSE_LEDGER")

    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", str(fake_running_exe), raising=False)

    frozen_apply = client.post("/api/updater/apply")
    assert frozen_apply.status_code == 200, frozen_apply.text
    body = frozen_apply.json()
    assert body["ok"] is True
    assert body["updated_to"] == "v9.9.9"
    assert fake_running_exe.read_bytes() == fake_new_exe
    assert precious.read_bytes() == b"DO_NOT_LOSE_LEDGER"
    assert restarted_targets == [fake_running_exe.resolve()]


def test_build_script_stamp_package_version_restores_cleanly(tmp_path: Path):
    script_path = Path(__file__).resolve().parents[1] / "scripts" / "build_desktop_exe.py"
    spec = importlib.util.spec_from_file_location("build_desktop_exe", script_path)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)

    fake_init = tmp_path / "__init__.py"
    original = '"""Pkg."""\n\n__all__ = ["__version__"]\n__version__ = "1.0.0"\n'
    fake_init.write_text(original, encoding="utf-8")

    with mod.stamp_package_version(fake_init, "v1.0.8"):
        assert '__version__ = "1.0.8"' in fake_init.read_text(encoding="utf-8")

    assert fake_init.read_text(encoding="utf-8") == original
