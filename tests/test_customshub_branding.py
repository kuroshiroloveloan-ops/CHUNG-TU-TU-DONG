import importlib.util
import re
from pathlib import Path
from fastapi.testclient import TestClient
from PIL import Image

from tpv_auto.desktop import WINDOW_TITLE
from tpv_auto.webapp.app import create_app


def _load_build_icon_module():
    script_path = Path(__file__).resolve().parents[1] / "scripts" / "build_icon.py"
    spec = importlib.util.spec_from_file_location("build_icon", script_path)
    assert spec and spec.loader
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def test_build_icon_generates_multisize_customshub_ico_with_opaque_inner_frame(tmp_path: Path):
    mod = _load_build_icon_module()
    assert hasattr(mod, "generate_customshub_icon"), "Expected generate_customshub_icon in scripts/build_icon.py"

    out_ico = tmp_path / "app_icon.ico"
    mod.generate_customshub_icon(out_ico)
    bundled_ico = Path(__file__).resolve().parents[1] / "assets" / "app_icon.ico"

    for ico_path in (out_ico, bundled_ico):
        assert ico_path.is_file() and ico_path.stat().st_size > 5_000
        with Image.open(ico_path) as im:
            assert im.format == "ICO"
            ico_sizes = set(im.info.get("sizes", set()))
            assert {(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)}.issubset(ico_sizes)
            rgba = im.convert("RGBA")
            assert rgba.size == (256, 256)
            # Corners outside rounded badge must be transparent
            assert rgba.getpixel((2, 2))[3] == 0
            # Inner glass frame (~x=20, y=128) and interior (~x=40, y=128) must remain 100% opaque (alpha == 255)
            assert rgba.getpixel((20, 128))[3] == 255, f"Semi-transparent groove at inner frame in {ico_path}"
            assert rgba.getpixel((40, 128))[3] == 255
            # Bottom-right export arrow badge (~x=184, y=180) must carry warm amber tones
            amber_hits = 0
            for y in range(150, 225):
                for x in range(150, 225):
                    r, g, b, a = rgba.getpixel((x, y))
                    if a > 200 and r > 200 and 110 <= g <= 190 and b < 60:
                        amber_hits += 1
            assert amber_hits >= 80, f"Expected amber export badge pixels in {ico_path}, got {amber_hits}"


def test_window_and_fastapi_titles_use_customshub_branding(tmp_path: Path):
    expected_title = "CustomsHub — Hệ Thống Chứng Từ Xuất Hàng"
    assert WINDOW_TITLE == expected_title

    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    assert app.title == expected_title


def test_topbar_renders_customshub_svg_logo_and_active_customer_profile_badge(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)
    res = client.get("/")
    assert res.status_code == 200
    html = res.text

    assert "<title>CustomsHub — Hệ Thống Chứng Từ Xuất Hàng</title>" in html
    assert '<link rel="icon"' in html

    # Brand mark must render inline SVG vector logo with explicit xmlns and clean concentric circles
    mark_match = re.search(r'<div class="brand-mark"[^>]*>(.*?)</div>', html, flags=re.DOTALL)
    assert mark_match is not None
    mark_inner = mark_match.group(1).strip()
    assert "<svg" in mark_inner
    assert 'xmlns="http://www.w3.org/2000/svg"' in mark_inner
    assert 'paint-order="stroke"' not in mark_inner
    assert mark_inner != "TPV"

    # Platform title, subtitle, and scoped active customer profile badge
    assert "CustomsHub — Hệ Thống Chứng Từ Xuất Hàng" in html
    assert "Tự động hóa Hồ sơ Hải quan · Sổ Cái PO FIFO · Đa khách hàng" in html
    badge_match = re.search(r'<span[^>]*id="active-profile-badge"[^>]*>(.*?)</span>', html, flags=re.DOTALL)
    assert badge_match is not None
    assert "Hồ sơ đang mở:" in badge_match.group(1)
    assert "PIONEER TPV" in badge_match.group(1)


def test_resolve_app_icon_path_handles_dev_and_onefile_meipass(tmp_path: Path, monkeypatch):
    import sys
    from tpv_auto.desktop import resolve_app_icon_path

    dev_ico = resolve_app_icon_path()
    assert dev_ico is not None and dev_ico.is_file()

    fake_meipass = tmp_path / "_MEI_ICON"
    (fake_meipass / "assets").mkdir(parents=True)
    (fake_meipass / "assets" / "app_icon.ico").write_bytes(dev_ico.read_bytes())

    app_data_dir = tmp_path / "app_data"
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "_MEIPASS", str(fake_meipass), raising=False)

    frozen_ico = resolve_app_icon_path(app_data_dir=app_data_dir)
    assert frozen_ico is not None and frozen_ico.is_file()
    assert frozen_ico == app_data_dir / "app_icon.ico"
