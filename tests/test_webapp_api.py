from pathlib import Path
import shutil
from fastapi.testclient import TestClient
import openpyxl

from tpv_auto.webapp.app import create_app


def _make_clean_po_bytes(tmp_path: Path) -> bytes:
    dst = tmp_path / "po_clean.xlsx"
    shutil.copy2(r"D:\TPV\PO balance 2026.xlsx", dst)
    wb = openpyxl.load_workbook(dst)
    ws = wb["LỌC PO"]
    create_col = next(
        c for c in range(1, ws.max_column + 1) if str(ws.cell(3, c).value or "").strip().upper() == "CREATE_DATE"
    )
    for r in range(4, ws.max_row + 1):
        if ws.cell(r, 1).value is not None:
            ws.cell(r, 10).value = ws.cell(r, 14).value
        for c in range(15, create_col):
            ws.cell(r, c).value = None
        for c in range(create_col + 7, ws.max_column + 1):
            ws.cell(r, c).value = None
    wb.save(dst)
    wb.close()
    return dst.read_bytes()


def test_webapp_health_and_catalog_crud(tmp_path):
    app = create_app(bundled_dir=tmp_path / "bundled", jobs_root=tmp_path / "jobs")
    client = TestClient(app)

    r_home = client.get("/")
    assert r_home.status_code == 200
    assert "PIONEER TPV" in r_home.text

    r_health = client.get("/api/health")
    assert r_health.status_code == 200
    assert r_health.json()["catalog_count"] >= 100

    r_add = client.post(
        "/api/catalog/item",
        json={
            "part_no": "TEST-NEW-01",
            "part_name": "YOKE (TEST)",
            "spec": "20*20*5",
            "unit_weight_g": "45.5",
            "unit_price_usd": "0.1250",
            "std_pcs_per_ctn": 200,
        },
    )
    assert r_add.status_code == 200
    assert r_add.json()["action"] == "added"

    r_cat = client.get("/api/catalog")
    assert any(it["part_no"] == "TEST-NEW-01" for it in r_cat.json()["items"])


def test_webapp_inspect_preview_mismatch_and_generate_zip(tmp_path):
    app = create_app(bundled_dir=tmp_path / "bundled", jobs_root=tmp_path / "jobs")
    client = TestClient(app)

    po_bytes = _make_clean_po_bytes(tmp_path)
    kho_bytes = Path(r"D:\TPV\2026\202612\20261229\tpv 29.12.xlsm").read_bytes()
    kh_bytes = Path(
        r"D:\TPV\New PO\PO gửi khách hàng\Gửi KH\2026\202612\PIONEER TPV 2026.12.21 KH.xlsx"
    ).read_bytes()

    # 1. Auto-inspect warehouse file
    r_insp = client.post(
        "/api/inspect-file",
        data={"kind": "warehouse"},
        files={"file": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream")},
    )
    assert r_insp.status_code == 200
    assert r_insp.json()["detected_delivery_date"] == "2026-12-29"
    assert r_insp.json()["total_pcs"] == 266_600

    # 2. Preview with wrong date on KH schedule -> structured 422 error
    r_bad = client.post(
        "/api/preview",
        data={"delivery_date": "2026-12-28", "doc_date": "2026-12-25"},
        files={
            "po_balance": ("PO balance 2026.xlsx", po_bytes, "application/octet-stream"),
            "warehouse": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream"),
            "schedule": ("PIONEER TPV 2026.12.21 KH.xlsx", kh_bytes, "application/octet-stream"),
        },
    )
    assert r_bad.status_code == 422
    assert r_bad.json()["error_code"] == "QUANTITY_MISMATCH"
    assert len(r_bad.json()["details"]["diffs"]) > 0

    # 3. Valid preview for 2026-12-29
    r_prev = client.post(
        "/api/preview",
        data={"delivery_date": "2026-12-29", "doc_date": "2026-12-25"},
        files={
            "po_balance": ("PO balance 2026.xlsx", po_bytes, "application/octet-stream"),
            "warehouse": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream"),
            "schedule": ("PIONEER TPV 2026.12.21 KH.xlsx", kh_bytes, "application/octet-stream"),
        },
    )
    assert r_prev.status_code == 200
    assert r_prev.json()["summary"]["total_usd"] == "21939.13"

    # 4. Full generate + download ZIP and PDF
    r_gen = client.post(
        "/api/generate",
        data={"delivery_date": "2026-12-29", "doc_date": "2026-12-25"},
        files={
            "po_balance": ("PO balance 2026.xlsx", po_bytes, "application/octet-stream"),
            "warehouse": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream"),
            "schedule": ("PIONEER TPV 2026.12.21 KH.xlsx", kh_bytes, "application/octet-stream"),
        },
    )
    assert r_gen.status_code == 200
    gen_data = r_gen.json()
    job_id = gen_data["job_id"]

    r_zip = client.get(f"/api/jobs/{job_id}/zip")
    assert r_zip.status_code == 200
    assert r_zip.headers["content-type"] == "application/zip"
    assert len(r_zip.content) > 50_000

    r_pdf = client.get(f"/api/jobs/{job_id}/files/pdf?inline=1")
    assert r_pdf.status_code == 200
    assert r_pdf.content.startswith(b"%PDF")
