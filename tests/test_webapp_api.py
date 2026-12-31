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


def test_desktop_pick_file_token_reads_latest_saved_disk_edits_without_failed_to_fetch(tmp_path):
    """Regression test: editing & saving Excel files in Excel/WPS AFTER selecting them in the app
    must read the freshly saved disk file on /api/preview and /api/generate instead of failing."""
    po_path = tmp_path / "po_clean.xlsx"
    po_path.write_bytes(_make_clean_po_bytes(tmp_path))

    wh_disk = tmp_path / "tpv 29.12.xlsm"
    shutil.copy2(r"D:\TPV\2026\202612\20261229\tpv 29.12.xlsm", wh_disk)

    hx_disk = tmp_path / "PIONEER TPV - hàng xuất 29.Dec.xlsx"
    shutil.copy2(r"D:\TPV\2026\202612\20261229\PIONEER TPV - hàng xuất 29.Dec.xlsx", hx_disk)

    # Corrupt hx_disk BEFORE picking it in the app (simulating stale old schedule quantities)
    wb_bad = openpyxl.load_workbook(hx_disk)
    ws_bad = wb_bad["HÀNG GIAO DO"]
    orig_b4 = ws_bad["B4"].value
    ws_bad["B4"].value = int(orig_b4) + 999
    wb_bad.save(hx_disk)
    wb_bad.close()

    pick_queue = [po_path, wh_disk, hx_disk]

    def _fake_picker(title: str = "") -> Path | None:
        return pick_queue.pop(0) if pick_queue else None

    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "ledger",
        pick_file_callback=_fake_picker,
    )
    client = TestClient(app)

    h = client.get("/api/health").json()
    assert h["native_file_dialog"] is True

    # 1. Pick PO ledger via desktop dialog & init
    p_po = client.post("/api/desktop/pick-file", data={"slot": "po_init"}).json()
    assert p_po["ok"] is True and p_po["cancelled"] is False
    r_init = client.post("/api/po-ledger/init", data={"file_token": p_po["token"]})
    assert r_init.status_code == 200 and r_init.json()["initialized"] is True

    # 2. Pick File 2 (warehouse) and File 3 (schedule with wrong qty) via desktop dialog
    p_wh = client.post("/api/desktop/pick-file", data={"slot": "warehouse"}).json()
    p_sc = client.post("/api/desktop/pick-file", data={"slot": "schedule"}).json()
    assert p_wh["token"] != p_sc["token"]

    r_insp = client.post(
        "/api/inspect-file",
        data={"kind": "warehouse", "file_token": p_wh["token"]},
    )
    assert r_insp.status_code == 200
    assert r_insp.json()["total_pcs"] == 266_600

    # First preview detects QUANTITY_MISMATCH (+999)
    r_mismatch = client.post(
        "/api/preview",
        data={
            "delivery_date": "2026-12-29",
            "doc_date": "2026-12-28",
            "warehouse_token": p_wh["token"],
            "schedule_token": p_sc["token"],
        },
    )
    assert r_mismatch.status_code == 422
    assert r_mismatch.json()["error_code"] == "QUANTITY_MISMATCH"

    # 3. User switches to Excel/WPS, fixes hx_disk and presses Ctrl+S WITHOUT re-picking in the app!
    wb_fix = openpyxl.load_workbook(hx_disk)
    ws_fix = wb_fix["HÀNG GIAO DO"]
    ws_fix["B4"].value = orig_b4
    wb_fix.save(hx_disk)
    wb_fix.close()

    # 4. User clicks Preview / Generate directly using the same tokens -> succeeds with fresh disk data!
    r_prev_ok = client.post(
        "/api/preview",
        data={
            "delivery_date": "2026-12-29",
            "doc_date": "2026-12-28",
            "warehouse_token": p_wh["token"],
            "schedule_token": p_sc["token"],
        },
    )
    assert r_prev_ok.status_code == 200, r_prev_ok.text
    assert r_prev_ok.json()["summary"]["total_pcs"] == 266_600
    assert r_prev_ok.json()["summary"]["total_usd"] == "21939.13"

    # Cancellation returns cancelled=True cleanly
    p_cancel = client.post("/api/desktop/pick-file", data={"slot": "warehouse"}).json()
    assert p_cancel == {"ok": True, "cancelled": True}

    # Unknown token returns clean 400 JSON error (never 500 or dropped connection)
    r_bad_tok = client.post(
        "/api/preview",
        data={"delivery_date": "2026-12-29", "warehouse_token": "invalid_token_999"},
    )
    assert r_bad_tok.status_code == 400
    assert r_bad_tok.json()["ok"] is False
