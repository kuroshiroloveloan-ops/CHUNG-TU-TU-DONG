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


def test_po_ledger_api_lifecycle_and_readonly_reconcile(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)

    # Uninitialized state
    r0 = client.get("/api/po-ledger")
    assert r0.status_code == 200
    assert r0.json()["initialized"] is False

    kho_bytes = Path(r"D:\TPV\2026\202612\20261229\tpv 29.12.xlsm").read_bytes()
    r_no_ledger = client.post(
        "/api/preview",
        data={"delivery_date": "2026-12-29", "doc_date": "2026-12-25"},
        files={"warehouse": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream")},
    )
    assert r_no_ledger.status_code == 400
    assert r_no_ledger.json()["error_code"] == "LEDGER_NOT_INITIALIZED"

    # 1. Init from CU (21.DEC)
    cu_bytes = Path(r"D:\TPV\PO Balance\2026\202612\PO BALANCE VONMAX 21.DEC.xlsx").read_bytes()
    r_init = client.post(
        "/api/po-ledger/init",
        files={"file": ("PO BALANCE VONMAX 21.DEC.xlsx", cu_bytes, "application/octet-stream")},
    )
    assert r_init.status_code == 200
    assert r_init.json()["total_po_rows"] == 268

    # 2. Append 71 new POs
    new_po_bytes = Path(r"D:\TPV\New PO\PO HÀNG TUẦN\2026\202612\PO VONMAX 2026.12.21.xlsx").read_bytes()
    r_app = client.post(
        "/api/po-ledger/append-new",
        files={"file": ("PO VONMAX 2026.12.21.xlsx", new_po_bytes, "application/octet-stream")},
    )
    assert r_app.status_code == 200
    assert r_app.json()["added_count"] == 71
    assert r_app.json()["skipped_existing_count"] == 0

    # 3. Manual edit & manual add
    r_edit = client.post(
        "/api/po-ledger/manual-edit",
        json={
            "po_num": "185682501",
            "item": "JKYC2003-A/VI",
            "new_balance": 289,
            "note": "Tăng +200 tạm mở tờ khai sớm",
        },
    )
    assert r_edit.status_code == 200
    assert r_edit.json()["delta_pcs"] == 200

    r_add = client.post(
        "/api/po-ledger/manual-add",
        json={
            "po_num": "186999888",
            "item": "JKYC2003-A/VI",
            "balance_pcs": 500,
            "note": "PO mới tạm",
        },
    )
    assert r_add.status_code == 200

    # 4. Reconcile against 21.DEC (auto-detecting 2026-12-21 from filename when cutoff_date omitted)
    r_rec = client.post(
        "/api/po-ledger/reconcile",
        files={"file": ("PO BALANCE VONMAX 21.DEC.xlsx", cu_bytes, "application/octet-stream")},
    )
    assert r_rec.status_code == 200
    rec_json = r_rec.json()
    assert rec_json["cutoff_date"] == "2026-12-21"
    assert rec_json["summary"]["match_count"] == 267
    assert rec_json["summary"]["mismatch_count"] == 1
    assert rec_json["summary"]["only_in_app_count"] == 72

    # 5. Undo twice & export Excel
    assert client.post("/api/po-ledger/undo").status_code == 200
    assert client.post("/api/po-ledger/undo").status_code == 200
    det = client.get("/api/po-ledger").json()
    row_185 = next(r for r in det["rows"] if r["po_num"] == "185682501")
    assert row_185["current_balance"] == 89

    r_exp = client.get("/api/po-ledger/export")
    assert r_exp.status_code == 200
    assert len(r_exp.content) > 10_000


def test_inspect_detail_and_atomic_ledger_deduction_on_generate(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)

    po_bytes = _make_clean_po_bytes(tmp_path)
    kho_bytes = Path(r"D:\TPV\2026\202612\20261229\tpv 29.12.xlsm").read_bytes()
    kh_bytes = Path(
        r"D:\TPV\New PO\PO gửi khách hàng\Gửi KH\2026\202612\PIONEER TPV 2026.12.21 KH.xlsx"
    ).read_bytes()

    # Detailed file inspection for File 2 and File 3
    r_wh = client.post(
        "/api/inspect-file",
        data={"kind": "warehouse"},
        files={"file": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream")},
    )
    assert r_wh.status_code == 200
    assert len(r_wh.json()["rows"]) == r_wh.json()["total_rows"]

    r_sc = client.post(
        "/api/inspect-file",
        data={"kind": "schedule"},
        files={"file": ("PIONEER TPV 2026.12.21 KH.xlsx", kh_bytes, "application/octet-stream")},
    )
    assert r_sc.status_code == 200
    assert len(r_sc.json()["rows"]) >= 26

    # Init ledger
    r_init = client.post(
        "/api/po-ledger/init",
        files={"file": ("PO balance 2026.xlsx", po_bytes, "application/octet-stream")},
    )
    assert r_init.status_code == 200
    pcs_before = r_init.json()["total_remaining_pcs"]

    # Failed generate (mismatch on wrong date 2026-12-28) MUST NOT mutate active ledger
    r_fail = client.post(
        "/api/generate",
        data={"delivery_date": "2026-12-28", "doc_date": "2026-12-25"},
        files={
            "warehouse": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream"),
            "schedule": ("PIONEER TPV 2026.12.21 KH.xlsx", kh_bytes, "application/octet-stream"),
        },
    )
    assert r_fail.status_code == 422
    assert client.get("/api/po-ledger").json()["total_remaining_pcs"] == pcs_before

    # Valid preview without po_balance file MUST NOT mutate active ledger
    r_prev = client.post(
        "/api/preview",
        data={"delivery_date": "2026-12-29", "doc_date": "2026-12-25"},
        files={
            "warehouse": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream"),
            "schedule": ("PIONEER TPV 2026.12.21 KH.xlsx", kh_bytes, "application/octet-stream"),
        },
    )
    assert r_prev.status_code == 200
    assert r_prev.json()["summary"]["total_usd"] == "21939.13"
    assert client.get("/api/po-ledger").json()["total_remaining_pcs"] == pcs_before

    # Valid generate without po_balance file MUST deduct 266,600 pcs atomically into active ledger
    r_gen = client.post(
        "/api/generate",
        data={"delivery_date": "2026-12-29", "doc_date": "2026-12-25"},
        files={
            "warehouse": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream"),
            "schedule": ("PIONEER TPV 2026.12.21 KH.xlsx", kh_bytes, "application/octet-stream"),
        },
    )
    assert r_gen.status_code == 200
    after_ledger = client.get("/api/po-ledger").json()
    assert after_ledger["total_remaining_pcs"] == pcs_before - 266_600
    assert "2026-12-29" in after_ledger["deducted_dates"]


def test_zero_byte_po_balance_upload_rejected_without_mutating_active_ledger(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)

    cu_bytes = Path(r"D:\TPV\PO Balance\2026\202612\PO BALANCE VONMAX 21.DEC.xlsx").read_bytes()
    kho_bytes = Path(r"D:\TPV\2026\202612\20261229\tpv 29.12.xlsm").read_bytes()
    r_init = client.post(
        "/api/po-ledger/init",
        files={"file": ("PO BALANCE VONMAX 21.DEC.xlsx", cu_bytes, "application/octet-stream")},
    )
    assert r_init.status_code == 200
    pcs_before = r_init.json()["total_remaining_pcs"]

    # Explicitly attaching a 0-byte po_balance file must return 400 EMPTY_PO_FILE, NOT fall back to active ledger
    r_empty = client.post(
        "/api/preview",
        data={"delivery_date": "2026-12-29", "doc_date": "2026-12-25"},
        files={
            "po_balance": ("empty.xlsx", b"", "application/octet-stream"),
            "warehouse": ("tpv 29.12.xlsm", kho_bytes, "application/octet-stream"),
        },
    )
    assert r_empty.status_code == 400
    assert r_empty.json()["error_code"] == "EMPTY_PO_FILE"
    assert client.get("/api/po-ledger").json()["total_remaining_pcs"] == pcs_before
