from datetime import date
from pathlib import Path
import shutil
import zipfile
import openpyxl
import pytest

from tpv_auto.sandbox_service import (
    ScheduleDateNotFoundError,
    detect_warehouse_delivery_date,
    execute_sandbox_job,
    list_schedule_dates,
    preview_sandbox_job,
    read_schedule_quantities,
)


def _make_clean_po_copy(dst: Path) -> Path:
    shutil.copy2(r"D:\TPV\PO balance 2026.xlsx", dst)
    wb = openpyxl.load_workbook(dst)
    ws = wb["LỌC PO"]
    create_col = next(
        c for c in range(1, ws.max_column + 1) if str(ws.cell(3, c).value or "").strip().upper() == "CREATE_DATE"
    )
    # Clear 12/29 onward so we simulate a fresh pre-12/29 PO balance file uploaded by user
    for r in range(4, ws.max_row + 1):
        if ws.cell(r, 1).value is not None:
            ws.cell(r, 10).value = ws.cell(r, 14).value  # Col N = 12/28 balance
        for c in range(15, create_col):
            ws.cell(r, c).value = None
        for c in range(create_col + 7, ws.max_column + 1):
            ws.cell(r, c).value = None
    wb.save(dst)
    wb.close()
    return dst


def test_read_schedule_supports_both_kh_multiday_and_daily_hang_xuat():
    kh_path = Path(r"D:\TPV\New PO\PO gửi khách hàng\Gửi KH\2026\202612\PIONEER TPV 2026.12.21 KH.xlsx")
    hx_path = Path(r"D:\TPV\2026\202612\20261229\PIONEER TPV - hàng xuất 29.Dec.xlsx")

    dates = list_schedule_dates(kh_path)
    assert "2026-12-29" in dates
    assert "2027-01-04" in dates

    kh_qty, kh_kind = read_schedule_quantities(kh_path, date(2026, 12, 29))
    hx_qty, hx_kind = read_schedule_quantities(hx_path, date(2026, 12, 29))

    assert kh_kind == "kh_plan"
    assert hx_kind == "hang_xuat"
    assert kh_qty == hx_qty
    assert sum(kh_qty.values()) == 266_600

    with pytest.raises(ScheduleDateNotFoundError):
        read_schedule_quantities(kh_path, date(2026, 12, 27))


def test_detect_warehouse_delivery_date():
    xlsm = Path(r"D:\TPV\2026\202612\20261229\tpv 29.12.xlsm")
    assert detect_warehouse_delivery_date(xlsm) == date(2026, 12, 29)


def test_preview_and_execute_sandbox_job_never_mutates_uploaded_inputs(tmp_path):
    uploads = tmp_path / "user_uploads"
    uploads.mkdir()
    po_in = _make_clean_po_copy(uploads / "PO balance 2026.xlsx")
    kh_in = uploads / "PIONEER TPV 2026.12.21 KH.xlsx"
    kho_in = uploads / "tpv 29.12.xlsm"
    shutil.copy2(r"D:\TPV\New PO\PO gửi khách hàng\Gửi KH\2026\202612\PIONEER TPV 2026.12.21 KH.xlsx", kh_in)
    shutil.copy2(r"D:\TPV\2026\202612\20261229\tpv 29.12.xlsm", kho_in)

    po_bytes_before = po_in.read_bytes()
    kh_bytes_before = kh_in.read_bytes()
    kho_bytes_before = kho_in.read_bytes()

    bundled_dir = tmp_path / "bundled"
    jobs_dir = tmp_path / "jobs"

    # 1. Preview with KH schedule file
    preview = preview_sandbox_job(
        po_balance_path=po_in,
        warehouse_path=kho_in,
        schedule_path=kh_in,
        delivery_date=date(2026, 12, 29),
        doc_date=date(2026, 12, 25),
        bundled_dir=bundled_dir,
    )
    assert preview["ok"] is True
    assert preview["summary"]["total_pcs"] == 266_600
    assert preview["summary"]["total_usd"] == "21939.13"
    assert preview["summary"]["split_mode"] is True
    assert len(preview["part_rows"]) == 26
    assert len(preview["po_rows"]) == 43
    assert len(preview["packing_rows"]) == 39

    # 2. Full execution into isolated job directory + ZIP bundle
    job = execute_sandbox_job(
        po_balance_path=po_in,
        warehouse_path=kho_in,
        schedule_path=kh_in,
        delivery_date=date(2026, 12, 29),
        doc_date=date(2026, 12, 25),
        bundled_dir=bundled_dir,
        jobs_root=jobs_dir,
    )
    assert job["ok"] is True
    zip_path = Path(job["zip_path"])
    assert zip_path.is_file()
    with zipfile.ZipFile(zip_path) as zf:
        names = set(zf.namelist())
        assert "TPV-VM261229.pdf" in names
        assert "TPV-VM261229 XNK.xlsx" in names
        assert "TPV-VM261229 KHÁCH HÀNG.xlsx" in names
        assert any("PO balance" in n for n in names)
        assert any("Tổng hợp chi tiết xuất hàng" in n for n in names)
        assert any("List chứng từ & BBGN" in n for n in names)

    # Original uploaded files must remain byte-for-byte untouched!
    assert po_in.read_bytes() == po_bytes_before
    assert kh_in.read_bytes() == kh_bytes_before
    assert kho_in.read_bytes() == kho_bytes_before
