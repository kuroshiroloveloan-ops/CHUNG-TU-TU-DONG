from datetime import date
from pathlib import Path
import shutil

from tpv_auto.file_inspectors import (
    detect_po_cutoff_date,
    inspect_schedule_detail,
    inspect_warehouse_detail,
)


def test_inspect_warehouse_detail_returns_full_rows_and_pack_cases(tmp_path: Path):
    src = Path(r"D:\TPV\2026\202612\20261229\tpv 29.12.xlsm")
    copied = tmp_path / src.name
    shutil.copy2(src, copied)

    res = inspect_warehouse_detail(copied)
    assert res["kind"] == "warehouse"
    assert res["filename"] == "tpv 29.12.xlsm"
    assert res["detected_delivery_date"] == "2026-12-29"
    assert res["total_pallets"] == 21
    assert res["total_pcs"] == 266_600
    assert res["lot_groups"] == ["B", "V"]
    assert len(res["rows"]) == res["total_rows"]
    assert res["total_rows"] > 20

    first = res["rows"][0]
    assert {"stt", "pallet_no", "part_no", "lot_no", "lot_prefix", "full_boxes", "std_pcs_per_box", "odd_pcs", "total_boxes", "total_pcs", "pack_case"} <= set(first.keys())
    cases = {r["pack_case"] for r in res["rows"]}
    assert cases <= {"full", "full_and_odd", "odd_only"}
    assert "full" in cases


def test_inspect_schedule_detail_kh_plan_matrix(tmp_path: Path):
    src = Path(r"D:\TPV\New PO\PO gửi khách hàng\Gửi KH\2026\202612\PIONEER TPV 2026.12.21 KH.xlsx")
    copied = tmp_path / src.name
    shutil.copy2(src, copied)

    res = inspect_schedule_detail(copied)
    assert res["kind"] == "schedule"
    assert res["schedule_type"] == "kh_plan"
    assert "2026-12-29" in res["available_dates"]
    assert res["totals_by_date"]["2026-12-29"] == 266_600
    assert len(res["rows"]) >= 26
    dec29_parts = [r for r in res["rows"] if r["quantities_by_date"].get("2026-12-29", 0) > 0]
    assert len(dec29_parts) == 26


def test_inspect_schedule_detail_populated_and_empty_hang_xuat(tmp_path: Path):
    import openpyxl

    proj = Path(__file__).resolve().parents[1]
    src = proj / "assets" / "bundled" / "template_hang_xuat.xlsx"

    pop = tmp_path / "pop_hang_xuat.xlsx"
    shutil.copy2(src, pop)
    res_pop = inspect_schedule_detail(pop)
    assert res_pop["schedule_type"] == "hang_xuat"
    assert res_pop["total_pcs"] == 266_600
    assert res_pop["total_parts"] == 26

    copied = tmp_path / "empty_hang_xuat.xlsx"
    shutil.copy2(src, copied)
    wb = openpyxl.load_workbook(copied)
    ws = wb["HÀNG GIAO DO"]
    for r in range(4, ws.max_row + 1):
        ws.cell(r, 2).value = 0
        ws.cell(r, 3).value = 0
    wb.save(copied)
    wb.close()

    res = inspect_schedule_detail(copied)
    assert res["kind"] == "schedule"
    assert res["schedule_type"] == "hang_xuat"
    assert res["available_dates"] == []
    assert res["total_pcs"] == 0
    assert res["rows"] == []


def test_detect_po_cutoff_date_variants():
    assert detect_po_cutoff_date("PO BALANCE VONMAX 21.DEC.xlsx", fallback_year=2026) == date(2026, 12, 21)
    assert detect_po_cutoff_date("PO BALANCE VONMAX - 2026.12.14.xlsx", fallback_year=2026) == date(2026, 12, 14)
    assert detect_po_cutoff_date("PO BALANCE VONMAX 07.DEC.xlsx", fallback_year=2026) == date(2026, 12, 7)
    assert detect_po_cutoff_date("PO BALANCE VONMAX 2026.12.01 new.xlsx", fallback_year=2026) == date(2026, 12, 1)
    assert detect_po_cutoff_date("unknown_file.xlsx", fallback_year=2026) is None


def test_detect_po_cutoff_date_january_year_rollover():
    # In January 2027, a customer file named "21.DEC" (without explicit year) belongs to Dec 2026, NOT Dec 2027!
    assert detect_po_cutoff_date(
        "PO BALANCE VONMAX 21.DEC.xlsx",
        today_override=date(2027, 1, 5),
    ) == date(2026, 12, 21)
