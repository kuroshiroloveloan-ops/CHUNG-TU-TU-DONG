from datetime import date
from decimal import Decimal
from pathlib import Path
import shutil
import openpyxl
import pytest

from tpv_auto.fifo_po import (
    InsufficientPoBalanceError,
    allocate_fifo_pos,
    build_declaration_sets,
    update_po_balance_workbook,
)
from tpv_auto.models import MasterItem, PackingListLine
from tpv_auto.readers import read_hang_xuat_quantities


def test_mixed_b_and_v_lot_splits_fifo_po_mid_line():
    po_rows = [
        {"po_num": "PO1", "item": "PART-X", "balance": 1000},
        {"po_num": "PO2", "item": "PART-X", "balance": 2000},
    ]
    allocs = allocate_fifo_pos(po_rows, {"PART-X": 2500})
    cat = {"PART-X": MasterItem("PART-X", "YOKE", "10*10", Decimal("100"), Decimal("0.2000"), 100)}
    pl = [
        PackingListLine(
            1, True, "PART-X", "YOKE", "B04/LOT1", "10*10",
            15, 1500, Decimal("150.00"), Decimal("168.00"), "100PCS/CTN*15", Decimal("100"),
        ),
        PackingListLine(
            2, True, "PART-X", "YOKE", "V/LOT2", "10*10",
            10, 1000, Decimal("100.00"), Decimal("115.50"), "100PCS/CTN*10", Decimal("100"),
        ),
    ]
    sets = build_declaration_sets("TPV-VM261230", allocs, pl, cat)
    assert [s.suffix for s in sets] == ["-1", "-2"]
    assert [s.invoice_no for s in sets] == ["TPV-VM261230-1", "TPV-VM261230-2"]
    assert [(a.po_num, a.qty_pcs) for a in sets[0].po_allocations] == [("PO1", 1000), ("PO2", 500)]
    assert [(a.po_num, a.qty_pcs) for a in sets[1].po_allocations] == [("PO2", 1000)]


def test_single_lot_type_keeps_unsuffixed_invoice_no():
    po_rows = [{"po_num": "PO1", "item": "PART-X", "balance": 1000}]
    allocs = allocate_fifo_pos(po_rows, {"PART-X": 1000})
    cat = {"PART-X": MasterItem("PART-X", "YOKE", "10*10", Decimal("100"), Decimal("0.2000"), 100)}
    pl = [
        PackingListLine(
            1, True, "PART-X", "YOKE", "V/LOT2", "10*10",
            10, 1000, Decimal("100.00"), Decimal("115.50"), "100PCS/CTN*10", Decimal("100"),
        ),
    ]
    sets = build_declaration_sets("TPV-VM261230", allocs, pl, cat)
    assert len(sets) == 1
    assert sets[0].suffix == ""
    assert sets[0].invoice_no == "TPV-VM261230"


def test_insufficient_po_balance_raises():
    po_rows = [{"po_num": "PO1", "item": "PART-X", "balance": 500}]
    with pytest.raises(InsufficientPoBalanceError, match="PART-X"):
        allocate_fifo_pos(po_rows, {"PART-X": 600})


def test_po_balance_update_is_idempotent_on_rerun_and_matches_20261229(tmp_path):
    po_copy = tmp_path / "PO balance 2026.xlsx"
    shutil.copy2(r"D:\TPV\PO balance 2026.xlsx", po_copy)
    _reset_po_copy_to_20261229(po_copy)
    hx = read_hang_xuat_quantities(
        Path(r"D:\TPV\2026\202612\20261229\PIONEER TPV - hàng xuất 29.Dec.xlsx")
    )

    backup_dir = tmp_path / "backups"
    first = update_po_balance_workbook(po_copy, date(2026, 12, 29), hx, backup_dir)
    second = update_po_balance_workbook(po_copy, date(2026, 12, 29), hx, backup_dir)

    assert len(list(backup_dir.glob("*.xlsx"))) >= 2
    assert len(first) == 43
    assert [(a.po_num, a.part_no, a.qty_pcs) for a in first] == [
        (a.po_num, a.part_no, a.qty_pcs) for a in second
    ]
    assert sum(a.qty_pcs for a in first) == 266_600

    # Compare against real reference TPV-VM261229 KHÁCH HÀNG.xlsx Invoice sheet
    wb_ref = openpyxl.load_workbook(
        r"D:\TPV\2026\202612\20261229\TPV-VM261229 KHÁCH HÀNG.xlsx", data_only=True
    )
    try:
        ws_inv = wb_ref["Invoice"]
        ref_lines = []
        for r in range(18, ws_inv.max_row + 1):
            no_val = ws_inv.cell(r, 1).value
            po_val = ws_inv.cell(r, 2).value
            part_val = ws_inv.cell(r, 3).value
            qty_val = ws_inv.cell(r, 7).value
            if isinstance(no_val, int) and po_val and part_val:
                ref_lines.append((str(po_val).strip(), str(part_val).strip(), int(qty_val)))
        assert [(a.po_num, a.part_no, a.qty_pcs) for a in first] == ref_lines
    finally:
        wb_ref.close()


def test_changing_past_date_po_after_later_date_deducted_raises(tmp_path):
    po_copy = tmp_path / "PO balance 2026.xlsx"
    shutil.copy2(r"D:\TPV\PO balance 2026.xlsx", po_copy)
    _reset_po_copy_to_20261229(po_copy)
    # 12/29 is already populated; simulate 2027-01-04 deduction first (even when header in Excel was typed as '1/4' in 2026!)
    update_po_balance_workbook(po_copy, date(2027, 1, 4), {"TYC6032-A/VI": 100}, tmp_path / "backups")

    # Re-running 12/29 with DIFFERENT quantities after 2027-01-04 was deducted must raise ValueError
    with pytest.raises(ValueError, match="later date"):
        update_po_balance_workbook(po_copy, date(2026, 12, 29), {"TYC6032-A/VI": 100}, tmp_path / "backups")


def _reset_po_copy_to_20261229(po_copy: Path) -> None:
    """Ensure columns after 2026-12-29 are cleared in test copy so tests never depend on future live runs."""
    wb = openpyxl.load_workbook(po_copy)
    ws = wb["LỌC PO"]
    create_col = next(
        c for c in range(1, ws.max_column + 1) if str(ws.cell(3, c).value or "").strip().upper() == "CREATE_DATE"
    )
    for r in range(4, ws.max_row + 1):
        if ws.cell(r, 1).value is not None:
            ws.cell(r, 10).value = ws.cell(r, 15).value
        for c in range(16, create_col):
            ws.cell(r, c).value = None
        for c in range(create_col + 8, ws.max_column + 1):
            ws.cell(r, c).value = None
    wb.save(po_copy)
    wb.close()


def test_new_date_column_insertion_and_backdated_rejection(tmp_path):
    from tpv_auto.fifo_po import preview_fifo_po_workbook

    po_copy = tmp_path / "PO balance 2026.xlsx"
    shutil.copy2(r"D:\TPV\PO balance 2026.xlsx", po_copy)
    _reset_po_copy_to_20261229(po_copy)

    # 1. Backdated missing column (2026-12-26, earlier than populated 2026-12-29) must raise ValueError
    with pytest.raises(ValueError, match="backdated|earlier"):
        preview_fifo_po_workbook(po_copy, date(2026, 12, 26), {"TYC6032-A/VI": 100})
    with pytest.raises(ValueError, match="backdated|earlier"):
        update_po_balance_workbook(po_copy, date(2026, 12, 26), {"TYC6032-A/VI": 100}, tmp_path / "backups")

    # 2. Forward new date beyond existing 2027-01-08 headers (2027-01-09) inserts columns & stays idempotent
    a1 = update_po_balance_workbook(po_copy, date(2027, 1, 9), {"TYC6032-A/VI": 100}, tmp_path / "backups")
    a2 = update_po_balance_workbook(po_copy, date(2027, 1, 9), {"TYC6032-A/VI": 100}, tmp_path / "backups")
    assert a1 == a2
    assert sum(x.qty_pcs for x in a1) == 100


def test_cli_fails_fast_before_mutating_po_balance_on_invalid_lot_prefix(tmp_path):
    from tpv_auto.cli import run_daily_pipeline
    from tpv_auto.sandbox_service import DEFAULT_BUNDLED_DIR

    tpv_root = tmp_path / "TPV"
    tpv_root.mkdir()
    po_copy = tpv_root / "PO balance 2026.xlsx"
    shutil.copy2(r"D:\TPV\PO balance 2026.xlsx", po_copy)
    _reset_po_copy_to_20261229(po_copy)
    before_bytes = po_copy.read_bytes()

    day_dir = tpv_root / "2027" / "202701" / "20270104"
    day_dir.mkdir(parents=True)
    shutil.copy2(
        DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx",
        day_dir / "4.Jan Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx",
    )
    wb_kho = openpyxl.load_workbook(r"D:\TPV\2026\202612\20261229\tpv 29.12.xlsm")
    ws_k = wb_kho["chi tiết"]
    for rng in [m for m in list(ws_k.merged_cells.ranges) if m.min_row >= 4]:
        ws_k.unmerge_cells(str(rng))
    for r in range(4, ws_k.max_row + 1):
        for c in range(1, 15):
            ws_k.cell(r, c).value = None
    ws_k.cell(3, 6).value = "Z99/INVALID-LOT"  # invalid lot prefix!
    wb_kho.save(day_dir / "tpv 04.01.xlsm")
    wb_kho.close()

    wb_hx = openpyxl.Workbook()
    ws_h = wb_hx.active
    ws_h.title = "HÀNG GIAO DO"
    ws_h["A3"], ws_h["B3"], ws_h["C3"] = "Part No", "DO plan", "SL giao thực tế"
    ws_h["A4"], ws_h["B4"], ws_h["C4"] = "TYF7463-A/VI", 4000, 4000
    wb_hx.save(day_dir / "PIONEER TPV - hàng xuất 4.Jan.xlsx")
    wb_hx.close()

    with pytest.raises(ValueError, match="Unsupported Lot prefix"):
        run_daily_pipeline(delivery_date=date(2027, 1, 4), tpv_root=tpv_root)

    # PO balance must NOT have been modified or backed up when validation fails!
    assert po_copy.read_bytes() == before_bytes
    assert not (tpv_root / "PO Balance" / "backups").exists()
