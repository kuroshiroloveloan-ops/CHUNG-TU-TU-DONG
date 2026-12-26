from datetime import date
from pathlib import Path
import shutil
import pytest

from tpv_auto.fifo_po import InsufficientPoBalanceError, update_po_balance_workbook
from tpv_auto.po_ledger import (
    LedgerNotInitializedError,
    append_new_pos_to_ledger,
    commit_deducted_po_workbook,
    get_active_ledger_xlsx,
    get_po_ledger_detail,
    init_po_ledger,
    manual_add_po_row,
    manual_edit_po_balance,
    reconcile_customer_po_balance,
    undo_last_po_ledger_change,
)


def test_uninitialized_ledger_status_and_error(tmp_path: Path):
    ledger_dir = tmp_path / "po_ledger"
    detail = get_po_ledger_detail(ledger_dir)
    assert detail["ok"] is True
    assert detail["initialized"] is False
    assert detail["total_po_rows"] == 0

    with pytest.raises(LedgerNotInitializedError):
        get_active_ledger_xlsx(ledger_dir)


def test_init_from_cu_and_append_new_pos_fifo_order_without_duplicates(tmp_path: Path):
    ledger_dir = tmp_path / "po_ledger"
    cu_src = tmp_path / "PO BALANCE VONMAX 21.DEC.xlsx"
    shutil.copy2(r"D:\TPV\PO Balance\2026\202612\PO BALANCE VONMAX 21.DEC.xlsx", cu_src)

    init_res = init_po_ledger(cu_src, ledger_dir)
    assert init_res["initialized"] is True
    assert init_res["total_po_rows"] == 268
    assert init_res["open_po_rows"] == 268

    # Also test initializing over existing ledger from a LỌC PO workbook creates an undo backup
    loc_copy = tmp_path / "seed_loc_po.xlsx"
    shutil.copy2(get_active_ledger_xlsx(ledger_dir), loc_copy)
    init_res2 = init_po_ledger(loc_copy, ledger_dir)
    assert init_res2["total_po_rows"] == 268
    assert get_po_ledger_detail(ledger_dir)["can_undo"] is True

    # Append 71 brand-new POs from weekly PO VONMAX 2026.12.21.xlsx
    new_po_src = tmp_path / "PO VONMAX 2026.12.21.xlsx"
    shutil.copy2(r"D:\TPV\New PO\PO HÀNG TUẦN\2026\202612\PO VONMAX 2026.12.21.xlsx", new_po_src)

    app_res = append_new_pos_to_ledger(new_po_src, ledger_dir)
    assert app_res["added_count"] == 71
    assert app_res["skipped_existing_count"] == 0

    detail = get_po_ledger_detail(ledger_dir)
    assert detail["total_po_rows"] == 268 + 71

    # Check FIFO ordering for TYF2059-A/VI-02: new PO 186730901 must appear AFTER old 21.DEC POs of TYF2059-A/VI-02
    tyf_rows = [r for r in detail["rows"] if r["item"] == "TYF2059-A/VI-02"]
    assert len(tyf_rows) >= 2
    assert tyf_rows[-1]["po_num"] == "186730901"
    assert tyf_rows[-1]["current_balance"] == 2500

    # Re-uploading the exact same weekly New PO file must skip all 71 without duplicating
    app_res_dup = append_new_pos_to_ledger(new_po_src, ledger_dir)
    assert app_res_dup["added_count"] == 0
    assert app_res_dup["skipped_existing_count"] == 71
    assert get_po_ledger_detail(ledger_dir)["total_po_rows"] == 339


def test_manual_edit_and_manual_add_survive_deduction_and_idempotent_rerun(tmp_path: Path):
    ledger_dir = tmp_path / "po_ledger"
    cu_src = tmp_path / "PO BALANCE VONMAX 21.DEC.xlsx"
    shutil.copy2(r"D:\TPV\PO Balance\2026\202612\PO BALANCE VONMAX 21.DEC.xlsx", cu_src)
    init_po_ledger(cu_src, ledger_dir)

    # In 21.DEC, JKYC2003-A/VI has 185682501 (89 pcs) + 186108801 (1392 pcs) = 1481 pcs total
    active_xlsx = get_active_ledger_xlsx(ledger_dir)
    work_copy = tmp_path / "work1.xlsx"
    shutil.copy2(active_xlsx, work_copy)
    with pytest.raises(InsufficientPoBalanceError):
        update_po_balance_workbook(work_copy, date(2027, 1, 5), {"JKYC2003-A/VI": 2000}, tmp_path / "bk0")

    # Manually bump PO 186108801 from 1392 -> 1911 (+519 pcs) to open early declaration 5.1
    edit_res = manual_edit_po_balance(
        ledger_dir=ledger_dir,
        po_num="186108801",
        item="JKYC2003-A/VI",
        new_balance=1911,
        note="Sửa tay mở tờ khai sớm 5/1",
    )
    assert edit_res["delta_pcs"] == 519

    # Run deduction for 2027-01-05 needing 2000 pcs and commit to ledger
    work_copy2 = tmp_path / "work2.xlsx"
    shutil.copy2(get_active_ledger_xlsx(ledger_dir), work_copy2)
    allocs = update_po_balance_workbook(work_copy2, date(2027, 1, 5), {"JKYC2003-A/VI": 2000}, tmp_path / "bk1")
    assert [(a.po_num, a.qty_pcs) for a in allocs] == [("185682501", 89), ("186108801", 1911)]
    commit_deducted_po_workbook(work_copy2, ledger_dir, date(2027, 1, 5), "TPV-VM270105", 2000)

    det_after = get_po_ledger_detail(ledger_dir)
    jkyc_part = next(p for p in det_after["by_part"] if p["part_no"] == "JKYC2003-A/VI")
    assert jkyc_part["remaining_pcs"] == 0
    row_186 = next(r for r in det_after["rows"] if r["po_num"] == "186108801")
    assert row_186["manual_delta_pcs"] == 519
    assert row_186["deductions_by_date"]["2027-01-05"] == 1911

    # CRITICAL: Idempotent re-run of 2027-01-05 MUST preserve the +519 manual edit!
    work_rerun = tmp_path / "work_rerun.xlsx"
    shutil.copy2(get_active_ledger_xlsx(ledger_dir), work_rerun)
    allocs_rerun = update_po_balance_workbook(
        work_rerun, date(2027, 1, 5), {"JKYC2003-A/VI": 2000}, tmp_path / "bk_rerun"
    )
    assert [(a.po_num, a.qty_pcs) for a in allocs_rerun] == [("185682501", 89), ("186108801", 1911)]

    # Manually add a brand-new temporary PO row AFTER 2027-01-05 was already deducted
    add_res = manual_add_po_row(
        ledger_dir=ledger_dir,
        po_num="186999999",
        item="JKYC2003-A/VI",
        balance_pcs=500,
        reqd_date="2027-01-20",
        note="PO mới báo qua email",
    )
    assert add_res["po_num"] == "186999999"

    # Deduct 2027-01-06 needing 300 pcs -> uses 186999999, leaves 200 pcs
    work_jan6 = tmp_path / "work_jan6.xlsx"
    shutil.copy2(get_active_ledger_xlsx(ledger_dir), work_jan6)
    allocs_jan6 = update_po_balance_workbook(
        work_jan6, date(2027, 1, 6), {"JKYC2003-A/VI": 300}, tmp_path / "bk_jan6"
    )
    assert [(a.po_num, a.qty_pcs) for a in allocs_jan6] == [("186999999", 300)]
    commit_deducted_po_workbook(work_jan6, ledger_dir, date(2027, 1, 6), "TPV-VM270106", 300)
    assert next(
        p for p in get_po_ledger_detail(ledger_dir)["by_part"] if p["part_no"] == "JKYC2003-A/VI"
    )["remaining_pcs"] == 200

    # Undo restores balance before 2027-01-06 commit (back to 500 pcs)
    undo_res = undo_last_po_ledger_change(ledger_dir)
    assert undo_res["ok"] is True
    assert next(
        p for p in get_po_ledger_detail(ledger_dir)["by_part"] if p["part_no"] == "JKYC2003-A/VI"
    )["remaining_pcs"] == 500


def test_reconcile_customer_po_balance_rolls_back_post_cutoff_shipments_readonly(tmp_path: Path):
    ledger_dir = tmp_path / "po_ledger"
    cu_21 = tmp_path / "PO BALANCE VONMAX 21.DEC.xlsx"
    shutil.copy2(r"D:\TPV\PO Balance\2026\202612\PO BALANCE VONMAX 21.DEC.xlsx", cu_21)
    init_po_ledger(cu_21, ledger_dir)

    # Simulate 2 post-cutoff shipments (2026-12-24 and 2027-01-05) + 1 manually added new PO after 21.DEC
    w1 = tmp_path / "d1.xlsx"
    shutil.copy2(get_active_ledger_xlsx(ledger_dir), w1)
    update_po_balance_workbook(w1, date(2026, 12, 24), {"JKYC2003-A/VI": 100, "TYC1066-A/VI-02": 200}, tmp_path / "b1")
    commit_deducted_po_workbook(w1, ledger_dir, date(2026, 12, 24), "TPV-VM261224", 300)

    w2 = tmp_path / "d2.xlsx"
    shutil.copy2(get_active_ledger_xlsx(ledger_dir), w2)
    update_po_balance_workbook(w2, date(2027, 1, 5), {"JKYC2003-A/VI": 400}, tmp_path / "b2")
    commit_deducted_po_workbook(w2, ledger_dir, date(2027, 1, 5), "TPV-VM270105", 400)

    manual_add_po_row(ledger_dir, po_num="186730901", item="TYF2059-A/VI-02", balance_pcs=2500)

    bytes_before = get_active_ledger_xlsx(ledger_dir).read_bytes()

    rec = reconcile_customer_po_balance(
        uploaded_path=cu_21,
        ledger_dir=ledger_dir,
        cutoff_date=date(2026, 12, 21),
    )
    assert get_active_ledger_xlsx(ledger_dir).read_bytes() == bytes_before
    assert rec["summary"]["match_count"] == 268
    assert rec["summary"]["mismatch_count"] == 0
    assert rec["summary"]["only_in_customer_count"] == 0
    assert rec["summary"]["only_in_app_count"] == 1


def test_review_regressions_zero_bal_bump_cross_sheet_dups_noop_backups_and_corrupt_meta(tmp_path: Path):
    import openpyxl

    ledger_dir = tmp_path / "po_ledger"
    cu_src = tmp_path / "PO BALANCE VONMAX 21.DEC.xlsx"
    shutil.copy2(r"D:\TPV\PO Balance\2026\202612\PO BALANCE VONMAX 21.DEC.xlsx", cu_src)
    init_po_ledger(cu_src, ledger_dir)

    # 1. Exhaust PO 185682501 (89 pcs) completely to 0 on 2026-12-24 so left date column exists with 0 balance
    w1 = tmp_path / "d24.xlsx"
    shutil.copy2(get_active_ledger_xlsx(ledger_dir), w1)
    update_po_balance_workbook(w1, date(2026, 12, 24), {"JKYC2003-A/VI": 1481}, tmp_path / "b24")
    commit_deducted_po_workbook(w1, ledger_dir, date(2026, 12, 24), "TPV-VM261224", 1481)

    # Both JKYC2003-A/VI POs are now 0! Bump 0-balance PO 186108801 from 0 -> 600 for 2027-01-05, deduct 600, then RE-RUN 2027-01-05!
    manual_edit_po_balance(ledger_dir, po_num="186108801", item="JKYC2003-A/VI", new_balance=600, note="Ứng trên PO đã về 0")
    w2 = tmp_path / "d05.xlsx"
    shutil.copy2(get_active_ledger_xlsx(ledger_dir), w2)
    allocs_first = update_po_balance_workbook(w2, date(2027, 1, 5), {"JKYC2003-A/VI": 600}, tmp_path / "b05")
    assert [(a.po_num, a.qty_pcs) for a in allocs_first] == [("186108801", 600)]
    commit_deducted_po_workbook(w2, ledger_dir, date(2027, 1, 5), "TPV-VM270105", 600)

    w2_rerun = tmp_path / "d05_rerun.xlsx"
    shutil.copy2(get_active_ledger_xlsx(ledger_dir), w2_rerun)
    allocs_rerun = update_po_balance_workbook(w2_rerun, date(2027, 1, 5), {"JKYC2003-A/VI": 600}, tmp_path / "b05_r")
    assert [(a.po_num, a.qty_pcs) for a in allocs_rerun] == [("186108801", 600)]

    # 2. Failed duplicate manual_add_po_row MUST NOT create orphan backups or advance history
    bk_dir = ledger_dir / "backups"
    bk_count_before = len(list(bk_dir.glob("*"))) if bk_dir.exists() else 0
    with pytest.raises(ValueError):
        manual_add_po_row(ledger_dir, po_num="186108801.0", item="JKYC2003-A/VI", balance_pcs=100)
    bk_count_after_dup_add = len(list(bk_dir.glob("*"))) if bk_dir.exists() else 0
    assert bk_count_after_dup_add == bk_count_before

    # 3. PO VONMAX workbook with preamble notes across rows + cross-sheet duplicate PO_NUM
    synth_vonmax = tmp_path / "PO_VONMAX_PREAMBLE_AND_DUP.xlsx"
    wb_v = openpyxl.Workbook()
    ws1 = wb_v.active
    ws1.title = "PO (2)"
    ws1.cell(4, 1).value = "Note: check PO number carefully"
    ws1.cell(6, 2).value = "Verify Part No with drawing"
    ws1.cell(8, 3).value = "Confirm Quantity before shipping"
    headers = ["No", "PO number", "Part No", "Part Name", "Quantity", "Unit", "UnitPrice", "Amount", "Delivery date"]
    for ci, hv in enumerate(headers, start=1):
        ws1.cell(18, ci).value = hv
    ws1.cell(19, 1).value = 1
    ws1.cell(19, 2).value = "189000111.0"
    ws1.cell(19, 3).value = "JKYC2003-A/VI"
    ws1.cell(19, 5).value = 450

    ws2 = wb_v.create_sheet("PO (3)")
    for ci, hv in enumerate(headers, start=1):
        ws2.cell(18, ci).value = hv
    ws2.cell(19, 1).value = 1
    ws2.cell(19, 2).value = "189000111"  # Cross-sheet duplicate of sheet PO (2)!
    ws2.cell(19, 3).value = "JKYC2003-A/VI"
    ws2.cell(19, 5).value = 450
    wb_v.save(synth_vonmax)
    wb_v.close()

    res_v = append_new_pos_to_ledger(synth_vonmax, ledger_dir)
    assert res_v["added_count"] == 1
    assert res_v["skipped_existing_count"] == 0
    assert res_v["intra_file_duplicate_count"] == 1

    # Re-appending 100% duplicate file MUST NOT create a new backup snapshot!
    bk_before_noop = len(list(bk_dir.glob("*")))
    res_noop = append_new_pos_to_ledger(synth_vonmax, ledger_dir)
    assert res_noop["added_count"] == 0
    assert res_noop["skipped_existing_count"] == 1
    assert res_noop["intra_file_duplicate_count"] == 1
    assert len(list(bk_dir.glob("*"))) == bk_before_noop

    # 4. Corrupt ledger_meta.json must raise ValueError instead of silently wiping manual_edits
    (ledger_dir / "ledger_meta.json").write_text("{corrupt json", encoding="utf-8")
    with pytest.raises(ValueError):
        get_po_ledger_detail(ledger_dir)
