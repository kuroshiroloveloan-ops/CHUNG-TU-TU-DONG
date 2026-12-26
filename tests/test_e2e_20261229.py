from datetime import date
from decimal import Decimal
from pathlib import Path
import shutil
import openpyxl
import pypdf

from tpv_auto.cli import run_daily_pipeline
from tpv_auto.sandbox_service import DEFAULT_BUNDLED_DIR

_ERROR_TOKENS = ("#REF!", "#N/A", "#VALUE!", "#NAME?", "#DIV/0!", "Err:")


def _assert_no_formula_errors(xlsx_path: Path) -> None:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        for sname in wb.sheetnames:
            ws = wb[sname]
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and any(tok in v for tok in _ERROR_TOKENS):
                        raise AssertionError(f"Formula error {v!r} in {xlsx_path.name} [{sname}] R{r}C{c}")
    finally:
        wb.close()


def _stage_tpv_root(tmp_path: Path) -> Path:
    tpv_root = tmp_path / "TPV"
    tpv_root.mkdir(parents=True, exist_ok=True)
    for fname in ("PO balance 2026.xlsx", "TPV-VM Khách hàng mẫu.xlsx", ".0 Dấu.xlsx", "Chữ ký Yokewin.png"):
        src = Path(r"D:\TPV") / fname
        if src.exists():
            shutil.copy2(src, tpv_root / fname)
    # Normalize PO balance copy to end at 2026-12-29 so future production runs on D:\TPV never break tests
    po_copy = tpv_root / "PO balance 2026.xlsx"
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
    return tpv_root


def test_e2e_20261229_full_split_pipeline(tmp_path):
    tpv_root = _stage_tpv_root(tmp_path)
    day_dir = tpv_root / "2026" / "202612" / "20261229"
    day_dir.mkdir(parents=True, exist_ok=True)

    d29_real = Path(r"D:\TPV\2026\202612\20261229")

    # Stage unnumbered .Dec templates from bundled assets + real 29.12 warehouse & hang_xuat inputs
    shutil.copy2(
        DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx",
        day_dir / ".Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx",
    )

    shutil.copy2(
        d29_real / "PIONEER TPV - hàng xuất 29.Dec.xlsx",
        day_dir / "PIONEER TPV - hàng xuất .Dec.xlsx",
    )
    shutil.copy2(d29_real / "tpv 29.12.xlsm", day_dir / "tpv 29.12.xlsm")

    result = run_daily_pipeline(
        delivery_date=date(2026, 12, 29),
        doc_date=date(2026, 12, 23),
        tpv_root=tpv_root,
    )

    xnk_path = day_dir / "TPV-VM261229 XNK.xlsx"
    kh_path = day_dir / "TPV-VM261229 KHÁCH HÀNG.xlsx"
    pdf_path = day_dir / "TPV-VM261229.pdf"
    bbgn_path = day_dir / "29.Dec List chứng từ & BBGN PIONEER TPV.xlsx"

    assert xnk_path.is_file()
    assert kh_path.is_file()
    assert pdf_path.is_file()
    assert bbgn_path.is_file()
    assert result["total_pcs"] == 266_600

    expected_sheets = [
        "Invoice",
        "TPV-VM261229-1",
        "TPV-VM261229-2",
        "Packing list",
        "Packing list-1",
        "Packing list-2",
        "SALES CONTRACT",
        "SALES CONTRACT-1",
        "SALES CONTRACT-2",
    ]

    _assert_no_formula_errors(day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    _assert_no_formula_errors(bbgn_path)
    _assert_no_formula_errors(xnk_path)
    _assert_no_formula_errors(kh_path)

    # Master Tổng hợp Packing list must retain live N.W / G.W / tare formulas (L:N)
    wb_th_f = openpyxl.load_workbook(
        day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx", data_only=False
    )
    try:
        ws_pl_th = wb_th_f["Packing list"]
        assert str(ws_pl_th["H22"].value).startswith("=IFERROR(G22*K22/1000")
        assert "+N22" in str(ws_pl_th["I22"].value)
        assert "+N60" not in str(ws_pl_th["I60"].value) and "+M60" in str(ws_pl_th["I60"].value)
    finally:
        wb_th_f.close()

    wb_xnk = openpyxl.load_workbook(xnk_path, data_only=True)
    wb_ref_kh = openpyxl.load_workbook(d29_real / "TPV-VM261229 KHÁCH HÀNG.xlsx", data_only=True)
    try:
        assert wb_xnk.sheetnames == expected_sheets
        for inv_s, exp_pcs, exp_kg, exp_usd in [
            ("Invoice", 266_600, Decimal("13043.93"), Decimal("21939.13")),
            ("TPV-VM261229-1", 14_800, Decimal("1733.42"), Decimal("3225.30")),
            ("TPV-VM261229-2", 251_800, Decimal("11310.51"), Decimal("18713.83")),
        ]:
            ws = wb_xnk[inv_s]
            ws_r = wb_ref_kh[inv_s]
            assert ws["A6"].value == "VIET NAM VONMAX INDUSTRIAL CO.,LIMITED"
            assert ws["A10"].value == "YOKEWIN CORPORATION LIMITED"
            assert ws["A14"].value == "TOHOKU PIONEER VIET NAM CO.,LTD"
            # Find TOTAL row
            tot_r = next(r for r in range(22, ws.max_row + 1) if ws.cell(r, 2).value == "TOTAL")
            assert int(round(ws.cell(tot_r, 7).value)) == exp_pcs
            assert Decimal(str(round(float(ws.cell(tot_r, 5).value), 2))) == exp_kg
            assert Decimal(str(round(float(ws.cell(tot_r, 13).value), 2))) == exp_usd
            assert ws.cell(tot_r + 2, 1).value == ws_r.cell(tot_r + 2, 1).value

        for pl_s, exp_pal, exp_ctns, exp_pcs, exp_nw, exp_gw in [
            ("Packing list", "21 PALLET", 912, 266_600, Decimal("13043.93"), Decimal("13720.43")),
            ("Packing list-1", "3 PALLET", 109, 14_800, Decimal("1733.42"), Decimal("1819.42")),
            ("Packing list-2", "18 PALLET", 803, 251_800, Decimal("11310.51"), Decimal("11901.01")),
        ]:
            ws = wb_xnk[pl_s]
            tot_r = next(
                r for r in range(22, ws.max_row + 1)
                if isinstance(ws.cell(r, 1).value, str)
                and "PALLET" in ws.cell(r, 1).value.upper()
                and not ws.cell(r, 1).value.upper().startswith("PALLET NO")
            )
            assert ws.cell(tot_r, 1).value == exp_pal
            assert int(round(ws.cell(tot_r, 6).value)) == exp_ctns
            assert int(round(ws.cell(tot_r, 7).value)) == exp_pcs
            assert Decimal(str(round(float(ws.cell(tot_r, 8).value), 2))) == exp_nw
            assert Decimal(str(round(float(ws.cell(tot_r, 9).value), 2))) == exp_gw
    finally:
        wb_xnk.close()
        wb_ref_kh.close()

    wb_kh = openpyxl.load_workbook(kh_path, data_only=True)
    try:
        assert wb_kh.sheetnames == expected_sheets
        ws_i1 = wb_kh["TPV-VM261229-1"]
        assert ws_i1["A6"].value == "YOKEWIN CORPORATION LIMITED"
        assert ws_i1["A10"].value == "TOHOKU PIONEER VIET NAM CO.,LTD"
        assert ws_i1["A13"].value == "DELIVERER"
        assert ws_i1["A14"].value == "VIET NAM VONMAX INDUSTRIAL CO.,LIMITED"
        assert ws_i1["I21"].value == "Amount(USD)"
        ws_sc1 = wb_kh["SALES CONTRACT-1"]
        assert "YOKEWIN CORPORATION LIMITED" in str(ws_sc1["A4"].value)
        assert "TOHOKU PIONEER VIET NAM CO.,LTD" in str(ws_sc1["A6"].value)
        assert any(
            ws_sc1.cell(r, 8).value == "LUONG XUAN VINH" for r in range(40, ws_sc1.max_row + 1)
        )
    finally:
        wb_kh.close()

    reader = pypdf.PdfReader(pdf_path)
    assert len(reader.pages) == 7
    pages_with_images = sum(
        1 for pg in reader.pages if pg.get("/Resources", {}).get("/XObject")
    )
    assert pages_with_images == 6


def test_e2e_single_lot_day_produces_3_sheets_without_suffix(tmp_path):
    tpv_root = _stage_tpv_root(tmp_path)
    day_dir = tpv_root / "2026" / "202612" / "20261230"
    day_dir.mkdir(parents=True, exist_ok=True)

    d29_real = Path(r"D:\TPV\2026\202612\20261229")

    shutil.copy2(
        DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx",
        day_dir / "4.Jan Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx",
    )

    # Build a synthetic single-lot (all V/) warehouse file and matching hang_xuat file
    wb_kho = openpyxl.load_workbook(d29_real / "tpv 29.12.xlsm")
    ws_k = wb_kho["chi tiết"]
    for rng in [m for m in list(ws_k.merged_cells.ranges) if m.min_row >= 5]:
        ws_k.unmerge_cells(str(rng))
    # Keep only first 2 pallets (both are TYF7463-A/VI, V/5104-261030001, 4000 pcs each = 8000 pcs)
    for r in range(5, ws_k.max_row + 1):
        for c in range(1, 15):
            ws_k.cell(r, c).value = None
    wb_kho.save(day_dir / "tpv 04.01.xlsm")
    wb_kho.close()

    wb_hx = openpyxl.load_workbook(d29_real / "PIONEER TPV - hàng xuất 29.Dec.xlsx")
    ws_h = wb_hx["HÀNG GIAO DO"]
    for r in range(4, ws_h.max_row + 1):
        for c in range(1, 6):
            ws_h.cell(r, c).value = None
    ws_h.cell(4, 1).value = "TYF7463-A/VI"
    ws_h.cell(4, 2).value = 8000
    ws_h.cell(4, 3).value = 8000
    wb_hx.save(day_dir / "PIONEER TPV - hàng xuất 4.Jan.xlsx")
    wb_hx.close()

    run_daily_pipeline(
        delivery_date=date(2027, 1, 4),
        doc_date=date(2026, 12, 25),
        tpv_root=tpv_root,
        day_dir_override=day_dir,
    )

    xnk_path = day_dir / "TPV-VM270104 XNK.xlsx"
    kh_path = day_dir / "TPV-VM270104 KHÁCH HÀNG.xlsx"
    pdf_path = day_dir / "TPV-VM270104.pdf"

    _assert_no_formula_errors(day_dir / "4.Jan Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    _assert_no_formula_errors(day_dir / "04.Jan List chứng từ & BBGN PIONEER TPV.xlsx")
    _assert_no_formula_errors(xnk_path)
    _assert_no_formula_errors(kh_path)

    wb_xnk = openpyxl.load_workbook(xnk_path, data_only=True)
    wb_kh = openpyxl.load_workbook(kh_path, data_only=True)
    try:
        assert wb_xnk.sheetnames == ["Invoice", "Packing list", "SALES CONTRACT"]
        assert wb_kh.sheetnames == ["Invoice", "Packing list", "SALES CONTRACT"]
        assert wb_xnk["Invoice"]["F5"].value == "TPV-VM270104"
        assert wb_kh["Invoice"]["F5"].value == "TPV-VM270104"
    finally:
        wb_xnk.close()
        wb_kh.close()

    reader = pypdf.PdfReader(pdf_path)
    assert len(reader.pages) == 3
    pages_with_images = sum(
        1 for pg in reader.pages if pg.get("/Resources", {}).get("/XObject")
    )
    assert pages_with_images == 3


def test_cli_dry_run_validates_without_writing(tmp_path):
    tpv_root = _stage_tpv_root(tmp_path)
    day_dir = tpv_root / "2026" / "202612" / "20261229"
    day_dir.mkdir(parents=True, exist_ok=True)
    d29_real = Path(r"D:\TPV\2026\202612\20261229")
    for fn in (
        "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx",
        "PIONEER TPV - hàng xuất 29.Dec.xlsx",
        "tpv 29.12.xlsm",
    ):
        shutil.copy2(d29_real / fn, day_dir / fn)

    summary = run_daily_pipeline(
        delivery_date=date(2026, 12, 29),
        doc_date=date(2026, 12, 23),
        tpv_root=tpv_root,
        dry_run=True,
    )
    assert summary["dry_run"] is True
    assert summary["total_pcs"] == 266_600
    assert summary["total_usd"] == "21939.13"
    assert not (day_dir / "TPV-VM261229 XNK.xlsx").exists()
    assert not (tpv_root / "PO Balance" / "backups").exists()


def test_mixed_b_and_v_mid_po_split_workbook_amounts_and_weights(tmp_path):
    from tpv_auto.fifo_po import allocate_fifo_pos, build_declaration_sets
    from tpv_auto.models import MasterItem, PackingListLine
    from tpv_auto.workbook_builder import _build_standalone_declaration_workbook

    tpl = DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx"
    cat = {"PART-M": MasterItem("PART-M", "YOKE", "10*10", Decimal("150"), Decimal("0.2212"), 100)}
    allocs = allocate_fifo_pos(
        [{"po_num": "186000001", "item": "PART-M", "balance": 1000},
         {"po_num": "186000002", "item": "PART-M", "balance": 2000}],
        {"PART-M": 2500},
    )
    pl = [
        PackingListLine(1, True, "PART-M", "YOKE", "B04/1", "10*10", 15, 1500, Decimal("225"), Decimal("243"), "100PCS/CTN*15", Decimal("150")),
        PackingListLine(2, True, "PART-M", "YOKE", "V/2", "10*10", 10, 1000, Decimal("150"), Decimal("165.5"), "100PCS/CTN*10", Decimal("150")),
    ]
    sets = build_declaration_sets("TPV-VM261230", allocs, pl, cat)
    out = tmp_path / "TPV-VM261230 XNK.xlsx"
    _build_standalone_declaration_workbook(tpl, out, "TPV-VM261230", date(2026, 12, 30), allocs, pl, sets, cat, is_customer=False)

    wb = openpyxl.load_workbook(out, data_only=False)
    try:
        s1 = wb["TPV-VM261230-1"]
        s2 = wb["TPV-VM261230-2"]
        kg1 = Decimal(str(s1["E22"].value)) + Decimal(str(s1["E23"].value))
        kg2 = Decimal(str(s2["E22"].value))
        assert kg1 + kg2 == Decimal("375")  # 2500 * 150g / 1000
        # Row 22 (-1): 1000 * 0.2212 = 221.20; Row 23 (-1): 500 * 0.2212 = 110.60 -> 331.80
        # Row 22 (-2): 1000 * 0.2212 = 221.20 -> sum = 553.00 == summary (221.20 + 331.80)
        assert "THREE HUNDRED THIRTY ONE AND EIGHTY CENTS" in str(s1["A26"].value)
        assert "TWO HUNDRED TWENTY ONE AND TWENTY CENTS" in str(s2["A25"].value)
    finally:
        wb.close()
