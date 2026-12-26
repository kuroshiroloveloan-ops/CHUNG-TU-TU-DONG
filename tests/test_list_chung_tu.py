from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path
import re
import shutil
import openpyxl
from openpyxl.worksheet.formula import ArrayFormula

from tpv_auto.fifo_po import allocate_fifo_pos, build_declaration_sets
from tpv_auto.list_chung_tu import (
    _rewrite_relative_row_refs,
    build_list_chung_tu_workbook,
    infer_list_chung_tu_filename,
)
from tpv_auto.models import ChiTietLine, PackingListLine
from tpv_auto.pdf_stamper import recalculate_and_export_pdf, recalculate_workbooks
from tpv_auto.readers import format_day_mon, read_master_catalog
from tpv_auto.sandbox_service import DEFAULT_BUNDLED_DIR, _verify_workbook_no_formula_errors
import pytest
from tpv_auto.workbook_builder import build_all_workbooks

_REAL_28DEC = Path(r"D:\TPV\2026\202612\20261228\28.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
_FORMULA_ERRORS = ("#REF!", "#N/A", "#VALUE!", "#NAME?", "#DIV/0!", "Err:")


def _assert_no_formula_errors(xlsx_path: Path) -> None:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        for sname in wb.sheetnames:
            ws = wb[sname]
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and any(err in v for err in _FORMULA_ERRORS):
                        raise AssertionError(
                            f"Formula error {v!r} in {xlsx_path.name} [{sname}] R{r}C{c}"
                        )
    finally:
        wb.close()


def _rewrite_row_ref(expr: str, old_r: int, new_r: int) -> str:
    return re.sub(rf"(?<!\$)\b([A-R]){old_r}\b", rf"\g<1>{new_r}", expr)


def _make_synthetic_n_parts_workbook(out_path: Path, n_parts: int) -> Path:
    tpl = DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx"
    shutil.copy2(tpl, out_path)
    catalog = read_master_catalog(tpl)
    parts = sorted(catalog.keys())[:n_parts]
    assert len(parts) == n_parts

    wb = openpyxl.load_workbook(out_path)
    try:
        ws = wb["Chi tiết hàng XH hàng ngày"]
        proto = {c: ws.cell(3, c).value for c in range(1, 18)}
        for r in range(3, 54):
            for c in range(1, 18):
                ws.cell(r, c).value = None
        for idx, part in enumerate(parts):
            r = 3 + idx
            for c, val in proto.items():
                if c == 1:
                    ws.cell(r, c).value = part
                elif c == 2:
                    ws.cell(r, c).value = 1
                elif c == 7:
                    ws.cell(r, c).value = idx + 1
                elif isinstance(val, ArrayFormula):
                    ws.cell(r, c).value = ArrayFormula(
                        ref=_rewrite_row_ref(val.ref, 3, r),
                        text=_rewrite_row_ref(val.text, 3, r),
                    )
                elif isinstance(val, str) and val.startswith("="):
                    ws.cell(r, c).value = _rewrite_row_ref(val, 3, r)
                else:
                    ws.cell(r, c).value = val
        wb.save(out_path)
    finally:
        wb.close()
    return out_path


def _build_sample_split_bundle(day_dir: Path, delivery_date: date) -> dict[str, Path]:
    tpl = DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx"
    catalog = read_master_catalog(tpl)
    part_b = "TYC1066-A/VI-02"
    part_v = "TYC7086-A/VI"
    master_b = catalog[part_b]
    master_v = catalog[part_v]

    tong_hop_out = day_dir / f"{format_day_mon(delivery_date)} Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx"
    shutil.copy2(tpl, tong_hop_out)

    # Deliberately put part_v before part_b so warehouse order != A->Z order
    chi_tiet = [
        ChiTietLine(part_no=part_v, ctns=10, pcs_per_ctn_override=None, pallet_no=1, highlight_hex=None),
        ChiTietLine(part_no=part_b, ctns=10, pcs_per_ctn_override=None, pallet_no=2, highlight_hex=None),
    ]
    qty_b = 10 * master_b.std_pcs_per_ctn
    qty_v = 10 * master_v.std_pcs_per_ctn
    nw_b = (Decimal(qty_b) * master_b.unit_weight_g) / Decimal(1000)
    nw_v = (Decimal(qty_v) * master_v.unit_weight_g) / Decimal(1000)

    pl_lines = [
        PackingListLine(
            pallet_no=1,
            is_first_in_pallet=True,
            part_no=part_v,
            part_name=master_v.part_name,
            lot_no="V/5104-261019005",
            spec=master_v.spec,
            ctns=10,
            total_pcs=qty_v,
            nw_kg=nw_v,
            gw_kg=nw_v + Decimal("5.0") + Decimal("10.5"),
            remark=f"{master_v.std_pcs_per_ctn}PCS/CTN*10",
            unit_weight_g=master_v.unit_weight_g,
        ),
        PackingListLine(
            pallet_no=2,
            is_first_in_pallet=True,
            part_no=part_b,
            part_name=master_b.part_name,
            lot_no="B02/5104-251127003",
            spec=master_b.spec,
            ctns=10,
            total_pcs=qty_b,
            nw_kg=nw_b,
            gw_kg=nw_b + Decimal("5.0") + Decimal("10.5"),
            remark=f"{master_b.std_pcs_per_ctn}PCS/CTN*10",
            unit_weight_g=master_b.unit_weight_g,
        ),
    ]

    all_allocs = allocate_fifo_pos(
        [
            {"po_num": "186096001", "item": part_b, "balance": qty_b + 500},
            {"po_num": "186113601", "item": part_v, "balance": qty_v + 500},
        ],
        {part_b: qty_b, part_v: qty_v},
    )
    invoice_base_no = f"TPV-VM{delivery_date.strftime('%y%m%d')}"
    decl_sets = build_declaration_sets(invoice_base_no, all_allocs, pl_lines, catalog)

    return build_all_workbooks(
        day_dir=day_dir,
        tong_hop_path=tong_hop_out,
        delivery_date=delivery_date,
        doc_date=date(2026, 12, 25),
        invoice_base_no=invoice_base_no,
        chi_tiet=chi_tiet,
        pl_lines=pl_lines,
        all_allocs=all_allocs,
        decl_sets=decl_sets,
        catalog=catalog,
    )


def test_build_list_chung_tu_sorts_array_formulas_and_groups_borders(tmp_path):
    src = tmp_path / _REAL_28DEC.name
    shutil.copy2(_REAL_28DEC, src)
    out = tmp_path / "28.Dec List chứng từ & BBGN PIONEER TPV.xlsx"

    truck = "99F-00966     Mr Huy"
    res = build_list_chung_tu_workbook(src, out, truck_info=truck)
    assert res == out
    assert out.is_file()

    recalculate_workbooks([out])
    _assert_no_formula_errors(out)

    wb_f = openpyxl.load_workbook(out, data_only=False)
    wb_v = openpyxl.load_workbook(out, data_only=True)
    try:
        assert wb_f.sheetnames == ["Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in", "bbgn "]

        ws_ct_f = wb_f["Chi tiết hàng XH hàng ngày"]
        parts = [str(ws_ct_f.cell(r, 1).value).strip() for r in range(3, 34)]
        assert parts == sorted(parts)
        assert parts[0] == "TYC5031-B/VI"
        assert parts[-1] == "TYP7056-A/VI"

        # Truck filled in I3:I33
        for r in range(3, 34):
            assert ws_ct_f.cell(r, 9).value == truck

        # ArrayFormula refs & text rewritten to match new row numbers without corrupting anchored ranges
        for r in range(3, 34):
            val_e = ws_ct_f.cell(r, 5).value
            val_h = ws_ct_f.cell(r, 8).value
            assert isinstance(val_e, ArrayFormula), f"E{r} should remain ArrayFormula, got {type(val_e)}"
            assert isinstance(val_h, ArrayFormula), f"H{r} should remain ArrayFormula, got {type(val_h)}"
            assert val_e.ref == f"E{r}"
            assert val_h.ref == f"H{r}"
            assert f"TRIM(A{r})" in val_e.text
            assert "'Tổng hợp'!$A:$A" in val_e.text
            assert f"TRIM(A{r})" in val_h.text
            assert "'Tổng hợp'!$A:$A" in val_h.text

        # Multi-row part TYC7086-A/VI (r8..r10): Outside Borders only
        assert [str(ws_ct_f.cell(r, 1).value).strip() for r in range(8, 11)] == ["TYC7086-A/VI"] * 3
        for r in range(8, 11):
            for c in range(1, 12):
                b = ws_ct_f.cell(r, c).border
                assert b.top.style == ("thin" if r == 8 else None), f"R{r}C{c} top={b.top.style}"
                assert b.bottom.style == ("thin" if r == 10 else None), f"R{r}C{c} bottom={b.bottom.style}"
                assert b.left.style == ("thin" if c == 1 else None), f"R{r}C{c} left={b.left.style}"
                assert b.right.style == ("thin" if c == 11 else None), f"R{r}C{c} right={b.right.style}"

        ws_ph_f = wb_f["TPV phôi in"]
        ws_ph_v = wb_v["TPV phôi in"]
        assert ws_ph_f["C2"].value == truck
        assert ws_ph_f["E3"].value == "12"
        assert ws_ph_f["F3"].value == "28"
        assert ws_ph_v["F42"].value == 339
        assert ws_ph_v["E42"].value == 99000

        merges = {str(m) for m in ws_ph_f.merged_cells.ranges}
        assert "A23:H41" in merges
        a23_border = ws_ph_f["A23"].border
        assert a23_border.diagonalUp is True
        assert a23_border.diagonal.style == "thin"

        for r in range(23, 42):
            for c in range(3, 7):
                assert ws_ph_f.cell(r, c).value is None, f"TPV phôi in R{r}C{c} not cleared"

        ws_bb_f = wb_f["bbgn "]
        ws_bb_v = wb_v["bbgn "]
        assert ws_bb_f["E3"].value == truck
        assert ws_bb_f["E40"].value == "=E3"
        assert ws_bb_v["E40"].value == truck
    finally:
        wb_f.close()
        wb_v.close()


def test_tpv_phoi_in_handles_35_and_36_unique_parts_without_stale_merge(tmp_path):
    # 35 unique parts -> rows 6..40 active, A41:H41 merged with upward diagonal slash
    src35 = _make_synthetic_n_parts_workbook(tmp_path / "src35.xlsx", 35)
    out35 = tmp_path / "out35.xlsx"
    build_list_chung_tu_workbook(src35, out35, truck_info="")

    wb35 = openpyxl.load_workbook(out35, data_only=False)
    try:
        ws35 = wb35["TPV phôi in"]
        merges35 = {str(m) for m in ws35.merged_cells.ranges}
        assert "A41:H41" in merges35
        assert ws35["A41"].border.diagonalUp is True
        assert ws35["A41"].border.diagonal.style == "thin"
        assert "L40&\" \"&K40" in str(ws35["C40"].value)
        for c in range(3, 7):
            assert ws35.cell(41, c).value is None
    finally:
        wb35.close()

    # 36 unique parts -> all rows 6..41 active, A41:H41 NOT merged, C41:F41 formulas restored
    src36 = _make_synthetic_n_parts_workbook(tmp_path / "src36.xlsx", 36)
    out36 = tmp_path / "out36.xlsx"
    build_list_chung_tu_workbook(src36, out36, truck_info="")

    wb36 = openpyxl.load_workbook(out36, data_only=False)
    try:
        ws36 = wb36["TPV phôi in"]
        merges36 = {str(m) for m in ws36.merged_cells.ranges}
        assert "A41:H41" not in merges36
        assert 'L41&" "&K41' in str(ws36["C41"].value)
        assert 'M41&"PCS/CTN*"&N41' in str(ws36["D41"].value)
        assert "M41*N41" in str(ws36["E41"].value)
        assert "N41+P41+R41" in str(ws36["F41"].value)
        assert not ws36["A41"].border.diagonalUp
        assert ws36["E41"].number_format == "#,##0"
    finally:
        wb36.close()


def test_build_list_chung_tu_is_idempotent_on_4_sheet_workbook(tmp_path):
    src = tmp_path / _REAL_28DEC.name
    shutil.copy2(_REAL_28DEC, src)
    first_out = tmp_path / "first.xlsx"
    second_out = tmp_path / "second.xlsx"

    build_list_chung_tu_workbook(src, first_out, truck_info="")
    truck = "29H-12345     Mr Nam"
    build_list_chung_tu_workbook(first_out, second_out, truck_info=truck)

    wb = openpyxl.load_workbook(second_out, data_only=False)
    try:
        assert wb.sheetnames == ["Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in", "bbgn "]
        ws_ct = wb["Chi tiết hàng XH hàng ngày"]
        parts = [str(ws_ct.cell(r, 1).value).strip() for r in range(3, 34)]
        assert parts == sorted(parts)
        for r in range(3, 34):
            assert ws_ct.cell(r, 9).value == truck

        # Borders intact on TYC7086-A/VI (r8..r10)
        assert ws_ct.cell(8, 1).border.top.style == "thin"
        assert ws_ct.cell(9, 1).border.top.style is None
        assert ws_ct.cell(10, 11).border.bottom.style == "thin"

        ws_ph = wb["TPV phôi in"]
        assert ws_ph["C2"].value == truck
        assert "A23:H41" in {str(m) for m in ws_ph.merged_cells.ranges}
        assert ws_ph["A23"].border.diagonalUp is True
        assert ws_ph["A23"].border.diagonal.style == "thin"

        ws_bb = wb["bbgn "]
        assert ws_bb["E3"].value == truck
        assert ws_bb["E40"].value == "=E3"
    finally:
        wb.close()


def test_initial_bundle_exports_standardized_blank_truck_list_chung_tu(tmp_path):
    wb_paths = _build_sample_split_bundle(tmp_path, date(2027, 1, 5))
    pdf_out = tmp_path / "TPV-VM270105.pdf"

    recalculate_and_export_pdf(
        workbooks_to_recalc=[
            wb_paths["tong_hop"],
            wb_paths["bbgn"],
            wb_paths["xnk"],
            wb_paths["khach_hang"],
        ],
        bbgn_copy_pair=None,
        khach_hang_xlsx=wb_paths["khach_hang"],
        tpv_root=DEFAULT_BUNDLED_DIR,
        dau_xlsx=DEFAULT_BUNDLED_DIR / ".0 Dấu.xlsx",
        pdf_out=pdf_out,
        split_mode=True,
    )

    wb_th = openpyxl.load_workbook(wb_paths["tong_hop"], data_only=False)
    try:
        assert len(wb_th.sheetnames) == 7
        assert wb_th["TPV phôi in"]["C2"].value is None
        assert wb_th["bbgn "]["E3"].value is None
    finally:
        wb_th.close()

    bbgn_path = wb_paths["bbgn"]
    assert bbgn_path.name == "05.Jan List chứng từ & BBGN PIONEER TPV.xlsx"
    _assert_no_formula_errors(bbgn_path)

    wb_bb = openpyxl.load_workbook(bbgn_path, data_only=False)
    try:
        assert wb_bb.sheetnames == ["Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in", "bbgn "]
        ws_ct = wb_bb["Chi tiết hàng XH hàng ngày"]
        assert ws_ct["A3"].value == "TYC1066-A/VI-02"
        assert ws_ct["A4"].value == "TYC7086-A/VI"
        assert ws_ct["I3"].value is None
        assert ws_ct["I4"].value is None

        ws_ph = wb_bb["TPV phôi in"]
        assert ws_ph["C2"].value is None
        assert ws_ph["E3"].value == "01"
        assert ws_ph["F3"].value == "05"
        assert "A8:H41" in {str(m) for m in ws_ph.merged_cells.ranges}
        assert ws_ph["A8"].border.diagonalUp is True
        assert ws_ph["A8"].border.diagonal.style == "thin"

        ws_b = wb_bb["bbgn "]
        assert ws_b["E3"].value is None
        assert ws_b["E40"].value == "=E3"
    finally:
        wb_bb.close()


def test_infer_list_chung_tu_filename(tmp_path):
    src = tmp_path / "tong_hop_nhap.xlsx"
    shutil.copy2(_REAL_28DEC, src)
    assert infer_list_chung_tu_filename(src) == "28.Dec List chứng từ & BBGN PIONEER TPV.xlsx"

    # Fallback when date cells are cleared, deriving zero-padded dd.mmm from filename
    wb = openpyxl.load_workbook(src)
    wb["Chi tiết hàng XH hàng ngày"]["K1"].value = None
    wb["bbgn "]["D4"].value = None
    fallback = tmp_path / "5.jan_upload.xlsx"
    wb.save(fallback)
    wb.close()
    assert infer_list_chung_tu_filename(fallback) == "05.Jan List chứng từ & BBGN PIONEER TPV.xlsx"

    for bad_name in ("00.jan_upload.xlsx", "32.jan_upload.xlsx"):
        bad_path = tmp_path / bad_name
        shutil.copy2(fallback, bad_path)
        with pytest.raises(ValueError):
            infer_list_chung_tu_filename(bad_path)


def test_rewrite_relative_row_refs_skips_cross_sheet_and_anchored_refs():
    assert _rewrite_relative_row_refs("Sheet2!A3+A3+$A3", 3, 5) == "Sheet2!A3+A5+$A3"
    assert _rewrite_relative_row_refs("IF(A3=\"\",'Tổng hợp'!A3,B3)", 3, 7) == (
        "IF(A7=\"\",'Tổng hợp'!A3,B7)"
    )


@pytest.mark.parametrize("err_token", ["#SPILL!", "#CALC!", "#NUM!"])
def test_verify_workbook_no_formula_errors_catches_dynamic_array_errors(tmp_path: Path, err_token: str):
    xp = tmp_path / f"err_{err_token.strip('#!?')}.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = err_token
    wb.save(xp)
    wb.close()

    with pytest.raises(ValueError, match=re.escape(err_token)):
        _verify_workbook_no_formula_errors(xp)
