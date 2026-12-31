from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path
import posixpath
import re
import shutil
import xml.etree.ElementTree as ET
import zipfile
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.formula import ArrayFormula

from tpv_auto.fifo_po import allocate_fifo_pos, build_declaration_sets
from tpv_auto.list_chung_tu import (
    MultiTruckValidationError,
    TruckAssignment,
    _rewrite_relative_row_refs,
    build_list_chung_tu_workbook,
    extract_driver_short_name,
    infer_list_chung_tu_filename,
    inspect_list_chung_tu_pallets,
    parse_pallet_spec,
    resolve_unique_driver_names,
)
from tpv_auto.models import ChiTietLine, PackingListLine
from tpv_auto.pdf_stamper import recalculate_and_export_pdf, recalculate_workbooks
from tpv_auto.readers import format_day_mon, read_master_catalog
from tpv_auto.sandbox_service import DEFAULT_BUNDLED_DIR, _verify_workbook_no_formula_errors
import pytest
from tpv_auto.workbook_builder import build_all_workbooks

def _resolve_tpv_202612_file(day_folder: str, filename: str) -> Path:
    base = Path(r"D:\TPV\2026\202612")
    direct = base / day_folder / filename
    if direct.is_file():
        return direct
    archived = base / "LIST CHỨNG TỪ" / day_folder / filename
    if archived.is_file():
        return archived
    return direct


_REAL_28DEC = _resolve_tpv_202612_file("20261228", "28.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
_REAL_29DEC = _resolve_tpv_202612_file("20261229", "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
_FORMULA_ERRORS = ("#REF!", "#N/A", "#VALUE!", "#NAME?", "#DIV/0!", "Err:")
_OOXML_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _read_effective_sheet_row_heights(
    xlsx_path: Path,
    sheet_name: str,
) -> tuple[float, dict[int, tuple[float, str | None, str | None]]]:
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map: dict[str, str] = {}
        for el in rels_xml:
            tgt = el.attrib["Target"]
            rel_map[el.attrib["Id"]] = (
                tgt.lstrip("/")
                if tgt.startswith("/")
                else posixpath.normpath(posixpath.join("xl", tgt))
            )
        for sh in wb_xml.findall(f".//{_OOXML_NS}sheet"):
            if sh.attrib.get("name") == sheet_name:
                rid = next(v for k, v in sh.attrib.items() if k.endswith("}id"))
                sxml = ET.fromstring(zf.read(rel_map[rid]))
                sfp = sxml.find(f"{_OOXML_NS}sheetFormatPr")
                def_ht = (
                    float(sfp.attrib["defaultRowHeight"])
                    if sfp is not None and "defaultRowHeight" in sfp.attrib
                    else 15.0
                )
                rows: dict[int, tuple[float, str | None, str | None]] = {}
                for r_el in sxml.findall(f".//{_OOXML_NS}row"):
                    rn = int(r_el.attrib["r"])
                    eff = float(r_el.attrib["ht"]) if "ht" in r_el.attrib else def_ht
                    rows[rn] = (eff, r_el.attrib.get("ht"), r_el.attrib.get("customHeight"))
                return def_ht, rows
    raise KeyError(f"Sheet {sheet_name!r} not found in {xlsx_path}")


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

        # Truck filled in I3:I33 and all odd-carton data cell fills removed while header Row 2 stays colored
        for c in range(1, 12):
            assert ws_ct_f.cell(2, c).fill.fill_type == "solid"
        for r in range(3, 34):
            assert ws_ct_f.cell(r, 9).value == truck
            for c in range(1, 18):
                assert ws_ct_f.cell(r, c).fill.fill_type is None, (
                    f"Expected No Fill on data cell R{r}C{c}, got {ws_ct_f.cell(r, c).fill.fill_type}"
                )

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


def test_build_list_chung_tu_preserves_all_original_row_heights_before_and_after_recalc(
    tmp_path: Path,
) -> None:
    src = tmp_path / _REAL_28DEC.name
    shutil.copy2(_REAL_28DEC, src)
    out = tmp_path / "28.Dec List chứng từ & BBGN PIONEER TPV.xlsx"
    out2 = tmp_path / "28.Dec List chứng từ & BBGN PIONEER TPV - pass2.xlsx"

    build_list_chung_tu_workbook(src, out, truck_info="99E-01279     Mr Từ")

    # 1. Direct openpyxl output (as opened directly in WPS Office / Excel without COM recalc)
    wb_pre = openpyxl.load_workbook(out, data_only=False)
    try:
        assert wb_pre["bbgn "].row_dimensions[1].height == 15.0
        assert wb_pre["bbgn "].row_dimensions[2].height == 33.0
        assert wb_pre["bbgn "].row_dimensions[3].height == 27.0
        assert wb_pre["bbgn "].row_dimensions[38].height == 15.0
        assert wb_pre["bbgn "].row_dimensions[39].height == 33.0
        assert wb_pre["Tổng hợp"].row_dimensions[59].height == 15.0
    finally:
        wb_pre.close()

    # 2. After Excel COM recalculate_workbooks Save(), every row on all 4 sheets must match source
    recalculate_workbooks([out])

    for sname in ("Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in", "bbgn "):
        def_src, rows_src = _read_effective_sheet_row_heights(src, sname)
        def_out, rows_out = _read_effective_sheet_row_heights(out, sname)
        assert def_out == def_src
        for r in sorted(set(rows_src) | set(rows_out)):
            h_src = rows_src.get(r, (def_src, None, None))[0]
            h_out = rows_out.get(r, (def_out, None, None))[0]
            assert abs(h_src - h_out) <= 0.01, (
                f"[{sname}] Row {r} height changed from {h_src} to {h_out} "
                f"(src={rows_src.get(r)}, out={rows_out.get(r)})"
            )

    _, bb_rows_out = _read_effective_sheet_row_heights(out, "bbgn ")
    assert bb_rows_out[1][0] == 15.0 and bb_rows_out[1][2] == "1"
    assert bb_rows_out[38][0] == 15.0 and bb_rows_out[38][2] == "1"

    # 3. Second pass on post-Excel-COM 4-sheet output remains idempotent
    build_list_chung_tu_workbook(out, out2, truck_info="29H-12345     Mr Nam")
    recalculate_workbooks([out2])
    _, bb_rows_out2 = _read_effective_sheet_row_heights(out2, "bbgn ")
    assert bb_rows_out2[1][0] == 15.0 and bb_rows_out2[1][2] == "1"
    assert bb_rows_out2[38][0] == 15.0 and bb_rows_out2[38][2] == "1"


def test_tpv_phoi_in_preserves_unmerged_custom_row_height_and_normalizes_unmerged_slash_rows(
    tmp_path: Path,
) -> None:
    src10 = _make_synthetic_n_parts_workbook(tmp_path / "src10.xlsx", 10)
    wb_in = openpyxl.load_workbook(src10)
    try:
        wb_in["TPV phôi in"].row_dimensions[8].height = 38.5
        wb_in.save(src10)
    finally:
        wb_in.close()

    out10 = tmp_path / "out10.xlsx"
    build_list_chung_tu_workbook(src10, out10, truck_info="99E-01279     Mr Từ")
    wb10 = openpyxl.load_workbook(out10, data_only=False)
    try:
        assert wb10["TPV phôi in"].row_dimensions[8].height == 38.5
        assert wb10["TPV phôi in"].row_dimensions[6].height == 25.3
    finally:
        wb10.close()

    src36 = _make_synthetic_n_parts_workbook(tmp_path / "src36_h.xlsx", 36)
    out36 = tmp_path / "out36_h.xlsx"
    build_list_chung_tu_workbook(src36, out36, truck_info="99E-01279     Mr Từ")
    wb36 = openpyxl.load_workbook(out36, data_only=False)
    try:
        # Row 41 was merged A41:H41 at 91.0 pt in template; once activated for 36th part, normalized to 25.3
        assert wb36["TPV phôi in"].row_dimensions[41].height == 25.3
    finally:
        wb36.close()


def test_chi_tiet_sort_does_not_leak_previous_row_cell_styles(tmp_path: Path) -> None:
    src2 = _make_synthetic_n_parts_workbook(tmp_path / "src2.xlsx", 2)
    wb_in = openpyxl.load_workbook(src2)
    try:
        ws = wb_in["Chi tiết hàng XH hàng ngày"]
        # Swap order so row 3 > row 4 alphabetically, and put custom font + fill on helper col O3 only
        p_first = str(ws.cell(3, 1).value)
        p_second = str(ws.cell(4, 1).value)
        assert p_first < p_second
        ws.cell(3, 1).value = p_second
        ws.cell(4, 1).value = p_first
        ws.cell(3, 15).font = Font(bold=True)
        ws.cell(3, 15).fill = PatternFill(fill_type="solid", start_color="FFFF00", end_color="FFFF00")
        # Remove O4 cell completely so saved XML has no <c r="O4"> entry (has_style == False on load)
        ws._cells.pop((4, 15), None)
        wb_in.save(src2)
    finally:
        wb_in.close()

    out2 = tmp_path / "out2.xlsx"
    build_list_chung_tu_workbook(src2, out2, truck_info="99E-01279     Mr Từ")
    wb_out = openpyxl.load_workbook(out2, data_only=False)
    try:
        ws_out = wb_out["Chi tiết hàng XH hàng ngày"]
        assert ws_out.cell(3, 1).value == p_first
        assert ws_out.cell(4, 1).value == p_second
        assert not ws_out.cell(3, 15).font.bold
        assert ws_out.cell(4, 15).font.bold is True
        # Data rows must always have No Fill after processing
        assert ws_out.cell(3, 15).fill.fill_type is None
        assert ws_out.cell(4, 15).fill.fill_type is None
    finally:
        wb_out.close()


def test_parse_pallet_spec_and_driver_short_names():
    # Supports Zalo '+' format, commas, spaces, ranges, and P prefixes
    assert parse_pallet_spec("13+5+3+1+4+11+12") == [1, 3, 4, 5, 11, 12, 13]
    assert parse_pallet_spec("2, 6-10, 14..21") == [
        2, 6, 7, 8, 9, 10, 14, 15, 16, 17, 18, 19, 20, 21
    ]
    assert parse_pallet_spec("P1; P3 - P5 / Pallet 8") == [1, 3, 4, 5, 8]

    with pytest.raises(MultiTruckValidationError):
        parse_pallet_spec("")
    with pytest.raises(MultiTruckValidationError):
        parse_pallet_spec("10-5")
    with pytest.raises(MultiTruckValidationError):
        parse_pallet_spec("1, abc")

    assert extract_driver_short_name("99H-04800     Mr Dũng") == "Dũng"
    assert extract_driver_short_name("99H-18761      Mr. Huy") == "Huy"
    assert extract_driver_short_name("29C-123.45 Anh Tuấn") == "Tuấn"
    assert extract_driver_short_name("99E-01279 Từ") == "Từ"
    assert resolve_unique_driver_names(
        ["99F-00966 Mr Huy", "99H-18761 Mr Huy", "99H-04800 Mr Dũng"]
    ) == ["Huy 1", "Huy 2", "Dũng"]


def test_multi_truck_29dec_matches_human_demo_and_reconciles_100_percent(tmp_path: Path):
    src = tmp_path / _REAL_29DEC.name
    shutil.copy2(_REAL_29DEC, src)

    info = inspect_list_chung_tu_pallets(src)
    assert info["total_pallets"] == 21
    assert info["total_ctns"] == 912
    assert [p["pallet_no"] for p in info["pallets"]] == list(range(1, 22))

    out = tmp_path / "29.Dec List chứng từ & BBGN PIONEER TPV.xlsx"
    assignments = [
        TruckAssignment(
            truck_info="99H-04800     Mr Dũng",
            pallets=tuple(parse_pallet_spec("2, 6-10, 14-21")),
        ),
        TruckAssignment(
            truck_info="99H-18761      Mr Huy",
            pallets=tuple(parse_pallet_spec("13+5+3+1+4+11+12")),
        ),
    ]
    build_list_chung_tu_workbook(src, out, truck_assignments=assignments)
    recalculate_workbooks([out])
    _assert_no_formula_errors(out)

    wb_f = openpyxl.load_workbook(out, data_only=False)
    wb_v = openpyxl.load_workbook(out, data_only=True)
    try:
        assert wb_f.sheetnames == [
            "Tổng hợp",
            "Chi tiết hàng XH",
            "Chi tiết hàng XH Dũng",
            "TPV phôi in Dũng",
            "bbgn Dũng",
            "Chi tiết hàng XH Huy",
            "TPV phôi in Huy",
            "bbgn Huy",
        ]

        # Master 'Chi tiết hàng XH' keeps all 51 rows in pallet order 1..21 with per-row truck stamped
        ws_m_f = wb_f["Chi tiết hàng XH"]
        ws_m_v = wb_v["Chi tiết hàng XH"]
        assert ws_m_f.cell(3, 7).value == 1 and ws_m_f.cell(3, 9).value == "99H-18761      Mr Huy"
        assert ws_m_f.cell(4, 7).value == 2 and ws_m_f.cell(4, 9).value == "99H-04800     Mr Dũng"
        assert ws_m_v["B54"].value == 912
        assert ws_m_v["D54"].value == 266600
        assert ws_m_v["D55"].value == 21

        # Header Row 2 keeps yellow fill while ALL data rows on master & per-truck sheets have No Fill
        for ct_name, last_r in (("Chi tiết hàng XH", 53), ("Chi tiết hàng XH Dũng", 46), ("Chi tiết hàng XH Huy", 9)):
            ws_chk = wb_f[ct_name]
            for c in range(1, 12):
                assert ws_chk.cell(2, c).fill.fill_type == "solid", f"[{ct_name}] Header R2C{c} lost fill"
            for r in range(3, last_r + 1):
                for c in range(1, 18):
                    assert ws_chk.cell(r, c).fill.fill_type is None, (
                        f"[{ct_name}] Data cell R{r}C{c} still has fill {ws_chk.cell(r, c).fill.fill_type}"
                    )

        # Truck 1 (Dũng): 14 pallets, sorted A->Z, outside group borders, 598 ctns, 193,560 pcs
        ws_d_f = wb_f["Chi tiết hàng XH Dũng"]
        ws_d_v = wb_v["Chi tiết hàng XH Dũng"]
        d_parts = [str(ws_d_f.cell(r, 1).value).strip() for r in range(3, 47)]
        assert len(d_parts) == 44
        assert d_parts == sorted(d_parts)
        assert ws_d_v["B47"].value == 598
        assert ws_d_v["D47"].value == 193560
        assert ws_d_v["D48"].value == 14
        assert ws_d_f.sheet_view.zoomScale == 55

        ws_pd_f = wb_f["TPV phôi in Dũng"]
        ws_pd_v = wb_v["TPV phôi in Dũng"]
        assert ws_pd_f["C2"].value == "99H-04800     Mr Dũng"
        assert ws_pd_f["E3"].value == "12" and ws_pd_f["F3"].value == "29"
        assert "A31:H41" in {str(m) for m in ws_pd_f.merged_cells.ranges}
        assert ws_pd_f["A31"].border.diagonalUp is True
        assert ws_pd_v["E42"].value == 193560
        assert ws_pd_v["F42"].value == 598
        assert ws_pd_f.sheet_view.view == "pageBreakPreview"
        assert ws_pd_f.sheet_view.zoomScale == 55

        ws_bd_v = wb_v["bbgn Dũng"]
        assert ws_bd_v["E3"].value == "99H-04800     Mr Dũng"
        assert ws_bd_v["E40"].value == "99H-04800     Mr Dũng"
        assert ws_bd_v["E18"].value == "14 pallet gỗ"
        assert ws_bd_v["K17"].value == 355
        assert ws_bd_v["H19"].value == 243
        assert "355 thùng nhựa xanh + 243 thùng nhựa tím" == ws_bd_v["E19"].value

        # Truck 2 (Huy): 7 pallets, sorted A->Z, 314 ctns, 73,040 pcs
        ws_h_f = wb_f["Chi tiết hàng XH Huy"]
        ws_h_v = wb_v["Chi tiết hàng XH Huy"]
        h_parts = [str(ws_h_f.cell(r, 1).value).strip() for r in range(3, 10)]
        assert len(h_parts) == 7
        assert h_parts == sorted(h_parts)
        assert ws_h_v["B10"].value == 314
        assert ws_h_v["D10"].value == 73040
        assert ws_h_v["D11"].value == 7

        ws_ph_f = wb_f["TPV phôi in Huy"]
        ws_ph_v = wb_v["TPV phôi in Huy"]
        assert ws_ph_f["C2"].value == "99H-18761      Mr Huy"
        assert "A11:H41" in {str(m) for m in ws_ph_f.merged_cells.ranges}
        assert ws_ph_f["A11"].border.diagonalUp is True
        assert ws_ph_v["E42"].value == 73040
        assert ws_ph_v["F42"].value == 314

        ws_bh_v = wb_v["bbgn Huy"]
        assert ws_bh_v["E18"].value == "7 pallet gỗ"
        assert ws_bh_v["K17"].value == 150
        assert ws_bh_v["H19"].value == 164
        assert "150 thùng nhựa xanh + 164 thùng nhựa tím" == ws_bh_v["E19"].value

        # Locked 15pt banner row heights preserved on both bbgn sheets after Excel COM Save()
        for bb_sheet in ("bbgn Dũng", "bbgn Huy"):
            _, bb_rows = _read_effective_sheet_row_heights(out, bb_sheet)
            assert bb_rows[1][0] == 15.0 and bb_rows[1][2] == "1"
            assert bb_rows[38][0] == 15.0 and bb_rows[38][2] == "1"
    finally:
        wb_f.close()
        wb_v.close()

    # Re-running 3 trucks on the already-split multi-truck output must also be 100% idempotent
    out_3trucks = tmp_path / "29.Dec_3trucks.xlsx"
    build_list_chung_tu_workbook(
        out,
        out_3trucks,
        truck_assignments=[
            TruckAssignment("99H-04800 Mr Dũng", tuple(range(1, 8))),
            TruckAssignment("99H-18761 Mr Huy", tuple(range(8, 15))),
            TruckAssignment("99E-01279 Mr Từ", tuple(range(15, 22))),
        ],
    )
    recalculate_workbooks([out_3trucks])
    _assert_no_formula_errors(out_3trucks)
    wb3 = openpyxl.load_workbook(out_3trucks, data_only=True)
    try:
        assert wb3.sheetnames == [
            "Tổng hợp",
            "Chi tiết hàng XH",
            "Chi tiết hàng XH Dũng",
            "TPV phôi in Dũng",
            "bbgn Dũng",
            "Chi tiết hàng XH Huy",
            "TPV phôi in Huy",
            "bbgn Huy",
            "Chi tiết hàng XH Từ",
            "TPV phôi in Từ",
            "bbgn Từ",
        ]
        tot_pcs = (
            wb3["TPV phôi in Dũng"]["E42"].value
            + wb3["TPV phôi in Huy"]["E42"].value
            + wb3["TPV phôi in Từ"]["E42"].value
        )
        tot_ctns = (
            wb3["TPV phôi in Dũng"]["F42"].value
            + wb3["TPV phôi in Huy"]["F42"].value
            + wb3["TPV phôi in Từ"]["F42"].value
        )
        assert tot_pcs == 266600
        assert tot_ctns == 912
    finally:
        wb3.close()

    # Converting back from a multi-truck workbook to 1-truck mode restores 4 standard sheets cleanly
    out_1truck = tmp_path / "29.Dec_back_to_1truck.xlsx"
    build_list_chung_tu_workbook(out_3trucks, out_1truck, truck_info="99F-00966     Mr Nam")
    recalculate_workbooks([out_1truck])
    _assert_no_formula_errors(out_1truck)
    wb1 = openpyxl.load_workbook(out_1truck, data_only=True)
    try:
        assert wb1.sheetnames == ["Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in", "bbgn "]
        assert wb1["TPV phôi in"]["E42"].value == 266600
        assert wb1["TPV phôi in"]["F42"].value == 912
        assert wb1["bbgn "]["E18"].value == "21 pallet gỗ"
        assert wb1["bbgn "]["E40"].value == "99F-00966     Mr Nam"
    finally:
        wb1.close()


def test_multi_truck_validation_rejects_missing_duplicate_or_unknown_pallets(tmp_path: Path):
    src = _make_synthetic_n_parts_workbook(tmp_path / "src6.xlsx", 6)
    out = tmp_path / "out.xlsx"

    # Overlapping pallet 3
    with pytest.raises(MultiTruckValidationError, match="trùng"):
        build_list_chung_tu_workbook(
            src,
            out,
            truck_assignments=[
                TruckAssignment("99H-04800 Mr Dũng", (1, 2, 3)),
                TruckAssignment("99H-18761 Mr Huy", (3, 4, 5, 6)),
            ],
        )

    # Missing pallet 6
    with pytest.raises(MultiTruckValidationError, match="chưa được phân bổ"):
        build_list_chung_tu_workbook(
            src,
            out,
            truck_assignments=[
                TruckAssignment("99H-04800 Mr Dũng", (1, 2, 3)),
                TruckAssignment("99H-18761 Mr Huy", (4, 5)),
            ],
        )

    # Non-existent pallet 99
    with pytest.raises(MultiTruckValidationError, match="không có trong lô"):
        build_list_chung_tu_workbook(
            src,
            out,
            truck_assignments=[
                TruckAssignment("99H-04800 Mr Dũng", (1, 2, 3)),
                TruckAssignment("99H-18761 Mr Huy", (4, 5, 6, 99)),
            ],
        )
