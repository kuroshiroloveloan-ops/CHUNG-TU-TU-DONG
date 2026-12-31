from datetime import date
from decimal import Decimal
from pathlib import Path
import posixpath
import shutil
import xml.etree.ElementTree as ET
import zipfile
import openpyxl
import pypdf

from tpv_auto.fifo_po import allocate_fifo_pos, build_declaration_sets
from tpv_auto.models import ChiTietLine, MasterItem, PackingListLine
from tpv_auto.pdf_stamper import recalculate_and_export_pdf
from tpv_auto.readers import format_day_mon, prepare_daily_filenames, read_master_catalog
from tpv_auto.sandbox_service import DEFAULT_BUNDLED_DIR, ensure_bundled_dir, upsert_catalog_item
from tpv_auto.workbook_builder import build_all_workbooks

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


def _extract_pdf_stamp_boxes(pdf_path: Path) -> list[tuple[float, float]]:
    """Return (width_pt, height_pt) for each stamped page in pdf_path."""
    reader = pypdf.PdfReader(pdf_path)
    boxes: list[tuple[float, float]] = []
    for pg in reader.pages:
        page_boxes: list[tuple[float, float]] = []

        def _visitor(op, args, cm, tm):
            if op == b"Do":
                page_boxes.append((abs(float(cm[0])), abs(float(cm[3]))))

        pg.extract_text(visitor_operand_before=_visitor)
        boxes.extend(page_boxes)
    return boxes


def _build_sample_split_bundle(day_dir: Path, delivery_date: date) -> dict[str, Path]:
    tpl = DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx"
    catalog = read_master_catalog(tpl)
    part_b = "TYC1066-A/VI-02"
    part_v = "TYC7086-A/VI"
    master_b = catalog[part_b]
    master_v = catalog[part_v]

    tong_hop_out = day_dir / f"{format_day_mon(delivery_date)} Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx"
    shutil.copy2(tpl, tong_hop_out)

    chi_tiet = [
        ChiTietLine(part_no=part_b, ctns=10, pcs_per_ctn_override=None, pallet_no=1, highlight_hex=None),
        ChiTietLine(part_no=part_v, ctns=10, pcs_per_ctn_override=None, pallet_no=2, highlight_hex=None),
    ]
    qty_b = 10 * master_b.std_pcs_per_ctn
    qty_v = 10 * master_v.std_pcs_per_ctn
    nw_b = (Decimal(qty_b) * master_b.unit_weight_g) / Decimal(1000)
    nw_v = (Decimal(qty_v) * master_v.unit_weight_g) / Decimal(1000)

    pl_lines = [
        PackingListLine(
            pallet_no=1,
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
        PackingListLine(
            pallet_no=2,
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


def test_format_day_mon_and_prepare_daily_filenames_use_dd_mmm(tmp_path):
    assert format_day_mon(date(2027, 1, 5)) == "05.Jan"
    assert format_day_mon(date(2026, 12, 9)) == "09.Dec"
    assert format_day_mon(date(2026, 12, 29)) == "29.Dec"

    (tmp_path / ".Jan Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx").write_bytes(b"1")
    (tmp_path / "PIONEER TPV - hàng xuất .Jan.xlsx").write_bytes(b"2")
    (tmp_path / "Biên bản giao hàng Vonmax .Jan.xlsx").write_bytes(b"3")
    (tmp_path / "tpv 05.01.xlsm").write_bytes(b"4")

    paths = prepare_daily_filenames(tmp_path, date(2027, 1, 5))
    assert paths["tong_hop"].name == "05.Jan Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx"
    assert paths["hang_xuat"].name == "PIONEER TPV - hàng xuất 05.Jan.xlsx"
    assert paths["bbgh"].name == "Biên bản giao hàng Vonmax 05.Jan.xlsx"


def test_tpv_phoi_in_month_cell_is_zero_padded_in_both_workbooks(tmp_path):
    wb_paths = _build_sample_split_bundle(tmp_path, date(2027, 1, 5))
    assert wb_paths["tong_hop"].name == "05.Jan Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx"
    assert wb_paths["bbgn"].name == "05.Jan List chứng từ & BBGN PIONEER TPV.xlsx"

    for key in ("tong_hop", "bbgn"):
        wb = openpyxl.load_workbook(wb_paths[key], data_only=False)
        try:
            ws_phoi = wb["TPV phôi in"]
            assert ws_phoi["E3"].value == "01"
            assert ws_phoi["F3"].value == "05"
        finally:
            wb.close()


def test_split_declaration_sheets_default_zoom_is_55_percent(tmp_path):
    wb_paths = _build_sample_split_bundle(tmp_path, date(2027, 1, 5))
    expected_sheets = [
        "Invoice",
        "TPV-VM270105-1",
        "TPV-VM270105-2",
        "Packing list",
        "Packing list-1",
        "Packing list-2",
        "SALES CONTRACT",
        "SALES CONTRACT-1",
        "SALES CONTRACT-2",
    ]

    for key in ("khach_hang", "xnk"):
        wb = openpyxl.load_workbook(wb_paths[key])
        try:
            assert wb.sheetnames == expected_sheets
            for sname in expected_sheets:
                sv = wb[sname].sheet_view
                assert sv.zoomScale == 55, f"{key} [{sname}] zoomScale={sv.zoomScale}"
                assert sv.zoomScaleNormal == 55, f"{key} [{sname}] zoomScaleNormal={sv.zoomScaleNormal}"
        finally:
            wb.close()


def test_pdf_stamp_is_scaled_down_and_excel_recalc_preserves_55_zoom(tmp_path):
    wb_paths = _build_sample_split_bundle(tmp_path, date(2027, 1, 5))
    pdf_out = tmp_path / "TPV-VM270105.pdf"

    recalculate_and_export_pdf(
        workbooks_to_recalc=[wb_paths["tong_hop"], wb_paths["bbgn"], wb_paths["xnk"], wb_paths["khach_hang"]],
        bbgn_copy_pair=None,
        khach_hang_xlsx=wb_paths["khach_hang"],
        tpv_root=DEFAULT_BUNDLED_DIR,
        dau_xlsx=DEFAULT_BUNDLED_DIR / ".0 Dấu.xlsx",
        pdf_out=pdf_out,
        split_mode=True,
    )

    # 1. Verify Excel COM Save() preserved 55% zoom on all 9 sheets of KHÁCH HÀNG & XNK
    for key in ("khach_hang", "xnk"):
        wb = openpyxl.load_workbook(wb_paths[key])
        try:
            for ws in wb.worksheets:
                assert ws.sheet_view.zoomScale == 55, f"Post-COM {key} [{ws.title}] zoom={ws.sheet_view.zoomScale}"
        finally:
            wb.close()

    # 2. Verify TPV phôi in E3='01' survived Excel COM Save() without turning back into integer 1
    for key in ("tong_hop", "bbgn"):
        wb = openpyxl.load_workbook(wb_paths[key], data_only=True)
        try:
            ws_phoi = wb["TPV phôi in"]
            val_e3 = ws_phoi["E3"].value
            fmt_e3 = ws_phoi["E3"].number_format
            assert val_e3 == "01" or (val_e3 == 1 and fmt_e3 == "00"), (
                f"Post-COM {key} E3={val_e3!r} fmt={fmt_e3!r}"
            )
        finally:
            wb.close()

    # 3. Verify PDF stamp bounding boxes on Invoice (p1-2), Packing List (p3-4), Sales Contract (p5-6)
    boxes = _extract_pdf_stamp_boxes(pdf_out)
    assert len(boxes) == 6
    inv_w, inv_h = boxes[0]
    pl_w, pl_h = boxes[2]
    sc_w, sc_h = boxes[4]

    # Previously bot produced: Invoice (153.6 x 103.6), PL (134.6 x 90.7), SC (130.3 x 87.8)
    # Human reference is ~:    Invoice (124.0 x 87.6),  PL (85.3 x 60.2),  SC (96.4 x 68.2)
    assert 65.0 <= inv_h <= 88.0 and inv_w <= 128.0, f"Invoice stamp still too large: {inv_w}x{inv_h}"
    assert 45.0 <= pl_h <= 63.0 and pl_w <= 90.0, f"Packing List stamp still too large: {pl_w}x{pl_h}"
    assert 52.0 <= sc_h <= 70.0 and sc_w <= 100.0, f"Sales Contract stamp still too large: {sc_w}x{sc_h}"


def test_customer_sales_contract_buyer_signature_fonts_and_row_heights(tmp_path):
    wb_paths = _build_sample_split_bundle(tmp_path, date(2027, 1, 5))

    wb_kh = openpyxl.load_workbook(wb_paths["khach_hang"])
    try:
        for sname in ("SALES CONTRACT", "SALES CONTRACT-1", "SALES CONTRACT-2"):
            ws = wb_kh[sname]
            gm_row = next(
                (r for r in range(20, ws.max_row + 1) if ws.cell(r, 8).value == "GENERAL MANAGER"),
                None,
            )
            assert gm_row is not None, f"Missing GENERAL MANAGER on {sname}"
            vinh_row = gm_row + 1

            gm_cell = ws.cell(gm_row, 8)
            vinh_cell = ws.cell(vinh_row, 8)
            assert vinh_cell.value == "LUONG XUAN VINH"

            assert gm_cell.font.name == "Times New Roman"
            assert gm_cell.font.size == 16
            assert gm_cell.font.bold is True
            assert ws.row_dimensions[gm_row].height == 30.0

            assert vinh_cell.font.name == "Times New Roman"
            assert vinh_cell.font.size == 30
            assert vinh_cell.font.bold is True
            assert ws.row_dimensions[vinh_row].height == 50.0
    finally:
        wb_kh.close()

    wb_xnk = openpyxl.load_workbook(wb_paths["xnk"])
    try:
        for sname in ("SALES CONTRACT", "SALES CONTRACT-1", "SALES CONTRACT-2"):
            ws = wb_xnk[sname]
            assert all(ws.cell(r, 8).value != "LUONG XUAN VINH" for r in range(20, ws.max_row + 1))
    finally:
        wb_xnk.close()


def test_bundle_and_catalog_upsert_preserve_locked_default_row_heights(tmp_path: Path):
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

    for key in ("tong_hop", "bbgn"):
        _, bb_rows = _read_effective_sheet_row_heights(wb_paths[key], "bbgn ")
        assert bb_rows[1][0] == 15.0 and bb_rows[1][2] == "1", f"{key} bbgn R1={bb_rows.get(1)}"
        assert bb_rows[38][0] == 15.0 and bb_rows[38][2] == "1", f"{key} bbgn R38={bb_rows.get(38)}"
        _, th_rows = _read_effective_sheet_row_heights(wb_paths[key], "Tổng hợp")
        assert th_rows[59][0] == 15.0 and th_rows[59][2] == "1", f"{key} Tổng hợp R59={th_rows.get(59)}"

    for key in ("xnk", "khach_hang"):
        for inv_sheet in ("Invoice", "TPV-VM270105-1", "TPV-VM270105-2"):
            _, inv_rows = _read_effective_sheet_row_heights(wb_paths[key], inv_sheet)
            for r in (1, 2, 3, 4):
                assert inv_rows[r][0] == 15.0 and inv_rows[r][2] == "1", (
                    f"{key} [{inv_sheet}] R{r}={inv_rows.get(r)}"
                )

    bdir = ensure_bundled_dir(tmp_path / "custom_bundled")
    upsert_catalog_item(
        MasterItem(
            part_no="TEST-NEW-01",
            part_name="RING DAMPER",
            spec="100*100",
            unit_weight_g=Decimal("12.5"),
            unit_price_usd=Decimal("0.15"),
            std_pcs_per_ctn=200,
        ),
        bundled_dir=bdir,
    )
    tpl_saved = bdir / "template_tong_hop.xlsx"
    _, tpl_bb = _read_effective_sheet_row_heights(tpl_saved, "bbgn ")
    assert tpl_bb[1] == (15.0, "15", "1")
    assert tpl_bb[38] == (15.0, "15", "1")
    _, tpl_inv = _read_effective_sheet_row_heights(tpl_saved, "Invoice")
    for r in (1, 2, 3, 4):
        assert tpl_inv[r] == (15.0, "15", "1")
