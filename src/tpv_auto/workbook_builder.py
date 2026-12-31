from __future__ import annotations

from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from tpv_auto.list_chung_tu import build_list_chung_tu_workbook
from tpv_auto.models import (
    ChiTietLine,
    DeclarationSet,
    MasterItem,
    PackingListLine,
    PoLineAllocation,
)
from tpv_auto.readers import format_day_mon
from tpv_auto.usd_words import usd_to_say_total
from tpv_auto.xlsx_preserve import load_workbook_preserving_row_heights


@dataclass
class _CellSnap:
    value: object
    has_style: bool
    font: object
    fill: object
    border: object
    alignment: object
    number_format: str


@dataclass
class _RowSnap:
    height: float | None
    cells: dict[int, _CellSnap]


def _snap_row(ws, row_idx: int, max_col: int) -> _RowSnap:
    height = ws.row_dimensions[row_idx].height
    cells: dict[int, _CellSnap] = {}
    for c in range(1, max_col + 1):
        cell = ws.cell(row_idx, c)
        cells[c] = _CellSnap(
            value=cell.value,
            has_style=cell.has_style,
            font=copy(cell.font) if cell.has_style else None,
            fill=copy(cell.fill) if cell.has_style else None,
            border=copy(cell.border) if cell.has_style else None,
            alignment=copy(cell.alignment) if cell.has_style else None,
            number_format=cell.number_format,
        )
    return _RowSnap(height=height, cells=cells)


def _apply_row_snap(ws, row_idx: int, snap: _RowSnap, copy_values: bool = False) -> None:
    if snap.height is not None:
        ws.row_dimensions[row_idx].height = snap.height
    for c, cs in snap.cells.items():
        dst = ws.cell(row_idx, c)
        if copy_values:
            dst.value = cs.value
        if cs.has_style:
            dst.font = copy(cs.font)
            dst.fill = copy(cs.fill)
            dst.border = copy(cs.border)
            dst.alignment = copy(cs.alignment)
            dst.number_format = cs.number_format


def _clear_rows(ws, start_row: int, end_row: int, max_col: int) -> None:
    empty_fill = PatternFill(fill_type=None)
    for r in range(start_row, end_row + 1):
        ws.row_dimensions[r].height = None
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.value = None
            cell.fill = copy(empty_fill)
            cell.border = openpyxl.styles.Border()


def _unmerge_from_row(ws, min_row_threshold: int) -> None:
    to_remove = [
        rng for rng in list(ws.merged_cells.ranges) if rng.min_row >= min_row_threshold
    ]
    for rng in to_remove:
        ws.unmerge_cells(str(rng))


def _num_or_int(dec: Decimal) -> int | float:
    if dec == dec.to_integral_value():
        return int(dec)
    return float(dec)


def _compute_invoice_total_usd(
    allocations: list[PoLineAllocation],
    catalog: dict[str, MasterItem],
) -> Decimal:
    total = Decimal("0.00")
    for a in allocations:
        price = catalog[a.part_no].unit_price_usd
        line_usd = (price * Decimal(a.qty_pcs)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        total += line_usd
    return total


def _update_chi_tiet_and_bbgn(
    wb: openpyxl.Workbook,
    delivery_date: date,
    invoice_base_no: str,
    chi_tiet: list[ChiTietLine],
    total_pallets: int,
) -> None:
    ws = wb["Chi tiết hàng XH hàng ngày"]

    # Locate existing summary row in template (col B has AGGREGATE or SUM over B3:...)
    old_sum_row: int | None = None
    for r in range(3, ws.max_row + 1):
        val = ws.cell(r, 2).value
        if isinstance(val, str) and ("AGGREGATE(9,6,B3:" in val or "SUM(B3:" in val.upper()):
            old_sum_row = r
            break
    if old_sum_row is None:
        old_sum_row = 63

    data_proto = _snap_row(ws, 3, 17)
    summary_snaps = [_snap_row(ws, old_sum_row + offset, 13) for offset in range(5)]

    new_sum_row = 3 + len(chi_tiet)
    clear_end = max(old_sum_row + 6, new_sum_row + 6)
    _unmerge_from_row(ws, 3)
    _clear_rows(ws, 3, clear_end, 13)

    ws["K1"].value = datetime(delivery_date.year, delivery_date.month, delivery_date.day)

    no_fill = PatternFill(fill_type=None)
    for idx, line in enumerate(chi_tiet):
        r = 3 + idx
        _apply_row_snap(ws, r, data_proto, copy_values=False)
        ws.cell(r, 1).value = line.part_no
        ws.cell(r, 2).value = line.ctns
        if line.pcs_per_ctn_override is None:
            ws.cell(r, 3).value = f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},\'Tổng hợp\'!$A:$G,6,0),""))'
            for col_i in (1, 2, 3):
                ws.cell(r, col_i).fill = copy(no_fill)
        else:
            ws.cell(r, 3).value = line.pcs_per_ctn_override
            hl_fill = PatternFill(
                fill_type="solid",
                start_color=line.highlight_hex or "FFFF00",
                end_color=line.highlight_hex or "FFFF00",
            )
            for col_i in (1, 2, 3):
                ws.cell(r, col_i).fill = copy(hl_fill)

        ws.cell(r, 4).value = f'=IF(OR(B{r}="",C{r}=""),"",IFERROR(VALUE(C{r})*VALUE(B{r}),""))'
        ws.cell(r, 5).value = f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},\'Tổng hợp\'!$A:$G,4,0),""))'
        ws.cell(r, 6).value = f'=IF(OR(D{r}="",E{r}=""),"",IFERROR(VALUE(D{r})*VALUE(E{r})/1000,""))'
        ws.cell(r, 7).value = line.pallet_no
        ws.cell(r, 8).value = f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},\'Tổng hợp\'!$A:$G,2,0),""))'
        ws.cell(r, 10).value = f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},\'Tổng hợp\'!$A:$F,5,0),""))'
        ws.cell(r, 11).value = f'=IFERROR(ROUND(VALUE(J{r})*VALUE(D{r}),2),"")'
        ws.cell(r, 14).value = f'=IF(A{r}="","",_xlfn.MAXIFS($C$3:$C$1000,$A$3:$A$1000,A{r}))'
        ws.cell(r, 15).value = f'=IF(A{r}="","",IF(AND(C{r}>0,C{r}=N{r}),"N",IF(C{r}>0,"L","")))'
        ws.cell(r, 16).value = f'=IF(O{r}<>"L","",COUNTIFS($A$3:A{r},A{r},$O$3:O{r},"L"))'

    sr = new_sum_row
    for offset, snap in enumerate(summary_snaps):
        _apply_row_snap(ws, sr + offset, snap, copy_values=True)

    last_data = sr - 1
    ws.cell(sr, 2).value = f'=IFERROR(IF(SUM(B3:B{last_data})=0,"",SUM(B3:B{last_data})),"")'
    ws.cell(sr, 4).value = f'=IFERROR(IF(SUM(D3:D{last_data})=0,"",SUM(D3:D{last_data})),"")'
    ws.cell(sr, 6).value = f'=IFERROR(IF(SUM(F3:F{last_data})=0,"",SUM(F3:F{last_data})),"")'
    ws.cell(sr, 11).value = f'=IFERROR(IF(SUM(K3:K{last_data})=0,"",SUM(K3:K{last_data})),"")'
    ws.cell(sr + 1, 4).value = total_pallets
    ws.cell(sr + 3, 4).value = 10.5
    ws.cell(sr + 3, 8).value = 0.5
    ws.cell(sr + 3, 6).value = f'=IFERROR(N(D{sr + 4})+N(H{sr + 4})+N(F{sr}),"")'
    ws.cell(sr + 4, 4).value = (
        f'=IF(OR(D{sr + 1}="",D{sr + 3}=""),"",IFERROR(VALUE(D{sr + 1})*VALUE(D{sr + 3}),""))'
    )
    ws.cell(sr + 4, 8).value = (
        f'=IF(OR(B{sr}="",H{sr + 3}=""),"",IFERROR(VALUE(B{sr})*VALUE(H{sr + 3}),""))'
    )
    ws.print_area = f"$A$1:$K${sr}"

    if "TPV phôi in" in wb.sheetnames:
        ws_phoi = wb["TPV phôi in"]
        ws_phoi["C2"].value = None
        ws_phoi["C3"].value = (
            f"                   PIONEER TPV       Inv# {invoice_base_no}         {delivery_date.year}"
        )
        ws_phoi["E3"].value = f"{delivery_date.month:02d}"
        ws_phoi["F3"].value = f"{delivery_date.day:02d}"
        for r in range(6, 42):
            c_l = ws_phoi.cell(r, 12)
            if isinstance(c_l.value, str) and c_l.value.startswith("="):
                c_l.value = f'=IF(K{r}="","",IFERROR(VLOOKUP(K{r},\'Tổng hợp\'!$A:$G,2,0),""))'
            c_c = ws_phoi.cell(r, 3)
            if isinstance(c_c.value, str) and c_c.value.startswith("="):
                c_c.value = f'=IF(K{r}="","",L{r}&" "&K{r})'
            c_d = ws_phoi.cell(r, 4)
            if isinstance(c_d.value, str) and c_d.value.startswith("="):
                c_d.value = (
                    f'=IF(K{r}="","",M{r}&"PCS/CTN*"&N{r}'
                    f'&IF(AND(O{r}>0,P{r}>0),"+"&O{r}&"PCS/CTN*"&P{r},"")'
                    f'&IF(AND(Q{r}>0,R{r}>0),"+"&Q{r}&"PCS/CTN*"&R{r},""))'
                )

    bbgn_name = next((s for s in wb.sheetnames if s.strip().lower() == "bbgn"), None)
    if bbgn_name:
        ws_bb = wb[bbgn_name]
        ws_bb["E3"].value = None
        ws_bb["D4"].value = datetime(delivery_date.year, delivery_date.month, delivery_date.day)
        ws_bb["E18"].value = (
            f"=IFERROR(IF(OR('Chi tiết hàng XH hàng ngày'!D{sr + 1}=\"\","
            f"'Chi tiết hàng XH hàng ngày'!D{sr + 1}=0),\"\","
            f"TEXT('Chi tiết hàng XH hàng ngày'!D{sr + 1},\"0\")&\" pallet gỗ\"),\"\")"
        )
        ws_bb["H19"].value = f"=IFERROR(VALUE('Chi tiết hàng XH hàng ngày'!B{sr})-VALUE(K17),\"\")"
        ws_bb["D23"].value = (
            f"                   Ngày      {delivery_date.day:02d}      "
            f"Tháng    {delivery_date.month:02d}     Năm   {delivery_date.year}"
        )


def _convert_invoice_sheet_to_customer_9col(ws) -> None:
    """Collapse blank columns I:L (9..12) by shifting M,N (13,14) -> I,J (9,10)."""
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))

    ws.column_dimensions["I"].width = ws.column_dimensions["M"].width or 24.71
    ws.column_dimensions["J"].width = ws.column_dimensions["N"].width or 11.43
    for col_let in ("K", "L", "M", "N"):
        if col_let in ws.column_dimensions:
            ws.column_dimensions[col_let].width = 9.14

    empty_fill = PatternFill(fill_type=None)
    empty_border = openpyxl.styles.Border()
    for r in range(1, ws.max_row + 1):
        for src_c, dst_c in ((13, 9), (14, 10)):
            sc = ws.cell(r, src_c)
            dc = ws.cell(r, dst_c)
            dc.value = sc.value
            if sc.has_style:
                dc.font = copy(sc.font)
                dc.fill = copy(sc.fill)
                dc.border = copy(sc.border)
                dc.alignment = copy(sc.alignment)
                dc.number_format = sc.number_format
        for clear_c in range(11, 15):
            cc = ws.cell(r, clear_c)
            cc.value = None
            cc.fill = copy(empty_fill)
            cc.border = copy(empty_border)

    # Restore fixed top merges for 9-column customer Invoice
    for m in ("A1:I4", "A17:B17", "A18:B18", "A19:B19", "A20:B20", "C21:D21"):
        ws.merge_cells(m)


def _populate_invoice_sheet(
    ws,
    invoice_no: str,
    doc_date: date,
    allocations: list[PoLineAllocation],
    catalog: dict[str, MasterItem],
    is_customer: bool,
) -> int:
    """Populate an Invoice sheet and return the 1-indexed row number of 'SAY TOTAL'."""
    old_tot_r = next(
        (r for r in range(22, ws.max_row + 1) if str(ws.cell(r, 2).value or "").strip() == "TOTAL"),
        77,
    )

    if is_customer:
        _convert_invoice_sheet_to_customer_9col(ws)
        amt_col = 9   # I
        tld_col = 10  # J
        max_col = 10
        ws["A5"].value = "SELLER"
        ws["A6"].value = "YOKEWIN CORPORATION LIMITED"
        ws["A7"].value = "VISTRA CORPORATE SERVICES CENTRE,"
        ws["A8"].value = "GROUND FLOOR NPF BUILDING, BEACH ROAD, APIA, SAMOA"
        ws["A9"].value = "BUYER"
        ws["A10"].value = "TOHOKU PIONEER VIET NAM CO.,LTD"
        ws["A11"].value = "LAND PLOT G, JAPAN - HAI PHONG INDUSTRIAL ZONE"
        ws["A12"].value = "HONG AN WARD, HAI PHONG CITY, VIET NAM"
        ws["A13"].value = "DELIVERER"
        ws["A14"].value = "VIET NAM VONMAX INDUSTRIAL CO.,LIMITED"
        ws["A15"].value = "LOT E6, QUE VO INDUSTRIAL PARK, NAM SON WARD"
        ws["A16"].value = "BAC NINH CITY, VIET NAM"
    else:
        _unmerge_from_row(ws, 22)
        amt_col = 13  # M
        tld_col = 14  # N
        max_col = 14
        ws["A5"].value = "SELLER"
        ws["A6"].value = "VIET NAM VONMAX INDUSTRIAL CO.,LIMITED"
        ws["A7"].value = "LOT E6, QUE VO INDUSTRIAL PARK, NAM SON WARD"
        ws["A8"].value = "BAC NINH CITY, VIET NAM"
        ws["A9"].value = "BUYER"
        ws["A10"].value = "YOKEWIN CORPORATION LIMITED"
        ws["A11"].value = "VISTRA CORPORATE SERVICES CENTRE,"
        ws["A12"].value = "GROUND FLOOR NPF BUILDING, BEACH ROAD, APIA, SAMOA"
        ws["A13"].value = "SHIP TO"
        ws["A14"].value = "TOHOKU PIONEER VIET NAM CO.,LTD"
        ws["A15"].value = "LAND PLOT G, JAPAN - HAI PHONG INDUSTRIAL ZONE"
        ws["A16"].value = "HONG AN WARD, HAI PHONG CITY, VIET NAM"

    ws["F5"].value = invoice_no
    ws["F7"].value = datetime(doc_date.year, doc_date.month, doc_date.day)

    data_proto = _snap_row(ws, 22, max_col)
    footer_snaps = [_snap_row(ws, old_tot_r + offset, max_col) for offset in range(15)]

    n_rows = len(allocations)
    tot_r = 22 + n_rows
    clear_end = max(ws.max_row, tot_r + 20)
    _clear_rows(ws, 22, clear_end, 14)

    amt_let = get_column_letter(amt_col)
    for i, alloc in enumerate(allocations):
        r = 22 + i
        master = catalog[alloc.part_no]
        _apply_row_snap(ws, r, data_proto, copy_values=False)

        ws.cell(r, 1).value = i + 1
        ws.cell(r, 2).value = int(alloc.po_num) if alloc.po_num.isdigit() else alloc.po_num
        ws.cell(r, 3).value = alloc.part_no
        ws.cell(r, 4).value = master.part_name
        kg = (Decimal(alloc.qty_pcs) * master.unit_weight_g) / Decimal(1000)
        ws.cell(r, 5).value = _num_or_int(kg)
        ws.cell(r, 6).value = f'=IFERROR(IF({amt_let}{r}/E{r}=0,"",{amt_let}{r}/E{r}),"")'
        ws.cell(r, 7).value = alloc.qty_pcs
        ws.cell(r, 8).value = float(master.unit_price_usd)
        ws.cell(r, amt_col).value = (
            f'=IFERROR(IF(VALUE(H{r})*VALUE(G{r})=0,"",ROUND(VALUE(H{r})*VALUE(G{r}),2)),"")'
        )
        ws.cell(r, tld_col).value = _num_or_int(master.unit_weight_g)

    for offset, snap in enumerate(footer_snaps):
        _apply_row_snap(ws, tot_r + offset, snap, copy_values=True)

    last_data = tot_r - 1
    ws.cell(tot_r, 2).value = "TOTAL"
    ws.cell(tot_r, 5).value = f"=SUM(E22:E{last_data})"
    ws.cell(tot_r, 7).value = f"=SUM(G22:G{last_data})"
    ws.cell(tot_r, amt_col).value = f"=SUM({amt_let}22:{amt_let}{last_data})"

    say_r = tot_r + 2
    total_usd = _compute_invoice_total_usd(allocations, catalog)
    ws.cell(say_r, 1).value = usd_to_say_total(total_usd)

    sig1 = tot_r + 12
    sig2 = tot_r + 13
    ws.cell(sig1, 4).value = (
        "YOKEWIN CORPORATION LIMITED" if is_customer else "VIET NAM VONMAX INDUSTRIAL CO.,LIMITED"
    )
    ws.cell(sig2, 4).value = "(Signature and Stamp)"

    ws.merge_cells(f"F{tot_r + 8}:H{tot_r + 8}")
    ws.merge_cells(f"D{sig1}:H{sig1}")
    ws.merge_cells(f"D{sig2}:H{sig2}")

    for r in range(sig2 + 1, sig2 + 13):
        ws.row_dimensions[r].height = 25.0
    ws.row_breaks.brk.clear()

    print_end_col = "I" if is_customer else "M"
    ws.print_area = f"$A$1:${print_end_col}${sig2 + 12}"
    ws.page_setup.scale = 45
    ws.page_setup.paperSize = 9
    return say_r


def _populate_packing_list_sheet(
    ws,
    inv_sheet_name: str,
    pl_lines: list[PackingListLine],
    is_customer: bool,
    keep_tare_formulas: bool = False,
) -> None:
    old_tot_r = next(
        (
            r
            for r in range(22, ws.max_row + 1)
            if isinstance(ws.cell(r, 6).value, str) and "SUM(F22:" in ws.cell(r, 6).value.upper()
        ),
        81,
    )

    _unmerge_from_row(ws, 22)

    ws["H5"].value = f"='{inv_sheet_name}'!F5"
    ws["H7"].value = f"='{inv_sheet_name}'!F7"
    if is_customer:
        ws["A5"].value = "SELLER"
        ws["A6"].value = "YOKEWIN CORPORATION LIMITED"
        ws["A7"].value = "VISTRA CORPORATE SERVICES CENTRE,"
        ws["A8"].value = "GROUND FLOOR NPF BUILDING, BEACH ROAD, APIA, SAMOA"
        ws["A9"].value = "BUYER"
        ws["A10"].value = "TOHOKU PIONEER VIET NAM CO.,LTD"
        ws["A11"].value = "LAND PLOT G, JAPAN - HAI PHONG INDUSTRIAL ZONE"
        ws["A12"].value = "HONG AN WARD, HAI PHONG CITY, VIET NAM"
        ws["A13"].value = "DELIVERER"
        ws["A14"].value = "VIET NAM VONMAX INDUSTRIAL CO.,LIMITED"
        ws["A15"].value = "LOT E6, QUE VO INDUSTRIAL PARK, NAM SON WARD"
        ws["A16"].value = "BAC NINH CITY, VIET NAM"
    else:
        ws["A5"].value = "SELLER"
        ws["A6"].value = "VIET NAM VONMAX INDUSTRIAL CO.,LIMITED"
        ws["A7"].value = "LOT E6, QUE VO INDUSTRIAL PARK, NAM SON WARD"
        ws["A8"].value = "BAC NINH CITY, VIET NAM"
        ws["A9"].value = "BUYER"
        ws["A10"].value = "YOKEWIN CORPORATION LIMITED"
        ws["A11"].value = "VISTRA CORPORATE SERVICES CENTRE,"
        ws["A12"].value = "GROUND FLOOR NPF BUILDING, BEACH ROAD, APIA, SAMOA"
        ws["A13"].value = "SHIP TO"
        ws["A14"].value = "TOHOKU PIONEER VIET NAM CO.,LTD"
        ws["A15"].value = "LAND PLOT G, JAPAN - HAI PHONG INDUSTRIAL ZONE"
        ws["A16"].value = "HONG AN WARD, HAI PHONG CITY, VIET NAM"

    data_proto = _snap_row(ws, 22, 14)
    footer_snaps = [_snap_row(ws, old_tot_r + offset, 11) for offset in range(4)]

    m_rows = len(pl_lines)
    tot_r = 22 + m_rows
    clear_end = max(ws.max_row, tot_r + 20)
    _clear_rows(ws, 22, clear_end, max(ws.max_column, 20))
    if not keep_tare_formulas:
        for c in range(15, max(ws.max_column, 21) + 1):
            ws.cell(21, c).value = None

    block_start: int | None = None
    block_pallet: int | None = None

    for i, line in enumerate(pl_lines):
        r = 22 + i
        _apply_row_snap(ws, r, data_proto, copy_values=False)

        if line.pallet_no != block_pallet:
            if block_start is not None and (r - 1) > block_start:
                ws.merge_cells(start_row=block_start, start_column=1, end_row=r - 1, end_column=1)
            block_start = r
            block_pallet = line.pallet_no
            ws.cell(r, 1).value = f"Pallet No {line.pallet_no}"
            ws.cell(r, 1).alignment = Alignment(horizontal="center", vertical="center")
        else:
            ws.cell(r, 1).value = None

        ws.cell(r, 2).value = line.part_no
        ws.cell(r, 3).value = line.part_name
        ws.cell(r, 4).value = line.lot_no
        ws.cell(r, 5).value = line.spec
        ws.cell(r, 6).value = line.ctns
        ws.cell(r, 7).value = line.total_pcs
        ws.cell(r, 10).value = line.remark
        ws.cell(r, 11).value = _num_or_int(line.unit_weight_g)
        if keep_tare_formulas:
            ws.cell(r, 8).value = f'=IFERROR(G{r}*K{r}/1000,"")'
            ws.cell(r, 12).value = 0.5
            ws.cell(r, 13).value = f'=IFERROR(F{r}*L{r},"")'
            ws.cell(r, 14).value = 10.5
            ws.cell(r, 9).value = (
                f'=IFERROR(H{r}+M{r}+N{r},"")' if line.is_first_in_pallet else f'=IFERROR(H{r}+M{r},"")'
            )
        else:
            ws.cell(r, 8).value = _num_or_int(line.nw_kg)
            ws.cell(r, 9).value = _num_or_int(line.gw_kg)
            for clear_c in (12, 13, 14):
                ws.cell(r, clear_c).value = None

    if block_start is not None and (tot_r - 1) > block_start:
        ws.merge_cells(start_row=block_start, start_column=1, end_row=tot_r - 1, end_column=1)

    for offset, snap in enumerate(footer_snaps):
        _apply_row_snap(ws, tot_r + offset, snap, copy_values=True)

    distinct_pallets = len({l.pallet_no for l in pl_lines})
    last_data = tot_r - 1
    ws.cell(tot_r, 1).value = f"{distinct_pallets} PALLET"
    ws.cell(tot_r, 6).value = f"=SUM(F22:F{last_data})"
    ws.cell(tot_r, 7).value = f"=SUM(G22:G{last_data})"
    ws.cell(tot_r, 8).value = f"=SUM(H22:H{last_data})"
    ws.cell(tot_r, 9).value = f"=SUM(I22:I{last_data})"

    sig1 = tot_r + 2
    sig2 = tot_r + 3
    ws.cell(sig1, 7).value = (
        "YOKEWIN CORPORATION LIMITED" if is_customer else "VIET NAM VONMAX INDUSTRIAL CO.,LIMITED"
    )
    ws.cell(sig2, 7).value = "(Signature and Stamp)"
    ws.merge_cells(f"G{sig1}:J{sig1}")
    ws.merge_cells(f"G{sig2}:J{sig2}")

    for r in range(sig2 + 1, sig2 + 17):
        ws.row_dimensions[r].height = 25.0
    ws.row_breaks.brk.clear()

    ws.print_area = f"$A$1:$J${sig2 + 16}"
    ws.page_setup.scale = 31
    ws.page_setup.paperSize = 9


def _populate_sales_contract_sheet(
    ws,
    inv_sheet_name: str,
    inv_say_row: int,
    allocations: list[PoLineAllocation],
    catalog: dict[str, MasterItem],
    is_customer: bool,
) -> None:
    old_tot_r = next(
        (r for r in range(14, ws.max_row + 1) if str(ws.cell(r, 2).value or "").strip() == "TOTAL"),
        69,
    )

    _unmerge_from_row(ws, 14)

    ws["F2"].value = f"='{inv_sheet_name}'!F5"
    ws["F3"].value = f"='{inv_sheet_name}'!F7"
    if is_customer:
        ws["A4"].value = "THE SELLER: YOKEWIN CORPORATION LIMITED"
        ws["A5"].value = (
            "Address: Vistra Corporate Services Centre,Ground Floor NPF Building, Beach Road, Apia, Samoa"
        )
        ws["A6"].value = "THE BUYER: TOHOKU PIONEER VIET NAM CO.,LTD"
        ws["A7"].value = (
            "Address:  Land Plot G, Japan - Hai Phong Industrial Zone, Hong An Ward, Hai Phong City, Viet Nam"
        )
        ws["A8"].value = "THE DELIVER: VIET NAM VONMAX INDUSTRIAL CO.,LTD"
        ws["A9"].value = "Address: Lot E6, Que Vo Industrial Park, Nam Son Ward, Bac Ninh City, Viet Nam"
    else:
        ws["A4"].value = "THE SELLER: VIET NAM VONMAX INDUSTRIAL CO.,LIMITED"
        ws["A5"].value = "Address: Lot E6, Que Vo Industrial Park, Nam Son Ward,  Bac Ninh City, Viet Nam"
        ws["A6"].value = "THE BUYER: YOKEWIN CORPORATION LIMITED"
        ws["A7"].value = (
            "Address: Vistra Corporate Services Centre,Ground Floor NPF Building, Beach Road, Apia, Samoa"
        )
        ws["A8"].value = "SHIP TO: TOHOKU PIONEER VIET NAM CO.,LTD"
        ws["A9"].value = (
            "Address:  Land Plot G, Japan - Hai Phong Industrial Zone, Hong An Ward, Hai Phong City, Viet Nam"
        )

    data_proto = _snap_row(ws, 14, 10)
    # Snapshot from old_tot_r through signature row (old_tot_r + 23) + 15
    footer_len = 39
    footer_snaps = [_snap_row(ws, old_tot_r + offset, 10) for offset in range(footer_len)]

    n_rows = len(allocations)
    tot_r = 14 + n_rows
    clear_end = max(ws.max_row, tot_r + footer_len + 5)
    _clear_rows(ws, 14, clear_end, 11)

    for i, alloc in enumerate(allocations):
        r = 14 + i
        master = catalog[alloc.part_no]
        _apply_row_snap(ws, r, data_proto, copy_values=False)

        ws.cell(r, 1).value = i + 1
        ws.cell(r, 2).value = int(alloc.po_num) if alloc.po_num.isdigit() else alloc.po_num
        ws.cell(r, 3).value = alloc.part_no
        ws.cell(r, 4).value = master.part_name
        kg = (Decimal(alloc.qty_pcs) * master.unit_weight_g) / Decimal(1000)
        ws.cell(r, 5).value = _num_or_int(kg)
        ws.cell(r, 6).value = f'=IFERROR(IF(OR(I{r}="",E{r}=""),"",VALUE(I{r})/VALUE(E{r})),"")'
        ws.cell(r, 7).value = alloc.qty_pcs
        ws.cell(r, 8).value = float(master.unit_price_usd)
        ws.cell(r, 9).value = (
            f'=IF(OR(H{r}="",G{r}=""),"",IFERROR(ROUND(VALUE(H{r})*VALUE(G{r}),2),""))'
        )

    for offset, snap in enumerate(footer_snaps):
        _apply_row_snap(ws, tot_r + offset, snap, copy_values=True)

    last_data = tot_r - 1
    ws.cell(tot_r, 2).value = "TOTAL"
    ws.cell(tot_r, 5).value = f"=SUM(E14:E{last_data})"
    ws.cell(tot_r, 7).value = f"=SUM(G14:G{last_data})"
    ws.cell(tot_r, 9).value = f"=SUM(I14:I{last_data})"
    ws.cell(tot_r + 2, 1).value = f"='{inv_sheet_name}'!A{inv_say_row}"

    sig_r = tot_r + 23
    ws.merge_cells(f"A{sig_r}:C{sig_r}")

    base_color = copy(ws.cell(sig_r, 1).font.color) if (ws.cell(sig_r, 1).has_style and ws.cell(sig_r, 1).font) else None
    gm_font = Font(name="Times New Roman", size=16, bold=True, italic=False, color=copy(base_color) if base_color else None)
    vinh_font = Font(name="Times New Roman", size=30, bold=True, italic=False, color=copy(base_color) if base_color else None)
    if is_customer:
        ws.cell(sig_r, 1).value = "SELLER (YOKEWIN)"
        ws.cell(sig_r, 5).value = "DELIVERY (VONMAX)"
        ws.cell(sig_r, 8).value = "BUYER ( PIONEER )"
        vinh_r1 = sig_r + 13
        vinh_r2 = sig_r + 14
        ws.row_dimensions[vinh_r1].height = 30.0
        ws.row_dimensions[vinh_r2].height = 50.0
        ws.cell(vinh_r1, 8).value = "GENERAL MANAGER"
        ws.cell(vinh_r1, 8).font = gm_font
        ws.cell(vinh_r1, 8).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(vinh_r2, 8).value = "LUONG XUAN VINH"
        ws.cell(vinh_r2, 8).font = vinh_font
        ws.cell(vinh_r2, 8).alignment = Alignment(horizontal="center")
        ws.row_breaks.brk.clear()
        ws.print_area = f"$A$1:$I${vinh_r2 + 1}"
    else:
        ws.cell(sig_r, 1).value = "SELLER (VONMAX)"
        ws.cell(sig_r, 5).value = "BUYER (YOKEWIN)"
        ws.cell(sig_r, 8).value = "CONSIGNEE"
        ws.cell(sig_r + 13, 8).value = None
        ws.cell(sig_r + 14, 8).value = None
        ws.print_area = f"$A$1:$I${sig_r + 16}"

    ws.page_setup.scale = 35
    ws.page_setup.paperSize = 9


def _build_standalone_declaration_workbook(
    template_tong_hop_path: Path,
    out_path: Path,
    invoice_base_no: str,
    doc_date: date,
    all_allocs: list[PoLineAllocation],
    pl_lines: list[PackingListLine],
    decl_sets: list[DeclarationSet],
    catalog: dict[str, MasterItem],
    is_customer: bool,
) -> Path:
    wb = load_workbook_preserving_row_heights(template_tong_hop_path)
    try:
        # Keep only the 3 base template sheets ('Invoice', 'Packing list', 'SALES CONTRACT')
        for sname in list(wb.sheetnames):
            if sname not in {"Invoice", "Packing list", "SALES CONTRACT"}:
                del wb[sname]

        split_mode = len(decl_sets) > 1
        if not split_mode:
            # Single-lot-type delivery day: 3 sheets only, unsuffixed invoice number
            dset = decl_sets[0]
            say_r = _populate_invoice_sheet(
                wb["Invoice"], dset.invoice_no, doc_date, dset.po_allocations, catalog, is_customer
            )
            _populate_packing_list_sheet(wb["Packing list"], "Invoice", dset.packing_lines, is_customer)
            _populate_sales_contract_sheet(
                wb["SALES CONTRACT"], "Invoice", say_r, dset.po_allocations, catalog, is_customer
            )
            wb._sheets = [wb["Invoice"], wb["Packing list"], wb["SALES CONTRACT"]]
        else:
            # Dual-lot delivery day (-1 & -2): 9 sheets ordered [Invoice, -1, -2, PL, PL-1, PL-2, SC, SC-1, SC-2]
            inv_clones = []
            pl_clones = []
            sc_clones = []
            for dset in decl_sets:
                ws_i = wb.copy_worksheet(wb["Invoice"])
                ws_i.title = dset.invoice_no
                inv_clones.append((ws_i, dset))

                ws_p = wb.copy_worksheet(wb["Packing list"])
                ws_p.title = f"Packing list{dset.suffix}"
                pl_clones.append((ws_p, dset))

                ws_s = wb.copy_worksheet(wb["SALES CONTRACT"])
                ws_s.title = f"SALES CONTRACT{dset.suffix}"
                sc_clones.append((ws_s, dset))

            # Populate summary sheets
            say_main = _populate_invoice_sheet(
                wb["Invoice"], invoice_base_no, doc_date, all_allocs, catalog, is_customer
            )
            _populate_packing_list_sheet(wb["Packing list"], "Invoice", pl_lines, is_customer)
            _populate_sales_contract_sheet(
                wb["SALES CONTRACT"], "Invoice", say_main, all_allocs, catalog, is_customer
            )

            # Populate split sets (-1, -2)
            say_by_suffix: dict[str, int] = {}
            for ws_i, dset in inv_clones:
                say_by_suffix[dset.suffix] = _populate_invoice_sheet(
                    ws_i, dset.invoice_no, doc_date, dset.po_allocations, catalog, is_customer
                )
            for ws_p, dset in pl_clones:
                _populate_packing_list_sheet(ws_p, dset.invoice_no, dset.packing_lines, is_customer)
            for ws_s, dset in sc_clones:
                _populate_sales_contract_sheet(
                    ws_s,
                    dset.invoice_no,
                    say_by_suffix[dset.suffix],
                    dset.po_allocations,
                    catalog,
                    is_customer,
                )

            wb._sheets = [
                wb["Invoice"],
                *[ws_i for ws_i, _ in inv_clones],
                wb["Packing list"],
                *[ws_p for ws_p, _ in pl_clones],
                wb["SALES CONTRACT"],
                *[ws_s for ws_s, _ in sc_clones],
            ]

        for ws in wb._sheets:
            ws.sheet_view.view = "pageBreakPreview"
            ws.sheet_view.zoomScale = 55
            ws.sheet_view.zoomScaleNormal = 55
            ws.sheet_view.zoomScaleSheetLayoutView = 55
            ws.sheet_view.zoomScalePageLayoutView = 55

        wb.save(out_path)
        return out_path
    finally:
        wb.close()


def build_all_workbooks(
    day_dir: Path,
    tong_hop_path: Path,
    delivery_date: date,
    doc_date: date,
    invoice_base_no: str,
    chi_tiet: list[ChiTietLine],
    pl_lines: list[PackingListLine],
    all_allocs: list[PoLineAllocation],
    decl_sets: list[DeclarationSet],
    catalog: dict[str, MasterItem],
) -> dict[str, Path]:
    day_mon = format_day_mon(delivery_date)
    bbgn_out = day_dir / f"{day_mon} List chứng từ & BBGN PIONEER TPV.xlsx"
    xnk_out = day_dir / f"{invoice_base_no} XNK.xlsx"
    kh_out = day_dir / f"{invoice_base_no} KHÁCH HÀNG.xlsx"

    # Build XNK and KHÁCH HÀNG from unmodified template styles first
    _build_standalone_declaration_workbook(
        template_tong_hop_path=tong_hop_path,
        out_path=xnk_out,
        invoice_base_no=invoice_base_no,
        doc_date=doc_date,
        all_allocs=all_allocs,
        pl_lines=pl_lines,
        decl_sets=decl_sets,
        catalog=catalog,
        is_customer=False,
    )
    _build_standalone_declaration_workbook(
        template_tong_hop_path=tong_hop_path,
        out_path=kh_out,
        invoice_base_no=invoice_base_no,
        doc_date=doc_date,
        all_allocs=all_allocs,
        pl_lines=pl_lines,
        decl_sets=decl_sets,
        catalog=catalog,
        is_customer=True,
    )

    # Update daily master workbook (<D>.<Mon> Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx)
    wb_th = load_workbook_preserving_row_heights(tong_hop_path)
    try:
        total_pallets = len({l.pallet_no for l in pl_lines})
        _update_chi_tiet_and_bbgn(wb_th, delivery_date, invoice_base_no, chi_tiet, total_pallets)
        say_r = _populate_invoice_sheet(
            wb_th["Invoice"], invoice_base_no, doc_date, all_allocs, catalog, is_customer=False
        )
        _populate_packing_list_sheet(
            wb_th["Packing list"], "Invoice", pl_lines, is_customer=False, keep_tare_formulas=True
        )
        _populate_sales_contract_sheet(
            wb_th["SALES CONTRACT"], "Invoice", say_r, all_allocs, catalog, is_customer=False
        )
        wb_th.save(tong_hop_path)
    finally:
        wb_th.close()

    build_list_chung_tu_workbook(tong_hop_path, bbgn_out, truck_info="")
    return {
        "tong_hop": tong_hop_path,
        "bbgn": bbgn_out,
        "xnk": xnk_out,
        "khach_hang": kh_out,
    }
