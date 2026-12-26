from __future__ import annotations

from copy import copy
from datetime import date, datetime
from pathlib import Path
import re
import openpyxl
from openpyxl.styles import Border, Side
from openpyxl.worksheet.formula import ArrayFormula

from tpv_auto.readers import format_day_mon

_REMOVED_SHEET_KEYS = {"invoice", "packing list", "sales contract"}
_FILENAME_DATE_RE = re.compile(
    r"(?<!\d)(\d{1,2})\.(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)(?![A-Za-z])",
    flags=re.IGNORECASE,
)


def _rewrite_relative_row_refs(expr: str, old_r: int, new_r: int) -> str:
    if old_r == new_r:
        return expr
    return re.sub(rf"(?<![!$])\b([A-R]){old_r}\b", rf"\g<1>{new_r}", expr)


def _find_summary_row(ws) -> int:
    for r in range(3, ws.max_row + 1):
        val = ws.cell(r, 2).value
        if isinstance(val, str):
            up = val.upper()
            if "SUM(B3:" in up or "AGGREGATE(9,6,B3:" in up:
                return r
    for r in range(3, ws.max_row + 1):
        a_val = ws.cell(r, 1).value
        b_val = ws.cell(r, 2).value
        if (a_val is None or str(a_val).strip() == "") and b_val is not None:
            return r
    return max(3, ws.max_row + 1)


def _snapshot_ct_row(ws, row_idx: int, max_col: int) -> dict:
    cells: dict[int, tuple] = {}
    for c in range(1, max_col + 1):
        cell = ws.cell(row_idx, c)
        val = cell.value
        if isinstance(val, ArrayFormula):
            val = ArrayFormula(ref=val.ref, text=val.text)
        cells[c] = (
            val,
            cell.has_style,
            copy(cell.font) if cell.has_style else None,
            copy(cell.fill) if cell.has_style else None,
            copy(cell.border) if cell.has_style else None,
            copy(cell.alignment) if cell.has_style else None,
            cell.number_format,
        )
    return {
        "old_r": row_idx,
        "height": ws.row_dimensions[row_idx].height,
        "cells": cells,
    }


def _apply_ct_row(ws, new_r: int, snap: dict) -> None:
    old_r = snap["old_r"]
    ws.row_dimensions[new_r].height = snap["height"]
    for c, (val, has_style, font, fill, border, alignment, num_fmt) in snap["cells"].items():
        dst = ws.cell(new_r, c)
        if isinstance(val, ArrayFormula):
            dst.value = ArrayFormula(
                ref=_rewrite_relative_row_refs(val.ref, old_r, new_r),
                text=_rewrite_relative_row_refs(val.text, old_r, new_r),
            )
        elif isinstance(val, str) and val.startswith("="):
            dst.value = _rewrite_relative_row_refs(val, old_r, new_r)
        else:
            dst.value = val
        if has_style:
            dst.font = copy(font)
            dst.fill = copy(fill)
            dst.border = copy(border)
            dst.alignment = copy(alignment)
            dst.number_format = num_fmt


def _apply_part_group_borders(ws, start_row: int, end_row: int) -> None:
    thin = Side(style="thin")
    none = Side(style=None)
    r = start_row
    while r <= end_row:
        part = str(ws.cell(r, 1).value or "").strip()
        if not part:
            r += 1
            continue
        g_start = r
        g_end = r
        while g_end + 1 <= end_row and str(ws.cell(g_end + 1, 1).value or "").strip() == part:
            g_end += 1
        for gr in range(g_start, g_end + 1):
            for c in range(1, 12):
                ws.cell(gr, c).border = Border(
                    top=thin if gr == g_start else none,
                    bottom=thin if gr == g_end else none,
                    left=thin if c == 1 else none,
                    right=thin if c == 11 else none,
                )
        r = g_end + 1


def _strip_diagonal_border(border: Border | None) -> Border:
    if border is None:
        return Border()
    return Border(
        left=copy(border.left),
        right=copy(border.right),
        top=copy(border.top),
        bottom=copy(border.bottom),
        diagonal=Side(style=None),
        diagonalUp=False,
        diagonalDown=False,
        outline=border.outline,
        vertical=copy(border.vertical) if border.vertical else None,
        horizontal=copy(border.horizontal) if border.horizontal else None,
    )


def build_list_chung_tu_workbook(
    source_xlsx: Path,
    out_xlsx: Path,
    truck_info: str = "",
) -> Path:
    truck_val = truck_info.strip() or None
    wb = openpyxl.load_workbook(source_xlsx)
    try:
        for sname in list(wb.sheetnames):
            if sname.strip().lower() in _REMOVED_SHEET_KEYS:
                del wb[sname]

        # 1. Sort 'Chi tiết hàng XH hàng ngày' A->Z, rewrite formulas/ArrayFormulas, stamp truck, group borders
        ws_ct = wb["Chi tiết hàng XH hàng ngày"]
        sr = _find_summary_row(ws_ct)
        last_data = sr - 1
        num_unique = 0

        if last_data >= 3:
            max_col = max(17, ws_ct.max_column)
            snaps = [_snapshot_ct_row(ws_ct, r, max_col) for r in range(3, last_data + 1)]

            def _sort_key(snap: dict) -> tuple[int, str]:
                raw = snap["cells"][1][0]
                part = "" if raw is None else str(raw).strip()
                return (0, part) if part else (1, "")

            sorted_snaps = sorted(snaps, key=_sort_key)

            data_end = 2
            for idx, snap in enumerate(sorted_snaps):
                new_r = 3 + idx
                _apply_ct_row(ws_ct, new_r, snap)
                raw_part = ws_ct.cell(new_r, 1).value
                if raw_part is not None and str(raw_part).strip():
                    data_end = new_r
                    ws_ct.cell(new_r, 9).value = truck_val
                else:
                    ws_ct.cell(new_r, 9).value = None

            if data_end >= 3:
                _apply_part_group_borders(ws_ct, 3, data_end)
                num_unique = len(
                    {
                        str(ws_ct.cell(r, 1).value).strip()
                        for r in range(3, data_end + 1)
                        if ws_ct.cell(r, 1).value is not None and str(ws_ct.cell(r, 1).value).strip()
                    }
                )

        # 2. Update 'TPV phôi in'
        if "TPV phôi in" in wb.sheetnames:
            ws_phoi = wb["TPV phôi in"]
            ws_phoi["C2"].value = truck_val

            for coord in ("E3", "F3"):
                cell = ws_phoi[coord]
                val = cell.value
                if isinstance(val, bool):
                    continue
                if isinstance(val, (int, float)):
                    cell.value = f"{int(val):02d}"
                    cell.number_format = "@"
                elif isinstance(val, str) and val.strip().isdigit():
                    cell.value = f"{int(val.strip()):02d}"
                    cell.number_format = "@"

            for rng in list(ws_phoi.merged_cells.ranges):
                if rng.min_row >= 6 and rng.max_row <= 41:
                    ws_phoi.unmerge_cells(str(rng))

            row6_height = ws_phoi.row_dimensions[6].height
            row6_styles = {}
            for c in range(1, 9):
                sc = ws_phoi.cell(6, c)
                row6_styles[c] = (
                    sc.has_style,
                    copy(sc.font) if sc.has_style else None,
                    copy(sc.alignment) if sc.has_style else None,
                    copy(sc.fill) if sc.has_style else None,
                    sc.number_format,
                )

            active_end = min(41, 5 + num_unique)
            for r in range(6, active_end + 1):
                if row6_height is not None:
                    ws_phoi.row_dimensions[r].height = row6_height
                for c in range(1, 9):
                    dst = ws_phoi.cell(r, c)
                    has_style, font, alignment, fill, num_fmt = row6_styles[c]
                    if has_style:
                        dst.font = copy(font)
                        dst.alignment = copy(alignment)
                        dst.fill = copy(fill)
                        dst.number_format = num_fmt
                    dst.border = _strip_diagonal_border(dst.border)

                ws_phoi.cell(r, 3).value = f'=IF(K{r}="","",L{r}&" "&K{r})'
                ws_phoi.cell(r, 4).value = (
                    f'=IF(K{r}="","",M{r}&"PCS/CTN*"&N{r}'
                    f'&IF(AND(O{r}>0,P{r}>0),"+"&O{r}&"PCS/CTN*"&P{r},"")'
                    f'&IF(AND(Q{r}>0,R{r}>0),"+"&Q{r}&"PCS/CTN*"&R{r},""))'
                )
                ws_phoi.cell(r, 5).value = f'=IF(K{r}="","",(M{r}*N{r}+(O{r}*P{r}))+(Q{r}*R{r}))'
                ws_phoi.cell(r, 6).value = f'=IF(K{r}="","",N{r}+P{r}+R{r})'

            for r in range(6, 42):
                ws_phoi.cell(r, 12).value = (
                    f'=IF(K{r}="","",IFERROR(VLOOKUP(K{r},\'Tổng hợp\'!$A:$G,2,0),""))'
                )

            if num_unique < 36:
                first_blank = 6 + num_unique
                diag_border = Border(diagonal=Side(style="thin"), diagonalUp=True)
                for r in range(first_blank, 42):
                    for c in range(1, 9):
                        cell = ws_phoi.cell(r, c)
                        cell.value = None
                        cell.border = copy(diag_border)
                ws_phoi.merge_cells(f"A{first_blank}:H41")

        # 3. Update 'bbgn '
        bbgn_name = next((s for s in wb.sheetnames if s.strip().lower() == "bbgn"), None)
        if bbgn_name is not None:
            ws_bb = wb[bbgn_name]
            ws_bb["E3"].value = truck_val
            ws_bb["E40"].value = "=E3"

        out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        wb.save(out_xlsx)
        return out_xlsx
    finally:
        wb.close()


def infer_list_chung_tu_filename(xlsx_path: Path) -> str:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    try:
        candidates: list[object] = []
        if "Chi tiết hàng XH hàng ngày" in wb.sheetnames:
            candidates.append(wb["Chi tiết hàng XH hàng ngày"].cell(1, 11).value)
        bbgn_name = next((s for s in wb.sheetnames if s.strip().lower() == "bbgn"), None)
        if bbgn_name is not None:
            candidates.append(wb[bbgn_name].cell(4, 4).value)

        for val in candidates:
            if isinstance(val, datetime):
                return f"{format_day_mon(val.date())} List chứng từ & BBGN PIONEER TPV.xlsx"
            if isinstance(val, date):
                return f"{format_day_mon(val)} List chứng từ & BBGN PIONEER TPV.xlsx"
    finally:
        wb.close()

    m = _FILENAME_DATE_RE.search(xlsx_path.name)
    if m:
        day_num = int(m.group(1))
        if 1 <= day_num <= 31:
            day_mon = f"{day_num:02d}.{m.group(2).capitalize()}"
            return f"{day_mon} List chứng từ & BBGN PIONEER TPV.xlsx"

    raise ValueError(f"Could not infer dd.mmm delivery date from workbook: {xlsx_path.name}")
