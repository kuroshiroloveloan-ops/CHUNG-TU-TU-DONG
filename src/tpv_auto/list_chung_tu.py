from __future__ import annotations

from collections.abc import Sequence
from copy import copy, deepcopy
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
import re
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.formula import ArrayFormula

from tpv_auto.readers import format_day_mon
from tpv_auto.xlsx_preserve import load_workbook_preserving_row_heights

_REMOVED_SHEET_KEYS = {"invoice", "packing list", "sales contract"}
_FILENAME_DATE_RE = re.compile(
    r"(?<!\d)(\d{1,2})\.(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)(?![A-Za-z])",
    flags=re.IGNORECASE,
)
_INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]']+")
_HONORIFIC_RE = re.compile(
    r"\b(?:Mr|Mrs|Ms|Miss|Anh|Chị|Chi|Bác|Bac|Chú|Chu)\.?\s+(.+)$",
    flags=re.IGNORECASE,
)
_LEADING_PLATE_RE = re.compile(
    r"^\s*\d{2}[A-Z]{1,2}\d?(?:[-.\s]+\d{3,5})(?:[.\s]+\d{2})?\b[-–—:;/,\s]*",
    flags=re.IGNORECASE,
)
_PALLET_PREFIX_RE = re.compile(r"\b(?:pallets?|pl|p)\s*(?=\d)", flags=re.IGNORECASE)
_RANGE_SEP_SPACE_RE = re.compile(r"\s*(\.\.|[-–—~])\s*")
_RANGE_TOKEN_RE = re.compile(r"^(\d+)(?:\.\.|[-–—~])(\d+)$")
_CT_SHEET_REF_RE = re.compile(r"'Chi tiết hàng XH[^']*'!")
_MAX_DRIVER_TAG_LEN = 12  # len("Chi tiết hàng XH ") == 17 -> 17 + 12 (+2) <= 31


class MultiTruckValidationError(ValueError):
    """Raised when multi-truck pallet specifications or assignments are invalid."""


@dataclass(frozen=True)
class TruckAssignment:
    truck_info: str
    pallets: tuple[int, ...] = ()


def parse_pallet_spec(spec: str | Sequence[int]) -> list[int]:
    """Parse flexible pallet notation ('2, 6-10, 14..21', '13+5+3+1', [1, 2]) into sorted ints."""
    if not isinstance(spec, str):
        if isinstance(spec, Sequence):
            items = list(spec)
            if not items:
                raise MultiTruckValidationError("Vui lòng nhập danh sách số Pallet cho xe.")
            seen: set[int] = set()
            for raw in items:
                if isinstance(raw, bool) or not isinstance(raw, int):
                    raise MultiTruckValidationError(f"Số Pallet {raw!r} không hợp lệ.")
                if raw <= 0:
                    raise MultiTruckValidationError(f"Số Pallet {raw} phải lớn hơn 0.")
                if raw in seen:
                    raise MultiTruckValidationError(f"Số Pallet {raw} bị nhập trùng trong cùng một xe.")
                seen.add(raw)
            return sorted(seen)
        raise MultiTruckValidationError("Định dạng danh sách Pallet không hợp lệ.")

    cleaned = spec.strip()
    if not cleaned:
        raise MultiTruckValidationError("Vui lòng nhập danh sách số Pallet cho xe.")

    normalized = _PALLET_PREFIX_RE.sub("", cleaned)
    normalized = _RANGE_SEP_SPACE_RE.sub(r"\1", normalized)
    tokens = [tok for tok in re.split(r"[\s+,;/]+", normalized.strip()) if tok]
    if not tokens:
        raise MultiTruckValidationError("Vui lòng nhập danh sách số Pallet cho xe.")

    pallets: set[int] = set()
    for tok in tokens:
        if tok.isdigit():
            num = int(tok)
            if num <= 0:
                raise MultiTruckValidationError(f"Số Pallet '{tok}' phải lớn hơn 0.")
            if num in pallets:
                raise MultiTruckValidationError(f"Số Pallet {num} bị nhập trùng trong cùng một xe.")
            pallets.add(num)
            continue

        m = _RANGE_TOKEN_RE.match(tok)
        if not m:
            raise MultiTruckValidationError(
                f"Ký hiệu Pallet '{tok}' không hợp lệ (ví dụ hợp lệ: 2, 6-10 hoặc 13+5+3+1)."
            )
        start, end = int(m.group(1)), int(m.group(2))
        if start <= 0 or end <= 0:
            raise MultiTruckValidationError(f"Khoảng Pallet '{tok}' phải lớn hơn 0.")
        if start > end:
            raise MultiTruckValidationError(
                f"Khoảng Pallet '{tok}' không hợp lệ (số bắt đầu {start} lớn hơn số kết thúc {end})."
            )
        if end - start > 500:
            raise MultiTruckValidationError(f"Khoảng Pallet '{tok}' vượt quá giới hạn cho phép.")
        for num in range(start, end + 1):
            if num in pallets:
                raise MultiTruckValidationError(f"Số Pallet {num} bị nhập trùng trong cùng một xe.")
            pallets.add(num)

    if not pallets:
        raise MultiTruckValidationError("Vui lòng nhập danh sách số Pallet cho xe.")
    return sorted(pallets)


def _clean_driver_candidate(raw: str) -> str:
    cleaned = _INVALID_SHEET_CHARS_RE.sub(" ", raw)
    cleaned = re.sub(r"\([^)]*\)", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" -–—.,;:/")
    if not cleaned:
        return ""
    if len(cleaned) <= _MAX_DRIVER_TAG_LEN:
        return cleaned
    words = cleaned.split()
    if words and len(words[-1]) <= _MAX_DRIVER_TAG_LEN:
        return words[-1]
    return cleaned[:_MAX_DRIVER_TAG_LEN].strip()


def extract_driver_short_name(truck_info: str, fallback_index: int = 1) -> str:
    """Derive short driver/sheet tag (e.g. '99H-04800     Mr Dũng' -> 'Dũng')."""
    text = (truck_info or "").strip()
    if not text:
        return f"Xe {fallback_index}"

    m = _HONORIFIC_RE.search(text)
    if m:
        cand = _clean_driver_candidate(m.group(1))
        if cand:
            return cand

    without_plate = _LEADING_PLATE_RE.sub("", text).strip()
    if without_plate and without_plate != text:
        cand = _clean_driver_candidate(without_plate)
        if cand:
            return cand

    cand = _clean_driver_candidate(text)
    return cand or f"Xe {fallback_index}"


def resolve_unique_driver_names(truck_infos: Sequence[str]) -> list[str]:
    """Extract per-truck driver tags and disambiguate collisions ('Huy 1', 'Huy 2')."""
    raw_names = [
        extract_driver_short_name(info, fallback_index=idx + 1)
        for idx, info in enumerate(truck_infos)
    ]
    counts: dict[str, int] = {}
    for name in raw_names:
        key = name.casefold()
        counts[key] = counts.get(key, 0) + 1

    seen_occurrence: dict[str, int] = {}
    used_keys: set[str] = set()
    resolved: list[str] = []
    for name in raw_names:
        key = name.casefold()
        if counts[key] == 1 and key not in used_keys:
            used_keys.add(key)
            resolved.append(name)
            continue

        occ = seen_occurrence.get(key, 0) + 1
        seen_occurrence[key] = occ
        base = name[: max(1, _MAX_DRIVER_TAG_LEN - 2)].rstrip()
        candidate = f"{base} {occ}"
        while candidate.casefold() in used_keys:
            occ += 1
            candidate = f"{base} {occ}"
        used_keys.add(candidate.casefold())
        resolved.append(candidate)
    return resolved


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
            copy(cell.protection) if cell.has_style else None,
        )
    return {
        "old_r": row_idx,
        "height": ws.row_dimensions[row_idx].height,
        "hidden": bool(ws.row_dimensions[row_idx].hidden),
        "cells": cells,
    }


def _apply_ct_row(ws, new_r: int, snap: dict) -> None:
    old_r = snap["old_r"]
    ws.row_dimensions[new_r].height = snap["height"]
    ws.row_dimensions[new_r].hidden = snap["hidden"]
    for c, (val, has_style, font, fill, border, alignment, num_fmt, protection) in snap["cells"].items():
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
            if protection is not None:
                dst.protection = copy(protection)
        else:
            dst.font = Font()
            dst.fill = PatternFill(fill_type=None)
            dst.border = Border()
            dst.alignment = Alignment()
            dst.number_format = "General"
            dst.protection = Protection()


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


def _clear_ct_data_row_fills(ws, start_row: int, end_row: int, max_col: int) -> None:
    """Remove cell background fills on detail data rows while preserving header & summary rows."""
    if end_row < start_row:
        return
    no_fill = PatternFill(fill_type=None)
    for r in range(start_row, end_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            if cell.has_style and cell.fill and cell.fill.fill_type is not None:
                cell.fill = copy(no_fill)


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


def _coerce_pallet_no(raw: object) -> int | None:
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, int):
        return raw if raw > 0 else None
    if isinstance(raw, float):
        if raw.is_integer() and int(raw) > 0:
            return int(raw)
        return None
    text = str(raw).strip()
    if not text:
        return None
    text = _PALLET_PREFIX_RE.sub("", text).strip()
    if text.isdigit() and int(text) > 0:
        return int(text)
    try:
        fval = float(text)
        if fval.is_integer() and int(fval) > 0:
            return int(fval)
    except ValueError:
        pass
    return None


def _coerce_int(raw: object) -> int:
    if raw is None or isinstance(raw, bool):
        return 0
    if isinstance(raw, int):
        return raw
    if isinstance(raw, float):
        return int(round(raw))
    text = str(raw).strip().replace(",", "")
    if not text:
        return 0
    try:
        return int(round(float(text)))
    except ValueError:
        return 0


def _locate_master_ct_sheet(wb: openpyxl.Workbook):
    if "Chi tiết hàng XH hàng ngày" in wb.sheetnames:
        return wb["Chi tiết hàng XH hàng ngày"]
    if "Chi tiết hàng XH" in wb.sheetnames:
        return wb["Chi tiết hàng XH"]
    for sname in wb.sheetnames:
        if sname.strip().startswith("Chi tiết hàng XH"):
            return wb[sname]
    raise KeyError("Workbook không có sheet 'Chi tiết hàng XH hàng ngày' hoặc 'Chi tiết hàng XH'.")


def _locate_proto_phoi_sheet(wb: openpyxl.Workbook):
    if "TPV phôi in" in wb.sheetnames:
        return wb["TPV phôi in"]
    for sname in wb.sheetnames:
        if sname.strip().startswith("TPV phôi in"):
            return wb[sname]
    return None


def _locate_proto_bbgn_sheet(wb: openpyxl.Workbook):
    exact = next((s for s in wb.sheetnames if s.strip().lower() == "bbgn"), None)
    if exact is not None:
        return wb[exact]
    pref = next((s for s in wb.sheetnames if s.strip().lower().startswith("bbgn")), None)
    if pref is not None:
        return wb[pref]
    return None


def inspect_list_chung_tu_pallets(source_xlsx: Path) -> dict:
    """Inspect detail rows in a Tổng hợp / List chứng từ workbook and summarize pallets."""
    wb = openpyxl.load_workbook(source_xlsx, data_only=False)
    try:
        ws_ct = _locate_master_ct_sheet(wb)
        sr = _find_summary_row(ws_ct)
        last_data = sr - 1

        pallet_map: dict[int, dict] = {}
        truck_order: list[str] = []
        truck_pallets: dict[str, set[int]] = {}
        total_ctns = 0
        total_rows = 0
        last_pallet: int | None = None

        for r in range(3, last_data + 1):
            raw_part = ws_ct.cell(r, 1).value
            part = "" if raw_part is None else str(raw_part).strip()
            if not part:
                continue
            p_no = _coerce_pallet_no(ws_ct.cell(r, 7).value)
            if p_no is None:
                p_no = last_pallet
            if p_no is None:
                continue
            last_pallet = p_no

            ctns = _coerce_int(ws_ct.cell(r, 2).value)
            trk_raw = ws_ct.cell(r, 9).value
            trk = "" if trk_raw is None else str(trk_raw).strip()

            total_ctns += ctns
            total_rows += 1
            entry = pallet_map.get(p_no)
            if entry is None:
                entry = {
                    "pallet_no": p_no,
                    "ctns": 0,
                    "row_count": 0,
                    "parts": [],
                    "truck_info": trk,
                }
                pallet_map[p_no] = entry
            entry["ctns"] += ctns
            entry["row_count"] += 1
            if part not in entry["parts"]:
                entry["parts"].append(part)
            if trk and not entry["truck_info"]:
                entry["truck_info"] = trk
            if trk:
                if trk not in truck_pallets:
                    truck_order.append(trk)
                    truck_pallets[trk] = set()
                truck_pallets[trk].add(p_no)
    finally:
        wb.close()

    try:
        inferred_name = infer_list_chung_tu_filename(source_xlsx)
    except ValueError:
        inferred_name = ""

    pallets_sorted = [pallet_map[k] for k in sorted(pallet_map)]
    detected_trucks: list[dict] = []
    if truck_order:
        drv_names = resolve_unique_driver_names(truck_order)
        for trk, drv in zip(truck_order, drv_names):
            detected_trucks.append(
                {
                    "truck_info": trk,
                    "driver_name": drv,
                    "pallets": sorted(truck_pallets[trk]),
                }
            )

    return {
        "total_pallets": len(pallets_sorted),
        "total_ctns": total_ctns,
        "total_rows": total_rows,
        "pallets": pallets_sorted,
        "detected_trucks": detected_trucks,
        "inferred_output_name": inferred_name,
    }


def _clone_worksheet_full(wb: openpyxl.Workbook, src_ws, new_title: str):
    """Clone worksheet preserving views/zoom, tabColor, conditional formatting, print_area & independent ArrayFormulas."""
    dst = wb.copy_worksheet(src_ws)
    dst.title = new_title
    dst.sheet_properties = deepcopy(src_ws.sheet_properties)
    dst.views = deepcopy(src_ws.views)
    for sv in dst.views.sheetView:
        sv.tabSelected = False
    dst.conditional_formatting = deepcopy(src_ws.conditional_formatting)
    dst.row_breaks = deepcopy(src_ws.row_breaks)
    dst.col_breaks = deepcopy(src_ws.col_breaks)
    if src_ws.print_title_rows:
        dst.print_title_rows = src_ws.print_title_rows
    if src_ws.print_title_cols:
        dst.print_title_cols = src_ws.print_title_cols
    if src_ws.print_area:
        raw_pa = str(src_ws.print_area)
        pa_range = raw_pa.split("!", 1)[1] if "!" in raw_pa else raw_pa
        dst.print_area = pa_range

    for cell in dst._cells.values():
        if isinstance(cell._value, ArrayFormula):
            af = cell._value
            cell.value = ArrayFormula(ref=af.ref, text=af.text)
    return dst


def _format_tpv_phoi_in_sheet(ws_phoi, truck_val: str | None, num_unique: int) -> None:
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

    unmerged_rows: set[int] = set()
    for rng in list(ws_phoi.merged_cells.ranges):
        if rng.min_row >= 6 and rng.max_row <= 41:
            unmerged_rows.update(range(max(6, rng.min_row), min(41, rng.max_row) + 1))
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
        if row6_height is not None and (
            r in unmerged_rows or ws_phoi.row_dimensions[r].height is None
        ):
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


def _rewrite_sheet_ct_refs(ws, target_ct_title: str) -> None:
    replacement = f"'{target_ct_title}'!"
    for cell in ws._cells.values():
        val = cell.value
        if isinstance(val, ArrayFormula):
            new_text = _CT_SHEET_REF_RE.sub(replacement, val.text)
            cell.value = ArrayFormula(ref=val.ref, text=new_text)
        elif isinstance(val, str) and val.startswith("="):
            cell.value = _CT_SHEET_REF_RE.sub(replacement, val)


def _update_bbgn_sheet_for_ct(
    ws_bb,
    target_ct_title: str,
    target_sr: int,
    truck_val: str | None,
) -> None:
    _rewrite_sheet_ct_refs(ws_bb, target_ct_title)
    e18_val = ws_bb["E18"].value
    if isinstance(e18_val, str) and e18_val.startswith("="):
        ws_bb["E18"].value = re.sub(
            r"('Chi tiết hàng XH[^']*'!\$?D\$?)\d+",
            rf"\g<1>{target_sr + 1}",
            e18_val,
        )
    h19_val = ws_bb["H19"].value
    if isinstance(h19_val, str) and h19_val.startswith("="):
        ws_bb["H19"].value = re.sub(
            r"('Chi tiết hàng XH[^']*'!\$?B\$?)\d+",
            rf"\g<1>{target_sr}",
            h19_val,
        )
    ws_bb["E3"].value = truck_val
    ws_bb["E40"].value = "=E3"
    ws_bb.print_area = "$A$1:$E$67"


def _rewrite_summary_formula(
    expr: str,
    orig_last_data: int,
    new_last_data: int,
    row_map: dict[int, int],
) -> str:
    updated = re.sub(
        rf"(?<![!$])\b([A-M]3:\$?[A-M]\$?){orig_last_data}\b",
        rf"\g<1>{new_last_data}",
        expr,
    )

    def _repl(m: re.Match[str]) -> str:
        col = m.group(1)
        r_num = int(m.group(2))
        mapped = row_map.get(r_num)
        return f"{col}{mapped}" if mapped is not None else m.group(0)

    return re.sub(r"(?<![!$])\b([A-R])(\d+)\b", _repl, updated)


def _extract_workbook_pallets_and_rows(ws_ct, last_data: int, max_col: int) -> tuple[list[tuple[int | None, dict]], set[int]]:
    rows: list[tuple[int | None, dict]] = []
    workbook_pallets: set[int] = set()
    last_pallet: int | None = None
    for r in range(3, last_data + 1):
        snap = _snapshot_ct_row(ws_ct, r, max_col)
        raw_part = snap["cells"][1][0]
        part = "" if raw_part is None else str(raw_part).strip()
        if not part:
            rows.append((None, snap))
            continue
        p_no = _coerce_pallet_no(snap["cells"][7][0])
        if p_no is None:
            p_no = last_pallet
        if p_no is not None:
            last_pallet = p_no
            workbook_pallets.add(p_no)
        rows.append((p_no, snap))
    return rows, workbook_pallets


def _validate_truck_pallet_coverage(
    assignments: Sequence[TruckAssignment],
    workbook_pallets: set[int],
) -> dict[int, str]:
    if not workbook_pallets:
        raise MultiTruckValidationError("File nguồn không có dữ liệu Pallet trong sheet Chi tiết.")

    seen_pallets: dict[int, int] = {}
    pallet_to_truck_info: dict[int, str] = {}
    for idx, item in enumerate(assignments, start=1):
        p_list = parse_pallet_spec(item.pallets)
        for p in p_list:
            if p in seen_pallets:
                prev_idx = seen_pallets[p]
                raise MultiTruckValidationError(
                    f"Pallet {p} bị phân bổ trùng giữa Xe {prev_idx} và Xe {idx}."
                )
            seen_pallets[p] = idx
            pallet_to_truck_info[p] = item.truck_info.strip()

    assigned_set = set(seen_pallets.keys())
    unknown = sorted(assigned_set - workbook_pallets)
    if unknown:
        raise MultiTruckValidationError(
            f"Pallet {', '.join(map(str, unknown))} không có trong lô hàng "
            f"(lô hàng gồm các Pallet: {', '.join(map(str, sorted(workbook_pallets)))})."
        )

    missing = sorted(workbook_pallets - assigned_set)
    if missing:
        raise MultiTruckValidationError(
            f"Còn Pallet {', '.join(map(str, missing))} chưa được phân bổ vào xe nào."
        )

    return pallet_to_truck_info


def _sort_key_ct_snap(snap: dict) -> tuple[int, str]:
    raw = snap["cells"][1][0]
    part = "" if raw is None else str(raw).strip()
    return (0, part) if part else (1, "")


def build_list_chung_tu_workbook(
    source_xlsx: Path,
    out_xlsx: Path,
    truck_info: str = "",
    truck_assignments: Sequence[TruckAssignment] | None = None,
) -> Path:
    assignments_list = list(truck_assignments) if truck_assignments is not None else []
    is_multi_truck = len(assignments_list) >= 2
    effective_single_truck = truck_info
    single_pallets_to_validate: tuple[int, ...] = ()
    if len(assignments_list) == 1:
        effective_single_truck = assignments_list[0].truck_info or truck_info
        single_pallets_to_validate = tuple(assignments_list[0].pallets)

    truck_val = effective_single_truck.strip() or None
    wb = load_workbook_preserving_row_heights(source_xlsx)
    try:
        for sname in list(wb.sheetnames):
            if sname.strip().lower() in _REMOVED_SHEET_KEYS:
                del wb[sname]

        if not is_multi_truck:
            ws_ct = _locate_master_ct_sheet(wb)
            sr = _find_summary_row(ws_ct)
            last_data = sr - 1
            max_col = max(17, ws_ct.max_column)

            if single_pallets_to_validate:
                _, wb_pallets = _extract_workbook_pallets_and_rows(ws_ct, last_data, max_col)
                _validate_truck_pallet_coverage(
                    [TruckAssignment(effective_single_truck, single_pallets_to_validate)],
                    wb_pallets,
                )

            # If converting back from an already-split multi-truck workbook, restore standard 4-sheet names
            was_split_workbook = ws_ct.title != "Chi tiết hàng XH hàng ngày" or any(
                s not in {"Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in"}
                and s.strip().lower() != "bbgn"
                for s in wb.sheetnames
            )
            if was_split_workbook:
                ws_phoi_proto = _locate_proto_phoi_sheet(wb)
                ws_bb_proto = _locate_proto_bbgn_sheet(wb)
                keep_objs = {ws_ct}
                if "Tổng hợp" in wb.sheetnames:
                    keep_objs.add(wb["Tổng hợp"])
                if ws_phoi_proto is not None:
                    keep_objs.add(ws_phoi_proto)
                if ws_bb_proto is not None:
                    keep_objs.add(ws_bb_proto)
                for sname in list(wb.sheetnames):
                    if wb[sname] not in keep_objs:
                        del wb[sname]
                ws_ct.title = "Chi tiết hàng XH hàng ngày"
                ws_ct.print_area = f"$A$1:$K${sr}"
                if ws_phoi_proto is not None:
                    ws_phoi_proto.title = "TPV phôi in"
                    _rewrite_sheet_ct_refs(ws_phoi_proto, "Chi tiết hàng XH hàng ngày")
                    ws_phoi_proto.print_area = "$A$1:$H$42"
                if ws_bb_proto is not None:
                    ws_bb_proto.title = "bbgn "
                    _update_bbgn_sheet_for_ct(ws_bb_proto, "Chi tiết hàng XH hàng ngày", sr, truck_val)

            num_unique = 0
            if last_data >= 3:
                snaps = [_snapshot_ct_row(ws_ct, r, max_col) for r in range(3, last_data + 1)]
                sorted_snaps = sorted(snaps, key=_sort_key_ct_snap)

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
                _clear_ct_data_row_fills(ws_ct, 3, last_data, max_col)

            if "TPV phôi in" in wb.sheetnames:
                _format_tpv_phoi_in_sheet(wb["TPV phôi in"], truck_val=truck_val, num_unique=num_unique)

            bbgn_name = next((s for s in wb.sheetnames if s.strip().lower() == "bbgn"), None)
            if bbgn_name is not None:
                ws_bb = wb[bbgn_name]
                ws_bb["E3"].value = truck_val
                ws_bb["E40"].value = "=E3"

            out_xlsx.parent.mkdir(parents=True, exist_ok=True)
            wb.save(out_xlsx)
            return out_xlsx

        # --- Multi-Truck Path (N >= 2 trucks) ---
        ws_master = _locate_master_ct_sheet(wb)
        ws_phoi_proto = _locate_proto_phoi_sheet(wb)
        ws_bb_proto = _locate_proto_bbgn_sheet(wb)
        if ws_phoi_proto is None or ws_bb_proto is None:
            raise MultiTruckValidationError(
                "File nguồn thiếu sheet 'TPV phôi in' hoặc 'bbgn' để tách theo từng xe."
            )

        orig_sr = _find_summary_row(ws_master)
        orig_last_data = orig_sr - 1
        max_col = max(17, ws_master.max_column)

        pallet_rows, workbook_pallets = _extract_workbook_pallets_and_rows(
            ws_master, orig_last_data, max_col
        )
        pallet_to_truck_info = _validate_truck_pallet_coverage(assignments_list, workbook_pallets)

        # Keep only Tổng hợp, ws_master, ws_phoi_proto, ws_bb_proto before cloning per-truck sheets
        keep_sheets = {ws_master, ws_phoi_proto, ws_bb_proto}
        if "Tổng hợp" in wb.sheetnames:
            keep_sheets.add(wb["Tổng hợp"])
        for sname in list(wb.sheetnames):
            if wb[sname] not in keep_sheets:
                del wb[sname]

        ws_phoi_proto.title = "__proto_tpv_phoi_in__"
        ws_bb_proto.title = "__proto_bbgn__"

        # Master sheet becomes 'Chi tiết hàng XH' in original pallet order with col I stamped per pallet
        ws_master.title = "Chi tiết hàng XH"
        ws_master.print_area = f"$A$1:$K${orig_sr}"
        last_seen_p: int | None = None
        for r in range(3, orig_last_data + 1):
            raw_part = ws_master.cell(r, 1).value
            if raw_part is None or not str(raw_part).strip():
                ws_master.cell(r, 9).value = None
                continue
            p_no = _coerce_pallet_no(ws_master.cell(r, 7).value)
            if p_no is None:
                p_no = last_seen_p
            if p_no is not None:
                last_seen_p = p_no
                ws_master.cell(r, 9).value = pallet_to_truck_info.get(p_no) or None
        _clear_ct_data_row_fills(ws_master, 3, orig_last_data, max_col)

        summary_snaps = [_snapshot_ct_row(ws_master, orig_sr + off, max_col) for off in range(5)]
        driver_names = resolve_unique_driver_names([a.truck_info for a in assignments_list])

        ordered_sheets = []
        if "Tổng hợp" in wb.sheetnames:
            ordered_sheets.append(wb["Tổng hợp"])
        ordered_sheets.append(ws_master)

        empty_fill = PatternFill(fill_type=None)
        empty_border = Border()

        for assignment, drv_name in zip(assignments_list, driver_names):
            t_val = assignment.truck_info.strip() or None
            t_pallets = set(parse_pallet_spec(assignment.pallets))

            ct_title = f"Chi tiết hàng XH {drv_name}"
            phoi_title = f"TPV phôi in {drv_name}"
            bbgn_title = f"bbgn {drv_name}"

            # 1. Per-truck 'Chi tiết hàng XH <Driver>'
            ws_t_ct = _clone_worksheet_full(wb, ws_master, ct_title)
            truck_snaps = sorted(
                [snap for p_no, snap in pallet_rows if p_no in t_pallets],
                key=_sort_key_ct_snap,
            )
            truck_row_count = len(truck_snaps)
            truck_last_data = 2 + truck_row_count
            truck_sr = 3 + truck_row_count

            for idx, snap in enumerate(truck_snaps):
                new_r = 3 + idx
                _apply_ct_row(ws_t_ct, new_r, snap)
                ws_t_ct.cell(new_r, 9).value = t_val

            if truck_last_data >= 3:
                _apply_part_group_borders(ws_t_ct, 3, truck_last_data)
                _clear_ct_data_row_fills(ws_t_ct, 3, truck_last_data, max_col)

            truck_num_unique = len(
                {
                    str(ws_t_ct.cell(r, 1).value).strip()
                    for r in range(3, truck_last_data + 1)
                    if ws_t_ct.cell(r, 1).value is not None and str(ws_t_ct.cell(r, 1).value).strip()
                }
            )

            # Place 5-row summary block immediately after truck_last_data
            row_map = {orig_sr + off: truck_sr + off for off in range(5)}
            for off, s_snap in enumerate(summary_snaps):
                dst_r = truck_sr + off
                _apply_ct_row(ws_t_ct, dst_r, s_snap)
                for c in range(1, 14):
                    c_val = s_snap["cells"][c][0]
                    if isinstance(c_val, str) and c_val.startswith("="):
                        ws_t_ct.cell(dst_r, c).value = _rewrite_summary_formula(
                            c_val,
                            orig_last_data=orig_last_data,
                            new_last_data=truck_last_data,
                            row_map=row_map,
                        )

            ws_t_ct.cell(truck_sr + 1, 4).value = len(t_pallets)

            # Clear stale data/summary cells below truck_sr + 4 in columns A..M
            clear_end = max(orig_sr + 4, truck_sr + 4)
            for clr_r in range(truck_sr + 5, clear_end + 1):
                ws_t_ct.row_dimensions[clr_r].height = None
                for c in range(1, 14):
                    cell = ws_t_ct.cell(clr_r, c)
                    cell.value = None
                    cell.fill = copy(empty_fill)
                    cell.border = copy(empty_border)

            ws_t_ct.print_area = f"$A$1:$K${truck_sr}"

            # 2. Per-truck 'TPV phôi in <Driver>'
            ws_t_phoi = _clone_worksheet_full(wb, ws_phoi_proto, phoi_title)
            _rewrite_sheet_ct_refs(ws_t_phoi, ct_title)
            _format_tpv_phoi_in_sheet(ws_t_phoi, truck_val=t_val, num_unique=truck_num_unique)
            ws_t_phoi.print_area = "$A$1:$H$42"

            # 3. Per-truck 'bbgn <Driver>'
            ws_t_bb = _clone_worksheet_full(wb, ws_bb_proto, bbgn_title)
            _update_bbgn_sheet_for_ct(ws_t_bb, ct_title, truck_sr, t_val)

            ordered_sheets.extend([ws_t_ct, ws_t_phoi, ws_t_bb])

        del wb["__proto_tpv_phoi_in__"]
        del wb["__proto_bbgn__"]
        wb._sheets = ordered_sheets

        # Ensure only the first visible sheet has tabSelected=True (avoid multi-sheet Group mode)
        for idx, ws in enumerate(wb._sheets):
            if ws.views and ws.views.sheetView:
                ws.views.sheetView[0].tabSelected = idx == 0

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
        if "Chi tiết hàng XH" in wb.sheetnames:
            candidates.append(wb["Chi tiết hàng XH"].cell(1, 11).value)
        bbgn_name = next(
            (
                s
                for s in wb.sheetnames
                if s.strip().lower() == "bbgn" or s.strip().lower().startswith("bbgn ")
            ),
            None,
        )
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
