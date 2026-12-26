from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path
import re
import openpyxl

from tpv_auto.readers import read_hang_xuat_quantities, read_warehouse_packing
from tpv_auto.sandbox_service import (
    _scan_kh_schedule_date_columns,
    detect_warehouse_delivery_date,
)

_MONTH_NAME_MAP = {
    "JAN": 1,
    "FEB": 2,
    "MAR": 3,
    "APR": 4,
    "MAY": 5,
    "JUN": 6,
    "JUNE": 6,
    "JUL": 7,
    "JULY": 7,
    "AUG": 8,
    "SEP": 9,
    "SEPT": 9,
    "OCT": 10,
    "NOV": 11,
    "DEC": 12,
}


def detect_po_cutoff_date(
    filename: str,
    fallback_year: int | None = None,
    today_override: date | None = None,
) -> date | None:
    stem = Path(filename).stem.strip()
    # Pattern 1: YYYY.MM.DD or YYYY-MM-DD
    m_ymd = re.search(r"(?<!\d)(20\d{2})[.\-_](\d{1,2})[.\-_](\d{1,2})(?!\d)", stem)
    if m_ymd:
        try:
            return date(int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3)))
        except ValueError:
            pass

    # Pattern 2: DD.MON or DD.MON.YYYY (e.g. 21.DEC, 07.DEC.2026)
    m_dmon = re.search(
        r"(?<!\d)(\d{1,2})[.\-_\s]+(JAN|FEB|MAR|APR|MAY|JUNE?|JULY?|AUG|SEPT?|OCT|NOV|DEC)(?:[.\-_\s]*(20\d{2}))?(?!\d)",
        stem,
        flags=re.IGNORECASE,
    )
    if m_dmon:
        day_i = int(m_dmon.group(1))
        mon_i = _MONTH_NAME_MAP[m_dmon.group(2).upper()]
        ref_today = today_override or date.today()
        if m_dmon.group(3):
            yr_i = int(m_dmon.group(3))
        elif fallback_year is not None:
            yr_i = fallback_year
        else:
            yr_i = ref_today.year
        try:
            cand = date(yr_i, mon_i, day_i)
            if not m_dmon.group(3) and fallback_year is None and cand > ref_today + timedelta(days=30):
                cand = date(yr_i - 1, mon_i, day_i)
            return cand
        except ValueError:
            pass
    return None


def inspect_warehouse_detail(path: Path) -> dict:
    dt = detect_warehouse_delivery_date(path)
    pack = read_warehouse_packing(path)
    seen_pallets: set[int] = set()
    rows = []
    for idx, p in enumerate(pack, start=1):
        is_first = p.pallet_no not in seen_pallets
        seen_pallets.add(p.pallet_no)
        if p.full_boxes > 0 and p.odd_pcs > 0:
            pack_case = "full_and_odd"
        elif p.full_boxes == 0 and p.odd_pcs > 0:
            pack_case = "odd_only"
        else:
            pack_case = "full"
        rows.append(
            {
                "stt": idx,
                "pallet_no": p.pallet_no,
                "is_first_in_pallet": is_first,
                "part_no": p.part_no,
                "lot_no": p.lot_no,
                "lot_prefix": p.lot_no[:1].upper() if p.lot_no else "",
                "full_boxes": p.full_boxes,
                "std_pcs_per_box": p.std_pcs_per_box,
                "odd_pcs": p.odd_pcs,
                "odd_boxes": p.odd_boxes,
                "total_boxes": p.total_boxes,
                "total_pcs": p.total_pcs,
                "pack_case": pack_case,
            }
        )
    return {
        "ok": True,
        "kind": "warehouse",
        "filename": path.name,
        "detected_delivery_date": dt.isoformat() if dt else None,
        "total_rows": len(rows),
        "total_pallets": len({p.pallet_no for p in pack}),
        "total_boxes": sum(p.total_boxes for p in pack),
        "total_pcs": sum(p.total_pcs for p in pack),
        "lot_groups": sorted({p.lot_no[:1].upper() for p in pack if p.lot_no}),
        "rows": rows,
    }


def _to_int_safe(raw: object) -> int:
    if raw is None or raw == "":
        return 0
    if isinstance(raw, bool):
        return int(raw)
    if isinstance(raw, (int, float)):
        return int(round(raw))
    s = str(raw).strip().replace(",", "")
    if not s:
        return 0
    try:
        return int(round(float(s)))
    except ValueError:
        return 0


def inspect_schedule_detail(path: Path) -> dict:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        if "HÀNG GIAO DO" not in wb.sheetnames:
            ws_first = wb["Xác nhận 1"] if "Xác nhận 1" in wb.sheetnames else wb[wb.sheetnames[0]]
            hdr_r, col_dates = _scan_kh_schedule_date_columns(ws_first)
            if col_dates:
                sorted_cols = sorted(col_dates.items(), key=lambda kv: kv[0])
                avail_dates = [dt.isoformat() for _, dt in sorted_cols]
                totals_by_date = {iso: 0 for iso in avail_dates}
                part_order: list[str] = []
                by_part: dict[str, dict[str, int]] = {}
                skip_tokens = {"ITEM", "PART NO", "TOTAL", "TỔNG", "TONG", "SUM"}

                for r in range(hdr_r + 1, ws_first.max_row + 1):
                    raw_part = ws_first.cell(r, 1).value
                    if raw_part is None:
                        continue
                    part = str(raw_part).strip()
                    if not part or part.upper() in skip_tokens:
                        continue
                    if part not in by_part:
                        by_part[part] = {iso: 0 for iso in avail_dates}
                        part_order.append(part)
                    for c, dt in sorted_cols:
                        iso = dt.isoformat()
                        q = _to_int_safe(ws_first.cell(r, c).value)
                        if q > 0:
                            by_part[part][iso] += q
                            totals_by_date[iso] += q

                rows = [
                    {
                        "part_no": p,
                        "total_pcs": sum(by_part[p].values()),
                        "quantities_by_date": by_part[p],
                    }
                    for p in part_order
                ]
                return {
                    "ok": True,
                    "kind": "schedule",
                    "filename": path.name,
                    "schedule_type": "kh_plan",
                    "available_dates": avail_dates,
                    "totals_by_date": totals_by_date,
                    "total_parts": len(rows),
                    "total_pcs": sum(totals_by_date.values()),
                    "rows": rows,
                }
    finally:
        wb.close()

    quantities = read_hang_xuat_quantities(path)
    rows = [{"part_no": p, "qty_pcs": q} for p, q in sorted(quantities.items())]
    return {
        "ok": True,
        "kind": "schedule",
        "filename": path.name,
        "schedule_type": "hang_xuat",
        "available_dates": [],
        "totals_by_date": {},
        "total_parts": len(rows),
        "total_pcs": sum(quantities.values()),
        "rows": rows,
    }
