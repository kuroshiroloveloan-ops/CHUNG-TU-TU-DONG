from __future__ import annotations

from collections import defaultdict
from copy import copy
from datetime import date, datetime
from pathlib import Path
import shutil
import openpyxl
from openpyxl.utils import get_column_letter

from tpv_auto.models import (
    DeclarationSet,
    MasterItem,
    PackingListLine,
    PoLineAllocation,
)
from tpv_auto.xlsx_preserve import load_workbook_preserving_row_heights


class InsufficientPoBalanceError(ValueError):
    """Raised when PO balance in 'PO balance 2026.xlsx' is insufficient for requested shipment."""

    def __init__(self, shortages: dict[str, tuple[int, int]]) -> None:
        self.shortages = shortages
        lines = [
            f"{part}: needed={need}, available_po_balance={avail}, short={need - avail}"
            for part, (need, avail) in sorted(shortages.items())
        ]
        super().__init__("Insufficient PO balance:\n" + "\n".join(lines))


def _to_int(val: object) -> int:
    if val is None or val == "":
        return 0
    if isinstance(val, bool):
        return int(val)
    if isinstance(val, (int, float)):
        return int(round(val))
    s = str(val).strip().replace(",", "")
    return int(round(float(s))) if s else 0


def allocate_fifo_pos(
    po_rows: list[dict],
    needed_by_part: dict[str, int],
) -> list[PoLineAllocation]:
    available_by_part: dict[str, int] = defaultdict(int)
    for row in po_rows:
        item = str(row["item"]).strip()
        bal = _to_int(row["balance"])
        if bal > 0:
            available_by_part[item] += bal

    shortages: dict[str, tuple[int, int]] = {}
    for part, need in sorted(needed_by_part.items()):
        if need <= 0:
            continue
        avail = available_by_part.get(part, 0)
        if avail < need:
            shortages[part] = (need, avail)
    if shortages:
        raise InsufficientPoBalanceError(shortages)

    remaining_need = {part: qty for part, qty in needed_by_part.items() if qty > 0}
    allocations: list[PoLineAllocation] = []

    for row in po_rows:
        part = str(row["item"]).strip()
        need = remaining_need.get(part, 0)
        if need <= 0:
            continue
        bal = _to_int(row["balance"])
        if bal <= 0:
            continue
        take = min(bal, need)
        po_num = str(row["po_num"]).strip()
        allocations.append(PoLineAllocation(po_num=po_num, part_no=part, qty_pcs=take))
        remaining_need[part] = need - take

    return allocations


def build_declaration_sets(
    invoice_base_no: str,
    allocations: list[PoLineAllocation],
    pl_lines: list[PackingListLine],
    catalog: dict[str, MasterItem],
) -> list[DeclarationSet]:
    _ = catalog  # retained in signature for downstream extensibility/validation
    if not pl_lines:
        raise ValueError("Packing list lines cannot be empty")

    b_lines: list[PackingListLine] = []
    v_lines: list[PackingListLine] = []
    for line in pl_lines:
        lot_upper = line.lot_no.strip().upper()
        if lot_upper.startswith("B"):
            b_lines.append(line)
        elif lot_upper.startswith("V"):
            v_lines.append(line)
        else:
            raise ValueError(
                f"Unsupported Lot prefix on part {line.part_no}: {line.lot_no!r} (expected 'B*' or 'V*')"
            )

    total_alloc = sum(a.qty_pcs for a in allocations)
    total_pl = sum(l.total_pcs for l in pl_lines)
    if total_alloc != total_pl:
        raise ValueError(
            f"Total PO allocated pcs ({total_alloc}) != total Packing List pcs ({total_pl})"
        )

    # Single-lot-type delivery day -> keep single unsuffixed set TPV-VM<YYMMDD>
    if not b_lines or not v_lines:
        return [
            DeclarationSet(
                suffix="",
                invoice_no=invoice_base_no,
                po_allocations=list(allocations),
                packing_lines=list(pl_lines),
            )
        ]

    # Mixed day (both B* and V* lots exist): split PO allocations FIFO per part (-1 gets B qty first, -2 gets remainder)
    rem_b: dict[str, int] = defaultdict(int)
    for line in b_lines:
        rem_b[line.part_no] += line.total_pcs

    allocs_1: list[PoLineAllocation] = []
    allocs_2: list[PoLineAllocation] = []

    for alloc in allocations:
        b_need = rem_b.get(alloc.part_no, 0)
        if b_need >= alloc.qty_pcs:
            allocs_1.append(alloc)
            rem_b[alloc.part_no] = b_need - alloc.qty_pcs
        elif b_need > 0:
            allocs_1.append(
                PoLineAllocation(
                    po_num=alloc.po_num,
                    part_no=alloc.part_no,
                    qty_pcs=b_need,
                )
            )
            allocs_2.append(
                PoLineAllocation(
                    po_num=alloc.po_num,
                    part_no=alloc.part_no,
                    qty_pcs=alloc.qty_pcs - b_need,
                )
            )
            rem_b[alloc.part_no] = 0
        else:
            allocs_2.append(alloc)

    if any(v != 0 for v in rem_b.values()):
        raise ValueError(f"Failed to match B-lot quantities against PO allocations: {dict(rem_b)}")

    return [
        DeclarationSet(
            suffix="-1",
            invoice_no=f"{invoice_base_no}-1",
            po_allocations=allocs_1,
            packing_lines=b_lines,
        ),
        DeclarationSet(
            suffix="-2",
            invoice_no=f"{invoice_base_no}-2",
            po_allocations=allocs_2,
            packing_lines=v_lines,
        ),
    ]


def _extract_raw_month_day_year(cell_val: object) -> tuple[int, int, int | None] | None:
    if isinstance(cell_val, datetime):
        return (cell_val.month, cell_val.day, cell_val.year)
    if isinstance(cell_val, date):
        return (cell_val.month, cell_val.day, cell_val.year)
    if isinstance(cell_val, str) and "/" in cell_val:
        parts = cell_val.strip().split("/")
        if len(parts) >= 2 and parts[0].isdigit() and parts[1].isdigit():
            y: int | None = None
            if len(parts) >= 3 and parts[2].isdigit():
                y = int(parts[2])
                if y < 100:
                    y += 2000
            return (int(parts[0]), int(parts[1]), y)
    return None


def _resolve_block_dates(ws, ws_val, start_col: int, end_col_inclusive: int, anchor_year: int) -> dict[int, date]:
    """Resolve row-3 date headers left-to-right, rolling year +1 when month wraps (e.g. 12/29 -> 1/4 typed in Dec)."""
    resolved: dict[int, date] = {}
    running_year: int | None = None
    prev_md: tuple[int, int] | None = None

    for c in range(start_col, end_col_inclusive + 1):
        raw = ws_val.cell(3, c).value
        if raw is None:
            raw = ws.cell(3, c).value
        parsed = _extract_raw_month_day_year(raw)
        if parsed is None:
            continue
        m, d, y = parsed
        if running_year is None:
            running_year = y if y is not None else anchor_year
        else:
            if y is not None and y > running_year:
                running_year = y
            elif prev_md is not None and m < prev_md[0]:
                # Month wrapped (e.g. Dec -> Jan while Excel defaulted typed '1/4' to previous year)
                running_year += 1
        prev_md = (m, d)
        try:
            resolved[c] = date(running_year, m, d)
        except ValueError:
            continue
    return resolved


def _find_prev_populated_balance_col(ws_val, left_col: int, po_row_indices: list[int]) -> int:
    """Walk backwards from left_col - 1 down to col 11 (baseline BALANCE_QTY) to skip blank holiday/weekend columns."""
    for c in range(left_col - 1, 10, -1):
        if any(ws_val.cell(r, c).value is not None for r in po_row_indices):
            return c
    return 10


def _assert_not_backdated_before_populated(
    left_dates: dict[int, date],
    ws_val,
    delivery_date: date,
    po_row_indices: list[int],
) -> None:
    for c, hd in sorted(left_dates.items()):
        has_data = any(ws_val.cell(r, c).value is not None for r in po_row_indices)
        if not has_data:
            continue
        if delivery_date < hd:
            raise ValueError(
                f"Cannot process backdated delivery date {delivery_date.isoformat()} earlier than "
                f"already-deducted date {hd.isoformat()} in PO balance; roll back later dates first."
            )


def preview_fifo_po_detailed(
    po_balance_path: Path,
    delivery_date: date,
    needed_by_part: dict[str, int],
) -> tuple[list[PoLineAllocation], list[dict]]:
    if not po_balance_path.is_file():
        raise FileNotFoundError(f"PO balance workbook not found: {po_balance_path}")

    wb_val = openpyxl.load_workbook(po_balance_path, data_only=True)
    try:
        ws_val = wb_val["LỌC PO"]
        create_date_col = next(
            (
                c
                for c in range(1, ws_val.max_column + 1)
                if isinstance(ws_val.cell(3, c).value, str)
                and ws_val.cell(3, c).value.strip().upper() == "CREATE_DATE"
            ),
            None,
        )
        if create_date_col is None:
            raise ValueError("Could not find 'CREATE_DATE' column in 'LỌC PO' row 3")

        x_col = create_date_col + 3
        left_dates = _resolve_block_dates(ws_val, ws_val, 12, create_date_col - 1, delivery_date.year)
        right_dates = _resolve_block_dates(ws_val, ws_val, x_col + 1, ws_val.max_column, delivery_date.year)

        left_col = next((c for c, dt in left_dates.items() if dt == delivery_date), None)
        right_col = next((c for c, dt in right_dates.items() if dt == delivery_date), None)

        po_row_indices = [
            r
            for r in range(4, ws_val.max_row + 1)
            if ws_val.cell(r, 1).value is not None
            and ws_val.cell(r, 6).value is not None
            and str(ws_val.cell(r, 6).value).strip() != ""
        ]

        if left_col is None:
            _assert_not_backdated_before_populated(left_dates, ws_val, delivery_date, po_row_indices)
            base_balance_col = 10
            later_date_populated = False
        else:
            already_populated = any(
                ws_val.cell(r, left_col).value is not None
                or (right_col is not None and ws_val.cell(r, right_col).value is not None)
                for r in po_row_indices
            )
            base_balance_col = (
                _find_prev_populated_balance_col(ws_val, left_col, po_row_indices)
                if already_populated
                else 10
            )
            later_date_populated = any(
                ws_val.cell(r, c).value is not None
                for c in range(left_col + 1, create_date_col)
                for r in po_row_indices
            )

        po_records = [
            {
                "row": r,
                "po_num": str(ws_val.cell(r, 1).value).strip(),
                "item": str(ws_val.cell(r, 6).value).strip(),
                "balance": _to_int(ws_val.cell(r, base_balance_col).value),
            }
            for r in po_row_indices
        ]

        allocations = allocate_fifo_pos(po_records, needed_by_part)

        rem_need = {part: qty for part, qty in needed_by_part.items() if qty > 0}
        detail_rows: list[dict] = []
        for rec in po_records:
            r = rec["row"]
            need = rem_need.get(rec["item"], 0)
            bal = rec["balance"]
            take = min(bal, need) if (need > 0 and bal > 0) else 0
            if take > 0:
                rem_need[rec["item"]] = need - take
                detail_rows.append(
                    {
                        "po_num": rec["po_num"],
                        "part_no": rec["item"],
                        "start_balance": bal,
                        "qty_pcs": take,
                        "end_balance": bal - take,
                    }
                )
            if later_date_populated and right_col is not None:
                prev_shipped = _to_int(ws_val.cell(r, right_col).value)
                if take != prev_shipped:
                    raise ValueError(
                        f"Cannot modify PO quantities for {delivery_date.isoformat()} because a later date "
                        "has already been deducted in PO balance; roll back later dates first."
                    )

        return allocations, detail_rows
    finally:
        wb_val.close()


def preview_fifo_po_workbook(
    po_balance_path: Path,
    delivery_date: date,
    needed_by_part: dict[str, int],
) -> list[PoLineAllocation]:
    allocs, _ = preview_fifo_po_detailed(po_balance_path, delivery_date, needed_by_part)
    return allocs


def _copy_col_style(ws, src_col: int, dst_col: int, max_row: int) -> None:
    src_letter = get_column_letter(src_col)
    dst_letter = get_column_letter(dst_col)
    if src_letter in ws.column_dimensions:
        ws.column_dimensions[dst_letter].width = ws.column_dimensions[src_letter].width
    for r in range(1, max_row + 1):
        sc = ws.cell(r, src_col)
        dc = ws.cell(r, dst_col)
        if sc.has_style:
            dc.font = copy(sc.font)
            dc.fill = copy(sc.fill)
            dc.border = copy(sc.border)
            dc.alignment = copy(sc.alignment)
            dc.number_format = sc.number_format


def update_po_balance_workbook(
    po_balance_path: Path,
    delivery_date: date,
    needed_by_part: dict[str, int],
    backup_dir: Path,
) -> list[PoLineAllocation]:
    if not po_balance_path.is_file():
        raise FileNotFoundError(f"PO balance workbook not found: {po_balance_path}")

    wb = load_workbook_preserving_row_heights(po_balance_path, data_only=False)
    wb_val = openpyxl.load_workbook(po_balance_path, data_only=True)
    try:
        ws = wb["LỌC PO"]
        ws_val = wb_val["LỌC PO"]

        # Find 'CREATE_DATE' anchor column in row 3
        create_date_col: int | None = None
        for c in range(1, ws.max_column + 1):
            val = ws.cell(3, c).value
            if isinstance(val, str) and val.strip().upper() == "CREATE_DATE":
                create_date_col = c
                break
        if create_date_col is None:
            raise ValueError("Could not find 'CREATE_DATE' column in 'LỌC PO' row 3")

        # Helper columns V, W, X sit immediately right of CREATE_DATE
        v_col = create_date_col + 1
        w_col = create_date_col + 2
        x_col = create_date_col + 3

        left_dates = _resolve_block_dates(ws, ws_val, 12, create_date_col - 1, delivery_date.year)
        right_dates = _resolve_block_dates(ws, ws_val, x_col + 1, ws.max_column, delivery_date.year)

        left_col = next((c for c, dt in left_dates.items() if dt == delivery_date), None)
        right_col = next((c for c, dt in right_dates.items() if dt == delivery_date), None)

        # Collect PO data row indices (rows 4.. where col A PO_NUM and col F ITEM are present)
        po_row_indices: list[int] = []
        for r in range(4, ws.max_row + 1):
            po_num = ws_val.cell(r, 1).value
            if po_num is None:
                po_num = ws.cell(r, 1).value
            item = ws_val.cell(r, 6).value
            if item is None:
                item = ws.cell(r, 6).value
            if po_num is not None and item is not None and str(item).strip() != "":
                po_row_indices.append(r)

        last_po_row = po_row_indices[-1] if po_row_indices else 4

        # If target delivery_date column does not exist yet, verify not backdated then create it cleanly
        header_dt = datetime(delivery_date.year, delivery_date.month, delivery_date.day)
        if left_col is None:
            _assert_not_backdated_before_populated(
                left_dates, ws_val, delivery_date, po_row_indices
            )
            insert_at = create_date_col
            ws.insert_cols(insert_at)
            ws_val.insert_cols(insert_at)
            _copy_col_style(ws, insert_at - 1, insert_at, last_po_row)
            ws.cell(3, insert_at).value = header_dt
            left_col = insert_at
            create_date_col += 1
            v_col += 1
            w_col += 1
            x_col += 1
            if right_col is not None:
                right_col += 1
            v_let = get_column_letter(v_col)
            w_let = get_column_letter(w_col)
            for r in po_row_indices:
                ws.cell(r, v_col).value = f"=VLOOKUP(F{r},DO!A:B,2,0)"
                ws.cell(r, w_col).value = f"=SUMIF($F$3:F{r},F{r},$J$3:J{r})"
                ws.cell(r, x_col).value = (
                    f"=IF({w_let}{r}<={v_let}{r},J{r},IF(F{r}=F{r-1},{v_let}{r-1}-{w_let}{r-1},{v_let}{r}))"
                )

        if right_col is None:
            last_right = x_col
            for c in range(x_col + 1, ws.max_column + 1):
                if ws.cell(3, c).value is not None:
                    last_right = c
            right_col = last_right + 1
            _copy_col_style(ws, last_right, right_col, last_po_row)
            ws.cell(3, right_col).value = header_dt

        # Determine whether delivery_date was already deducted (idempotent re-run handling)
        already_populated = any(
            ws_val.cell(r, left_col).value is not None or ws_val.cell(r, right_col).value is not None
            for r in po_row_indices
        )
        if already_populated:
            base_balance_col = _find_prev_populated_balance_col(ws_val, left_col, po_row_indices)
        else:
            base_balance_col = 10  # Col J ('BALANCE_QTY')

        # Build PO row records using starting balance prior to delivery_date
        po_records: list[dict] = []
        for r in po_row_indices:
            po_raw = ws_val.cell(r, 1).value
            if po_raw is None:
                po_raw = ws.cell(r, 1).value
            item_raw = ws_val.cell(r, 6).value
            if item_raw is None:
                item_raw = ws.cell(r, 6).value
            bal_raw = ws_val.cell(r, base_balance_col).value
            if bal_raw is None:
                bal_raw = ws.cell(r, base_balance_col).value
            po_records.append(
                {
                    "row": r,
                    "po_num": str(po_raw).strip(),
                    "item": str(item_raw).strip(),
                    "balance": _to_int(bal_raw),
                }
            )

        # Validate & compute FIFO allocations BEFORE touching disk/backups
        allocations = allocate_fifo_pos(po_records, needed_by_part)

        # Map row index -> shipped qty by walking po_records with exact same FIFO logic
        rem_need = {part: qty for part, qty in needed_by_part.items() if qty > 0}
        shipped_by_row: dict[int, int] = {}
        for rec in po_records:
            part = rec["item"]
            need = rem_need.get(part, 0)
            bal = rec["balance"]
            if need > 0 and bal > 0:
                take = min(bal, need)
                shipped_by_row[rec["row"]] = take
                rem_need[part] = need - take
            else:
                shipped_by_row[rec["row"]] = 0

        # Check if any LATER date column after left_col is already populated
        later_date_populated = any(
            ws_val.cell(r, c).value is not None
            for c in range(left_col + 1, create_date_col)
            for r in po_row_indices
        )
        if later_date_populated:
            for rec in po_records:
                r = rec["row"]
                prev_shipped = _to_int(ws_val.cell(r, right_col).value)
                if shipped_by_row[r] != prev_shipped:
                    raise ValueError(
                        f"Cannot modify PO quantities for {delivery_date.isoformat()} because a later date "
                        "has already been deducted in PO balance; roll back later dates first."
                    )

        # Write shipped quantities and updated balances
        for rec in po_records:
            r = rec["row"]
            shipped = shipped_by_row[r]
            new_bal = rec["balance"] - shipped
            ws.cell(r, right_col).value = shipped if shipped > 0 else None
            ws.cell(r, left_col).value = new_bal
            if not later_date_populated:
                ws.cell(r, 10).value = new_bal

        # Clear temporary helper sheet 'DO' (keep row 1 header)
        if "DO" in wb.sheetnames:
            ws_do = wb["DO"]
            for r in range(2, max(ws_do.max_row, 2) + 1):
                for c in range(1, max(ws_do.max_column, 2) + 1):
                    ws_do.cell(r, c).value = None

        # Always create timestamped backup before saving PO balance workbook
        backup_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup_path = backup_dir / f"{po_balance_path.stem}_backup_{ts}{po_balance_path.suffix}"
        shutil.copy2(po_balance_path, backup_path)

        wb.save(po_balance_path)
        return allocations
    finally:
        wb.close()
        wb_val.close()
