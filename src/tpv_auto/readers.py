from __future__ import annotations

from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path
import re
import openpyxl

from tpv_auto.models import (
    ChiTietLine,
    MasterItem,
    PackingListLine,
    WarehousePackItem,
)

_MONTH_ABBR = (
    "Jan",
    "Feb",
    "Mar",
    "Apr",
    "May",
    "Jun",
    "Jul",
    "Aug",
    "Sep",
    "Oct",
    "Nov",
    "Dec",
)


class QuantityMismatchError(ValueError):
    """Raised when PIONEER TPV - hàng xuất quantities differ from warehouse packing."""

    def __init__(self, diffs: dict[str, tuple[int, int, int]]) -> None:
        self.diffs = diffs
        lines = [
            f"{part}: hang_xuat={hx_q}, kho={kho_q}, diff={kho_q - hx_q:+d}"
            for part, (hx_q, kho_q, _) in sorted(diffs.items())
        ]
        super().__init__("Quantity mismatch between hàng xuất and kho:\n" + "\n".join(lines))


class UnknownPartError(KeyError):
    """Raised when a Part No is missing from master catalog sheet 'Tổng hợp'."""


class EmptyHangXuatError(ValueError):
    """Raised when 'PIONEER TPV - hàng xuất' contains zero shipment quantities."""


def format_day_mon(d: date) -> str:
    return f"{d.day:02d}.{_MONTH_ABBR[d.month - 1]}"


def prepare_daily_filenames(
    day_dir: Path,
    delivery_date: date,
    allow_rename: bool = True,
) -> dict[str, Path]:
    if not day_dir.is_dir():
        raise FileNotFoundError(f"Daily shipment directory not found: {day_dir}")

    mon = _MONTH_ABBR[delivery_date.month - 1]
    target_prefix = format_day_mon(delivery_date)
    alt_prefix = f"{delivery_date.day}.{mon}"

    # Rename any unnumbered ".<Mon>" template files in place (unless dry-run / allow_rename=False)
    unnumbered_token = f".{mon}"
    if allow_rename:
        for p in list(day_dir.iterdir()):
            if not p.is_file() or p.name.startswith("~$"):
                continue
            name = p.name
            if name.startswith(unnumbered_token):
                new_path = day_dir / f"{target_prefix}{name[len(unnumbered_token):]}"
                if not new_path.exists():
                    p.rename(new_path)
            elif f" {unnumbered_token}." in name:
                new_name = name.replace(f" {unnumbered_token}.", f" {target_prefix}.")
                new_path = day_dir / new_name
                if not new_path.exists():
                    p.rename(new_path)

    def _find_xlsx(predicate) -> Path:
        matches = [
            p
            for p in day_dir.iterdir()
            if p.is_file()
            and not p.name.startswith("~$")
            and p.suffix.lower() == ".xlsx"
            and predicate(p.name)
        ]
        if not matches:
            raise FileNotFoundError(f"Required Excel file not found in {day_dir}")
        # Prefer exact day prefix match if multiple exist
        for m in matches:
            if target_prefix in m.name or alt_prefix in m.name:
                return m
        return sorted(matches)[0]

    tong_hop = _find_xlsx(lambda n: "tổng hợp chi tiết xuất hàng" in n.lower())
    hang_xuat = _find_xlsx(lambda n: "hàng xuất" in n.lower() and "pioneer tpv" in n.lower())

    bbgh_candidates = [
        p
        for p in day_dir.iterdir()
        if p.is_file()
        and not p.name.startswith("~$")
        and p.suffix.lower() == ".xlsx"
        and "biên bản giao hàng" in p.name.lower()
    ]
    bbgh = bbgh_candidates[0] if bbgh_candidates else day_dir / f"Biên bản giao hàng Vonmax {target_prefix}.xlsx"

    xlsm_candidates = [
        p
        for p in day_dir.iterdir()
        if p.is_file()
        and not p.name.startswith("~$")
        and p.suffix.lower() == ".xlsm"
        and p.name.lower().startswith("tpv")
    ]
    if not xlsm_candidates:
        raise FileNotFoundError(f"Warehouse packing file (tpv *.xlsm) not found in {day_dir}")
    warehouse_xlsm = sorted(xlsm_candidates)[0]

    result = {
        "tong_hop": tong_hop,
        "hang_xuat": hang_xuat,
        "warehouse_xlsm": warehouse_xlsm,
    }
    if bbgh.exists():
        result["bbgh"] = bbgh
    return result


def _to_int(val: object) -> int:
    if val is None or val == "":
        return 0
    if isinstance(val, bool):
        return int(val)
    if isinstance(val, (int, float)):
        return int(round(val))
    s = str(val).strip().replace(",", "")
    if not s:
        return 0
    return int(round(float(s)))


def read_hang_xuat_quantities(path: Path) -> dict[str, int]:
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)
    try:
        sheet_name = "HÀNG GIAO DO" if "HÀNG GIAO DO" in wb_f.sheetnames else wb_f.sheetnames[0]
        ws_f = wb_f[sheet_name]
        ws_v = wb_v[sheet_name]

        totals: dict[str, int] = {}
        for r in range(4, ws_f.max_row + 1):
            raw_part = ws_v.cell(r, 1).value
            if raw_part is None:
                raw_part = ws_f.cell(r, 1).value
            if raw_part is None:
                continue
            part = str(raw_part).strip()
            if not part or part.upper() in {"TOTAL", "TỔNG", "TONG", "PART NO"}:
                continue

            c_formula = ws_f.cell(r, 3).value
            c_cached = ws_v.cell(r, 3).value
            b_val = ws_v.cell(r, 2).value
            if b_val is None:
                b_val = ws_f.cell(r, 2).value

            qty = 0
            if isinstance(c_formula, (int, float)):
                qty = _to_int(c_formula)
            elif isinstance(c_formula, str):
                s_cf = c_formula.strip()
                if re.fullmatch(r"=\s*B\d+\s*", s_cf, flags=re.IGNORECASE):
                    qty = _to_int(b_val if b_val is not None else c_cached)
                elif s_cf.startswith("="):
                    if c_cached is None:
                        raise ValueError(
                            f"Row {r} ({part}) in {path.name} has an uncalculated formula {s_cf!r} "
                            "in column C; open and save the workbook in Excel/WPS first."
                        )
                    qty = _to_int(c_cached)
                elif s_cf:
                    qty = _to_int(s_cf)
            elif c_cached is not None:
                qty = _to_int(c_cached)

            if qty > 0:
                totals[part] = totals.get(part, 0) + qty
        return totals
    finally:
        wb_f.close()
        wb_v.close()


def read_warehouse_packing(xlsm_path: Path) -> list[WarehousePackItem]:
    wb = openpyxl.load_workbook(xlsm_path, data_only=True)
    try:
        sheet_name = next((s for s in wb.sheetnames if s.strip().lower() == "chi tiết"), wb.sheetnames[2])
        ws = wb[sheet_name]

        items: list[WarehousePackItem] = []
        current_pallet: int | None = None

        for r in range(3, ws.max_row + 1):
            raw_part = ws.cell(r, 5).value
            if raw_part is None:
                break
            part_no = str(raw_part).strip()
            if not part_no or part_no == "0":
                break

            raw_pallet = ws.cell(r, 1).value
            if raw_pallet is not None and str(raw_pallet).strip() != "":
                current_pallet = _to_int(raw_pallet)
            if current_pallet is None:
                raise ValueError(f"Missing pallet number on first warehouse row {r} in {xlsm_path}")

            raw_lot = ws.cell(r, 6).value
            lot_no = "" if raw_lot is None else str(raw_lot).strip()
            if not lot_no or lot_no == "0":
                raise ValueError(f"Missing LOTNO on warehouse row {r} ({part_no}) in {xlsm_path}")

            full_boxes = _to_int(ws.cell(r, 7).value)
            std_pcs = _to_int(ws.cell(r, 8).value)
            odd_pcs = _to_int(ws.cell(r, 9).value)
            odd_boxes = 1 if odd_pcs > 0 else _to_int(ws.cell(r, 10).value)
            total_boxes = full_boxes + odd_boxes
            total_pcs = full_boxes * std_pcs + (odd_pcs if odd_boxes > 0 else 0)

            items.append(
                WarehousePackItem(
                    pallet_no=current_pallet,
                    part_no=part_no,
                    lot_no=lot_no,
                    full_boxes=full_boxes,
                    std_pcs_per_box=std_pcs,
                    odd_pcs=odd_pcs,
                    odd_boxes=odd_boxes,
                    total_boxes=total_boxes,
                    total_pcs=total_pcs,
                )
            )
        return items
    finally:
        wb.close()


def read_master_catalog(tong_hop_path: Path) -> dict[str, MasterItem]:
    wb = openpyxl.load_workbook(tong_hop_path, data_only=True, read_only=True)
    try:
        ws = wb["Tổng hợp"]
        catalog: dict[str, MasterItem] = {}
        for row in ws.iter_rows(min_row=3, max_col=6, values_only=True):
            raw_part = row[0] if len(row) > 0 else None
            if raw_part is None:
                continue
            part_no = str(raw_part).strip()
            if not part_no:
                continue
            part_name = str((row[1] if len(row) > 1 else None) or "").strip()
            spec = str((row[2] if len(row) > 2 else None) or "").strip()
            w_val = row[3] if len(row) > 3 else None
            p_val = row[4] if len(row) > 4 else None
            ctn_val = row[5] if len(row) > 5 else None
            if w_val is None or p_val is None or ctn_val is None:
                continue
            catalog[part_no] = MasterItem(
                part_no=part_no,
                part_name=part_name,
                spec=spec,
                unit_weight_g=Decimal(str(w_val)),
                unit_price_usd=Decimal(str(p_val)),
                std_pcs_per_ctn=_to_int(ctn_val),
            )
        return catalog
    finally:
        wb.close()


def validate_and_build_packing(
    hang_xuat: dict[str, int],
    pack_items: list[WarehousePackItem],
    catalog: dict[str, MasterItem],
) -> tuple[list[ChiTietLine], list[PackingListLine]]:
    if not hang_xuat or sum(hang_xuat.values()) <= 0:
        raise EmptyHangXuatError(
            "No shipment quantities found in 'PIONEER TPV - hàng xuất' (sheet 'HÀNG GIAO DO')."
        )
    all_parts = set(hang_xuat.keys()) | {item.part_no for item in pack_items}
    missing = sorted(p for p in all_parts if p not in catalog)
    if missing:
        raise UnknownPartError(f"Part No missing from 'Tổng hợp' catalog: {', '.join(missing)}")

    kho_by_part: dict[str, int] = defaultdict(int)
    resolved_pack: list[WarehousePackItem] = []
    for item in pack_items:
        master = catalog[item.part_no]
        if item.std_pcs_per_box <= 0 and item.full_boxes > 0:
            std = master.std_pcs_per_ctn
            tot_pcs = item.full_boxes * std + (item.odd_pcs if item.odd_boxes > 0 else 0)
            item = WarehousePackItem(
                pallet_no=item.pallet_no,
                part_no=item.part_no,
                lot_no=item.lot_no,
                full_boxes=item.full_boxes,
                std_pcs_per_box=std,
                odd_pcs=item.odd_pcs,
                odd_boxes=item.odd_boxes,
                total_boxes=item.total_boxes,
                total_pcs=tot_pcs,
            )
        resolved_pack.append(item)
        kho_by_part[item.part_no] += item.total_pcs

    diffs: dict[str, tuple[int, int, int]] = {}
    for part in sorted(all_parts):
        hx_q = hang_xuat.get(part, 0)
        kho_q = kho_by_part.get(part, 0)
        if hx_q != kho_q:
            diffs[part] = (hx_q, kho_q, kho_q - hx_q)
    if diffs:
        raise QuantityMismatchError(diffs)

    chi_tiet: list[ChiTietLine] = []
    pl_lines: list[PackingListLine] = []
    seen_pallets: set[int] = set()

    for item in resolved_pack:
        master = catalog[item.part_no]
        std_pcs = master.std_pcs_per_ctn
        if item.std_pcs_per_box and item.std_pcs_per_box != std_pcs:
            std_for_remark = item.std_pcs_per_box
            full_box_override: int | None = item.std_pcs_per_box
        else:
            std_for_remark = std_pcs
            full_box_override = None

        # 3-case expansion into 'Chi tiết hàng XH hàng ngày'
        if item.full_boxes > 0 and item.odd_pcs == 0:
            chi_tiet.append(
                ChiTietLine(
                    part_no=item.part_no,
                    ctns=item.full_boxes,
                    pcs_per_ctn_override=full_box_override,
                    pallet_no=item.pallet_no,
                    highlight_hex=None,
                )
            )
            remark = f"{std_for_remark}PCS/CTN*{item.full_boxes}"
        elif item.full_boxes > 0 and item.odd_pcs > 0:
            chi_tiet.append(
                ChiTietLine(
                    part_no=item.part_no,
                    ctns=item.full_boxes,
                    pcs_per_ctn_override=full_box_override,
                    pallet_no=item.pallet_no,
                    highlight_hex=None,
                )
            )
            chi_tiet.append(
                ChiTietLine(
                    part_no=item.part_no,
                    ctns=1,
                    pcs_per_ctn_override=item.odd_pcs,
                    pallet_no=item.pallet_no,
                    highlight_hex="FFFF00",
                )
            )
            remark = f"{std_for_remark}PCS/CTN*{item.full_boxes}+{item.odd_pcs}PCS/CTN*1"
        elif item.full_boxes == 0 and item.odd_pcs > 0:
            chi_tiet.append(
                ChiTietLine(
                    part_no=item.part_no,
                    ctns=1,
                    pcs_per_ctn_override=item.odd_pcs,
                    pallet_no=item.pallet_no,
                    highlight_hex="92D050",
                )
            )
            remark = f"{item.odd_pcs}PCS/CTN*1"
        else:
            raise ValueError(f"Invalid zero-quantity packing row for {item.part_no} on pallet {item.pallet_no}")

        is_first = item.pallet_no not in seen_pallets
        seen_pallets.add(item.pallet_no)

        nw_kg = (Decimal(item.total_pcs) * master.unit_weight_g) / Decimal(1000)
        box_tare = Decimal("0.5") * Decimal(item.total_boxes)
        pallet_tare = Decimal("10.5") if is_first else Decimal("0")
        gw_kg = nw_kg + box_tare + pallet_tare

        pl_lines.append(
            PackingListLine(
                pallet_no=item.pallet_no,
                is_first_in_pallet=is_first,
                part_no=item.part_no,
                part_name=master.part_name,
                lot_no=item.lot_no,
                spec=master.spec,
                ctns=item.total_boxes,
                total_pcs=item.total_pcs,
                nw_kg=nw_kg,
                gw_kg=gw_kg,
                remark=remark,
                unit_weight_g=master.unit_weight_g,
            )
        )

    return chi_tiet, pl_lines
