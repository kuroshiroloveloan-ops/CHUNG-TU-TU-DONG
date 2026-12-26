from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal


@dataclass(frozen=True)
class MasterItem:
    part_no: str
    part_name: str
    spec: str
    unit_weight_g: Decimal
    unit_price_usd: Decimal
    std_pcs_per_ctn: int


@dataclass(frozen=True)
class WarehousePackItem:
    pallet_no: int
    part_no: str
    lot_no: str
    full_boxes: int
    std_pcs_per_box: int
    odd_pcs: int
    odd_boxes: int
    total_boxes: int
    total_pcs: int


@dataclass(frozen=True)
class ChiTietLine:
    part_no: str
    ctns: int
    pcs_per_ctn_override: int | None
    pallet_no: int
    highlight_hex: str | None = None


@dataclass(frozen=True)
class PackingListLine:
    pallet_no: int
    is_first_in_pallet: bool
    part_no: str
    part_name: str
    lot_no: str
    spec: str
    ctns: int
    total_pcs: int
    nw_kg: Decimal
    gw_kg: Decimal
    remark: str
    unit_weight_g: Decimal


@dataclass(frozen=True)
class PoLineAllocation:
    po_num: str
    part_no: str
    qty_pcs: int


@dataclass(frozen=True)
class DeclarationSet:
    suffix: str
    invoice_no: str
    po_allocations: list[PoLineAllocation]
    packing_lines: list[PackingListLine]
