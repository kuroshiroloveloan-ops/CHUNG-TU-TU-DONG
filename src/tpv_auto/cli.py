from __future__ import annotations

import argparse
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
import json
from pathlib import Path
import sys
import openpyxl
import pypdf

from tpv_auto.fifo_po import (
    build_declaration_sets,
    preview_fifo_po_workbook,
    update_po_balance_workbook,
)
from tpv_auto.models import DeclarationSet, MasterItem, PackingListLine, PoLineAllocation
from tpv_auto.pdf_stamper import recalculate_and_export_pdf
from tpv_auto.readers import (
    prepare_daily_filenames,
    read_hang_xuat_quantities,
    read_master_catalog,
    read_warehouse_packing,
    validate_and_build_packing,
)
from tpv_auto.workbook_builder import build_all_workbooks

_FORMULA_ERRORS = ("#REF!", "#N/A", "#VALUE!", "#NAME?", "#DIV/0!", "#SPILL!", "#CALC!", "#NUM!", "Err:")


def _format_invoice_base_no(delivery_date: date) -> str:
    return f"TPV-VM{delivery_date.strftime('%y%m%d')}"


def _verify_pre_write_invariants(
    hang_xuat: dict[str, int],
    pl_lines: list[PackingListLine],
    all_allocs: list[PoLineAllocation],
    decl_sets: list[DeclarationSet],
    catalog: dict[str, MasterItem],
) -> tuple[Decimal, dict[str, Decimal]]:
    hx_pcs = sum(hang_xuat.values())
    pl_pcs = sum(l.total_pcs for l in pl_lines)
    po_pcs = sum(a.qty_pcs for a in all_allocs)
    sets_pcs = sum(sum(a.qty_pcs for a in s.po_allocations) for s in decl_sets)
    if not (hx_pcs == pl_pcs == po_pcs == sets_pcs):
        raise ValueError(
            f"Invariant 1 failed (PCS mismatch): hx={hx_pcs}, pl={pl_pcs}, po={po_pcs}, sets={sets_pcs}"
        )

    total_nw = sum((l.nw_kg for l in pl_lines), Decimal("0"))
    total_gw = sum((l.gw_kg for l in pl_lines), Decimal("0"))
    total_ctns = sum(l.ctns for l in pl_lines)
    total_pallets = len({l.pallet_no for l in pl_lines})
    expected_gw = total_nw + Decimal("0.5") * Decimal(total_ctns) + Decimal("10.5") * Decimal(total_pallets)
    sets_gw = sum((sum((l.gw_kg for l in s.packing_lines), Decimal("0")) for s in decl_sets), Decimal("0"))
    if total_gw != expected_gw or total_gw != sets_gw:
        raise ValueError(
            f"Invariant 2 failed (GW mismatch): pl_gw={total_gw}, expected_gw={expected_gw}, sets_gw={sets_gw}"
        )

    def _usd_sum(allocs: list[PoLineAllocation]) -> Decimal:
        return sum(
            (
                (catalog[a.part_no].unit_price_usd * Decimal(a.qty_pcs)).quantize(
                    Decimal("0.01"), rounding=ROUND_HALF_UP
                )
                for a in allocs
            ),
            Decimal("0.00"),
        )

    summary_usd = _usd_sum(all_allocs)
    usd_by_set = {s.invoice_no: _usd_sum(s.po_allocations) for s in decl_sets}
    sets_usd_total = sum(usd_by_set.values(), Decimal("0.00"))
    mid_splits = max(0, sum(len(s.po_allocations) for s in decl_sets) - len(all_allocs))
    if abs(sets_usd_total - summary_usd) > Decimal("0.01") * Decimal(mid_splits):
        raise ValueError(
            f"Invariant 3 failed (USD mismatch): summary={summary_usd}, sets_sum={sets_usd_total}"
        )

    return summary_usd, usd_by_set


def _verify_post_recalc_workbooks_and_pdf(
    xlsx_paths: list[Path],
    pdf_path: Path,
    expected_min_pages: int,
) -> int:
    for xp in xlsx_paths:
        wb = openpyxl.load_workbook(xp, data_only=True)
        try:
            for sname in wb.sheetnames:
                ws = wb[sname]
                for r in range(1, ws.max_row + 1):
                    for c in range(1, ws.max_column + 1):
                        v = ws.cell(r, c).value
                        if isinstance(v, str) and any(err in v for err in _FORMULA_ERRORS):
                            raise ValueError(
                                f"Invariant 4 failed: formula error {v!r} in {xp.name} [{sname}] R{r}C{c}"
                            )
        finally:
            wb.close()

    if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
        raise ValueError(f"Exported PDF missing or empty: {pdf_path}")
    reader = pypdf.PdfReader(pdf_path)
    num_pages = len(reader.pages)
    if num_pages < expected_min_pages:
        raise ValueError(
            f"Exported PDF {pdf_path.name} has {num_pages} pages, expected at least {expected_min_pages}"
        )
    return num_pages


def run_daily_pipeline(
    delivery_date: date,
    doc_date: date | None = None,
    tpv_root: Path = Path(r"D:\TPV"),
    day_dir_override: Path | None = None,
    po_balance_override: Path | None = None,
    dry_run: bool = False,
) -> dict:
    effective_doc_date = doc_date or date.today()
    day_dir = day_dir_override or (
        tpv_root
        / f"{delivery_date.year:04d}"
        / f"{delivery_date.year:04d}{delivery_date.month:02d}"
        / f"{delivery_date.year:04d}{delivery_date.month:02d}{delivery_date.day:02d}"
    )
    po_balance_path = po_balance_override or (tpv_root / "PO balance 2026.xlsx")
    backup_dir = tpv_root / "PO Balance" / "backups"
    dau_xlsx = tpv_root / ".0 Dấu.xlsx"
    invoice_base_no = _format_invoice_base_no(delivery_date)

    input_paths = prepare_daily_filenames(day_dir, delivery_date, allow_rename=not dry_run)
    hang_xuat = read_hang_xuat_quantities(input_paths["hang_xuat"])
    pack_items = read_warehouse_packing(input_paths["warehouse_xlsm"])
    catalog = read_master_catalog(input_paths["tong_hop"])
    chi_tiet, pl_lines = validate_and_build_packing(hang_xuat, pack_items, catalog)

    # Validate PO allocation, lot prefixes, and all pre-write invariants BEFORE mutating any file on disk
    preview_allocs = preview_fifo_po_workbook(po_balance_path, delivery_date, hang_xuat)
    decl_sets = build_declaration_sets(invoice_base_no, preview_allocs, pl_lines, catalog)
    summary_usd, usd_by_set = _verify_pre_write_invariants(
        hang_xuat, pl_lines, preview_allocs, decl_sets, catalog
    )

    if dry_run:
        return {
            "dry_run": True,
            "delivery_date": delivery_date.isoformat(),
            "doc_date": effective_doc_date.isoformat(),
            "invoice_base_no": invoice_base_no,
            "split_mode": len(decl_sets) > 1,
            "sets": [s.invoice_no for s in decl_sets],
            "total_parts": len(hang_xuat),
            "total_po_lines": len(preview_allocs),
            "total_pcs": sum(hang_xuat.values()),
            "total_ctns": sum(l.ctns for l in pl_lines),
            "total_pallets": len({l.pallet_no for l in pl_lines}),
            "total_nw_kg": str(sum((l.nw_kg for l in pl_lines), Decimal("0")).quantize(Decimal("0.01"))),
            "total_gw_kg": str(sum((l.gw_kg for l in pl_lines), Decimal("0")).quantize(Decimal("0.01"))),
            "total_usd": str(summary_usd),
            "usd_by_set": {k: str(v) for k, v in usd_by_set.items()},
        }

    all_allocs = update_po_balance_workbook(po_balance_path, delivery_date, hang_xuat, backup_dir)
    decl_sets = build_declaration_sets(invoice_base_no, all_allocs, pl_lines, catalog)
    summary_usd, usd_by_set = _verify_pre_write_invariants(
        hang_xuat, pl_lines, all_allocs, decl_sets, catalog
    )

    wb_paths = build_all_workbooks(
        day_dir=day_dir,
        tong_hop_path=input_paths["tong_hop"],
        delivery_date=delivery_date,
        doc_date=effective_doc_date,
        invoice_base_no=invoice_base_no,
        chi_tiet=chi_tiet,
        pl_lines=pl_lines,
        all_allocs=all_allocs,
        decl_sets=decl_sets,
        catalog=catalog,
    )

    pdf_out = day_dir / f"{invoice_base_no}.pdf"
    split_mode = len(decl_sets) > 1
    recalculate_and_export_pdf(
        workbooks_to_recalc=[wb_paths["tong_hop"], wb_paths["bbgn"], wb_paths["xnk"], wb_paths["khach_hang"]],
        bbgn_copy_pair=None,
        khach_hang_xlsx=wb_paths["khach_hang"],
        tpv_root=tpv_root,
        dau_xlsx=dau_xlsx,
        pdf_out=pdf_out,
        split_mode=split_mode,
    )

    expected_min_pages = 6 if split_mode else 3
    pdf_pages = _verify_post_recalc_workbooks_and_pdf(
        [wb_paths["tong_hop"], wb_paths["bbgn"], wb_paths["xnk"], wb_paths["khach_hang"]],
        pdf_out,
        expected_min_pages=expected_min_pages,
    )

    return {
        "dry_run": False,
        "delivery_date": delivery_date.isoformat(),
        "doc_date": effective_doc_date.isoformat(),
        "invoice_base_no": invoice_base_no,
        "split_mode": split_mode,
        "sets": [s.invoice_no for s in decl_sets],
        "total_parts": len(hang_xuat),
        "total_po_lines": len(all_allocs),
        "total_pcs": sum(hang_xuat.values()),
        "total_ctns": sum(l.ctns for l in pl_lines),
        "total_pallets": len({l.pallet_no for l in pl_lines}),
        "total_nw_kg": str(sum((l.nw_kg for l in pl_lines), Decimal("0")).quantize(Decimal("0.01"))),
        "total_gw_kg": str(sum((l.gw_kg for l in pl_lines), Decimal("0")).quantize(Decimal("0.01"))),
        "total_usd": str(summary_usd),
        "usd_by_set": {k: str(v) for k, v in usd_by_set.items()},
        "pdf_pages": pdf_pages,
        "outputs": {
            "tong_hop": str(wb_paths["tong_hop"]),
            "bbgn": str(wb_paths["bbgn"]),
            "xnk": str(wb_paths["xnk"]),
            "khach_hang": str(wb_paths["khach_hang"]),
            "pdf": str(pdf_out),
            "po_balance": str(po_balance_path),
        },
    }


def _parse_iso_date(s: str) -> date:
    return date.fromisoformat(s.strip())


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="tpv_auto",
        description="Generate daily PIONEER TPV customs declaration & customer documents.",
    )
    parser.add_argument("--date", required=True, type=_parse_iso_date, help="Delivery date (YYYY-MM-DD)")
    parser.add_argument(
        "--doc-date",
        default=None,
        type=_parse_iso_date,
        help="Document execution date (YYYY-MM-DD, defaults to today)",
    )
    parser.add_argument(
        "--tpv-root",
        default=Path(r"D:\TPV"),
        type=Path,
        help="Root TPV directory (default: D:\\TPV)",
    )
    parser.add_argument("--work-dir", default=None, type=Path, help="Optional override for daily folder")
    parser.add_argument("--po-balance", default=None, type=Path, help="Optional override for PO balance xlsx")
    parser.add_argument("--dry-run", action="store_true", help="Validate inputs and preview totals without writing")
    args = parser.parse_args(argv)

    summary = run_daily_pipeline(
        delivery_date=args.date,
        doc_date=args.doc_date,
        tpv_root=args.tpv_root,
        day_dir_override=args.work_dir,
        po_balance_override=args.po_balance,
        dry_run=args.dry_run,
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
