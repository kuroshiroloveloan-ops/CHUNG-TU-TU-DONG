from __future__ import annotations

from collections import defaultdict
import contextlib
from copy import copy
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
import json
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
import uuid
import zipfile
import openpyxl

from tpv_auto.cli import (
    _FORMULA_ERRORS,
    _format_invoice_base_no,
    _verify_post_recalc_workbooks_and_pdf,
    _verify_pre_write_invariants,
)
from tpv_auto.fifo_po import (
    _extract_raw_month_day_year,
    build_declaration_sets,
    preview_fifo_po_detailed,
    update_po_balance_workbook,
)
from tpv_auto.list_chung_tu import (
    MultiTruckValidationError,
    TruckAssignment,
    build_list_chung_tu_workbook,
    infer_list_chung_tu_filename,
    inspect_list_chung_tu_pallets,
    parse_pallet_spec,
    resolve_unique_driver_names,
)
from tpv_auto.models import MasterItem, WarehousePackItem
from tpv_auto.pdf_stamper import recalculate_and_export_pdf, recalculate_workbooks
from tpv_auto.readers import (
    format_day_mon,
    read_hang_xuat_quantities,
    read_master_catalog,
    read_warehouse_packing,
    validate_and_build_packing,
)
from tpv_auto.usd_words import usd_to_say_total
from tpv_auto.workbook_builder import build_all_workbooks
from tpv_auto.xlsx_preserve import load_workbook_preserving_row_heights

def get_seed_bundled_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        meipass_bundled = Path(getattr(sys, "_MEIPASS")) / "assets" / "bundled"
        if meipass_bundled.is_dir():
            return meipass_bundled
    return Path(__file__).resolve().parents[2] / "assets" / "bundled"


def resolve_writable_app_data_dir(
    frozen: bool | None = None,
    exe_path: Path | None = None,
    local_appdata: Path | None = None,
) -> Path:
    is_frozen = bool(getattr(sys, "frozen", False)) if frozen is None else frozen
    if not is_frozen:
        return Path(__file__).resolve().parents[2] / "app_data"

    exe_dir = (exe_path or Path(sys.executable)).resolve().parent
    portable_dir = exe_dir / "app_data"
    try:
        portable_dir.mkdir(parents=True, exist_ok=True)
        probe = portable_dir / f".probe_{uuid.uuid4().hex[:8]}"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink(missing_ok=True)
        return portable_dir
    except OSError:
        base_local = local_appdata or Path(os.environ.get("LOCALAPPDATA", str(Path.home())))
        fallback_dir = base_local / "PIONEER_TPV_Chung_Tu" / "app_data"
        fallback_dir.mkdir(parents=True, exist_ok=True)
        return fallback_dir


DEFAULT_APP_DATA_DIR = resolve_writable_app_data_dir()
DEFAULT_BUNDLED_DIR = (
    (DEFAULT_APP_DATA_DIR / "bundled")
    if getattr(sys, "frozen", False)
    else get_seed_bundled_dir()
)


_SAFE_ID_RE = re.compile(r"^[A-Za-z0-9_\-]+$")


class ScheduleDateNotFoundError(ValueError):
    """Raised when target delivery date is not present in an uploaded multi-day DO schedule (KH.xlsx)."""

    def __init__(self, target: date, available_dates: list[str]) -> None:
        self.target = target
        self.available_dates = available_dates
        avail_str = ", ".join(available_dates) if available_dates else "(không tìm thấy cột ngày)"
        super().__init__(
            f"Ngày giao {target.isoformat()} không có trong file Lịch giao KH. Các ngày có sẵn: {avail_str}"
        )


class MissingTruckInfoError(ValueError):
    """Raised when truck plate / driver text is missing for List chứng từ & BBGN."""

    def __init__(
        self,
        message: str = "Vui lòng nhập thông tin biển số xe và tài xế (VD: 99F-00966     Mr Huy).",
    ) -> None:
        super().__init__(message)


class MissingSourceError(ValueError):
    """Raised when neither a job_id nor an uploaded source workbook is provided."""

    def __init__(
        self,
        message: str = "Vui lòng chọn lô tờ khai đã tạo hoặc tải file Excel nguồn lên.",
    ) -> None:
        super().__init__(message)


class InvalidJobIdError(ValueError):
    """Raised when a job_id fails safe identifier validation."""

    def __init__(self, message: str = "Job ID không hợp lệ.") -> None:
        super().__init__(message)


class JobNotFoundError(FileNotFoundError):
    """Raised when a requested job manifest does not exist on disk."""

    def __init__(self, message: str = "Không tìm thấy lô chứng từ này.") -> None:
        super().__init__(message)


def ensure_bundled_dir(bundled_dir: Path | None = None) -> Path:
    target = bundled_dir or DEFAULT_BUNDLED_DIR
    target.mkdir(parents=True, exist_ok=True)
    seed_dir = get_seed_bundled_dir()
    for fname in ("template_tong_hop.xlsx", "template_hang_xuat.xlsx", "Chữ ký Yokewin.png"):
        dst = target / fname
        src = seed_dir / fname
        if not dst.is_file() and src.is_file():
            shutil.copy2(src, dst)
    return target


def detect_warehouse_delivery_date(xlsm_path: Path) -> date | None:
    wb = openpyxl.load_workbook(xlsm_path, data_only=True)
    try:
        sname = next((s for s in wb.sheetnames if s.strip().lower() == "chi tiết"), wb.sheetnames[0])
        ws = wb[sname]
        for r in (1, 3, 4):
            val = ws.cell(r, 3).value
            if isinstance(val, datetime):
                return val.date()
            if isinstance(val, date):
                return val
    finally:
        wb.close()

    m = re.search(r"(\d{1,2})\.(\d{1,2})", xlsm_path.stem)
    if m:
        day_i, mon_i = int(m.group(1)), int(m.group(2))
        today = date.today()
        yr = today.year + 1 if (today.month == 12 and mon_i == 1) else today.year
        try:
            return date(yr, mon_i, day_i)
        except ValueError:
            return None
    return None


def _scan_kh_schedule_date_columns(ws) -> tuple[int, dict[int, date]]:
    """Find header row (1..5) containing >=2 date cells across columns B.. and resolve year rollover."""
    anchor_year = date.today().year
    for hdr_r in range(1, min(6, ws.max_row + 1)):
        col_dates: dict[int, date] = {}
        running_year: int | None = None
        prev_md: tuple[int, int] | None = None
        for c in range(2, ws.max_column + 1):
            parsed = _extract_raw_month_day_year(ws.cell(hdr_r, c).value)
            if parsed is None:
                continue
            m, d, y = parsed
            if not (1 <= m <= 12 and 1 <= d <= 31):
                continue
            if running_year is None:
                running_year = y if y is not None else anchor_year
            else:
                if y is not None and y > running_year:
                    running_year = y
                elif prev_md is not None and m < prev_md[0]:
                    running_year += 1
            prev_md = (m, d)
            try:
                col_dates[c] = date(running_year, m, d)
            except ValueError:
                continue
        if len(col_dates) >= 2:
            return hdr_r, col_dates
    return 1, {}


def list_schedule_dates(path: Path) -> list[str]:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        if "HÀNG GIAO DO" in wb.sheetnames:
            return []
        ws = wb["Xác nhận 1"] if "Xác nhận 1" in wb.sheetnames else wb[wb.sheetnames[0]]
        _, col_dates = _scan_kh_schedule_date_columns(ws)
        return [dt.isoformat() for _, dt in sorted(col_dates.items())]
    finally:
        wb.close()


def read_schedule_quantities(path: Path, delivery_date: date) -> tuple[dict[str, int], str]:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        if "HÀNG GIAO DO" in wb.sheetnames:
            wb.close()
            return read_hang_xuat_quantities(path), "hang_xuat"

        ws_first = wb["Xác nhận 1"] if "Xác nhận 1" in wb.sheetnames else wb[wb.sheetnames[0]]
        hdr_r, col_dates = _scan_kh_schedule_date_columns(ws_first)
        if not col_dates:
            # Fallback: try daily hang_xuat format on single-sheet workbook
            wb.close()
            return read_hang_xuat_quantities(path), "hang_xuat"

        target_col = next((c for c, dt in col_dates.items() if dt == delivery_date), None)
        if target_col is None:
            avail = [dt.isoformat() for _, dt in sorted(col_dates.items())]
            raise ScheduleDateNotFoundError(delivery_date, avail)

        totals: dict[str, int] = {}
        skip_tokens = {"ITEM", "PART NO", "TOTAL", "TỔNG", "TONG", "SUM"}
        for r in range(hdr_r + 1, ws_first.max_row + 1):
            raw_part = ws_first.cell(r, 1).value
            if raw_part is None:
                continue
            part = str(raw_part).strip()
            if not part or part.upper() in skip_tokens:
                continue
            raw_q = ws_first.cell(r, target_col).value
            if raw_q is None or raw_q == "":
                continue
            qty = int(round(float(str(raw_q).strip().replace(",", ""))))
            if qty > 0:
                totals[part] = totals.get(part, 0) + qty
        return totals, "kh_plan"
    finally:
        wb.close()


def list_catalog_items(bundled_dir: Path | None = None) -> list[dict]:
    bdir = ensure_bundled_dir(bundled_dir)
    cat = read_master_catalog(bdir / "template_tong_hop.xlsx")
    return [
        {
            "part_no": m.part_no,
            "part_name": m.part_name,
            "spec": m.spec,
            "unit_weight_g": str(m.unit_weight_g),
            "unit_price_usd": str(m.unit_price_usd),
            "std_pcs_per_ctn": m.std_pcs_per_ctn,
        }
        for _, m in sorted(cat.items())
    ]


def upsert_catalog_item(item: MasterItem, bundled_dir: Path | None = None) -> dict:
    bdir = ensure_bundled_dir(bundled_dir)
    tpl = bdir / "template_tong_hop.xlsx"
    wb = load_workbook_preserving_row_heights(tpl)
    try:
        ws = wb["Tổng hợp"]
        target_r: int | None = None
        last_used = 2
        for r in range(3, ws.max_row + 1):
            v = ws.cell(r, 1).value
            if v is not None and str(v).strip():
                last_used = r
                if str(v).strip() == item.part_no.strip():
                    target_r = r
                    break
        action = "updated" if target_r is not None else "added"
        if target_r is None:
            target_r = last_used + 1
            for c in range(1, 7):
                sc = ws.cell(last_used, c)
                dc = ws.cell(target_r, c)
                if sc.has_style:
                    dc.font = copy(sc.font)
                    dc.fill = copy(sc.fill)
                    dc.border = copy(sc.border)
                    dc.alignment = copy(sc.alignment)
                    dc.number_format = sc.number_format
        ws.cell(target_r, 1).value = item.part_no.strip()
        ws.cell(target_r, 2).value = item.part_name.strip()
        ws.cell(target_r, 3).value = item.spec.strip()
        ws.cell(target_r, 4).value = float(item.unit_weight_g)
        ws.cell(target_r, 5).value = float(item.unit_price_usd)
        ws.cell(target_r, 6).value = int(item.std_pcs_per_ctn)
        wb.save(tpl)
        return {"action": action, "part_no": item.part_no.strip()}
    finally:
        wb.close()


def import_catalog_xlsx(uploaded_xlsx: Path, bundled_dir: Path | None = None) -> dict:
    bdir = ensure_bundled_dir(bundled_dir)
    incoming = read_master_catalog(uploaded_xlsx)
    if not incoming:
        raise ValueError("Không tìm thấy dữ liệu danh mục trên sheet 'Tổng hợp' của file tải lên.")

    tpl = bdir / "template_tong_hop.xlsx"
    wb = load_workbook_preserving_row_heights(tpl)
    try:
        ws = wb["Tổng hợp"]
        row_by_part: dict[str, int] = {}
        last_used = 2
        for r in range(3, ws.max_row + 1):
            v = ws.cell(r, 1).value
            if v is not None and str(v).strip():
                last_used = r
                row_by_part[str(v).strip()] = r

        added = 0
        updated = 0
        for part_no, item in incoming.items():
            if part_no in row_by_part:
                tr = row_by_part[part_no]
                updated += 1
            else:
                last_used += 1
                tr = last_used
                row_by_part[part_no] = tr
                added += 1
            ws.cell(tr, 1).value = item.part_no
            ws.cell(tr, 2).value = item.part_name
            ws.cell(tr, 3).value = item.spec
            ws.cell(tr, 4).value = float(item.unit_weight_g)
            ws.cell(tr, 5).value = float(item.unit_price_usd)
            ws.cell(tr, 6).value = int(item.std_pcs_per_ctn)
        wb.save(tpl)
        return {"added": added, "updated": updated, "total": len(row_by_part)}
    finally:
        wb.close()


def _write_generated_hang_xuat(
    template_hx: Path,
    out_hx: Path,
    quantities: dict[str, int],
    pack_items: list[WarehousePackItem],
) -> Path:
    shutil.copy2(template_hx, out_hx)
    wb = load_workbook_preserving_row_heights(out_hx)
    try:
        ws = wb["HÀNG GIAO DO"] if "HÀNG GIAO DO" in wb.sheetnames else wb[wb.sheetnames[0]]
        style_snaps = [copy(ws.cell(4, c)) for c in range(1, 6)]
        for r in range(4, max(ws.max_row, 4) + 1):
            for c in range(1, 6):
                ws.cell(r, c).value = None

        # Preserve warehouse packing order first, then any remaining parts sorted
        ordered_parts: list[str] = []
        seen: set[str] = set()
        for p_item in pack_items:
            if p_item.part_no not in seen and p_item.part_no in quantities:
                ordered_parts.append(p_item.part_no)
                seen.add(p_item.part_no)
        for p_no in sorted(quantities):
            if p_no not in seen:
                ordered_parts.append(p_no)

        for idx, part_no in enumerate(ordered_parts):
            r = 4 + idx
            qty = quantities[part_no]
            for c_i in range(1, 6):
                src_s = style_snaps[c_i - 1]
                dc = ws.cell(r, c_i)
                if src_s.has_style:
                    dc.font = copy(src_s.font)
                    dc.fill = copy(src_s.fill)
                    dc.border = copy(src_s.border)
                    dc.alignment = copy(src_s.alignment)
                    dc.number_format = src_s.number_format
            ws.cell(r, 1).value = part_no
            ws.cell(r, 2).value = qty
            ws.cell(r, 3).value = qty
            ws.cell(r, 4).value = f"=C{r}-B{r}"
        wb.save(out_hx)
        return out_hx
    finally:
        wb.close()


def preview_sandbox_job(
    po_balance_path: Path,
    warehouse_path: Path,
    schedule_path: Path | None,
    delivery_date: date,
    doc_date: date | None = None,
    tong_hop_override: Path | None = None,
    bundled_dir: Path | None = None,
) -> dict:
    effective_doc_date = doc_date or date.today()
    bdir = ensure_bundled_dir(bundled_dir)
    catalog_src = tong_hop_override or (bdir / "template_tong_hop.xlsx")

    pack_items = read_warehouse_packing(warehouse_path)
    catalog = read_master_catalog(catalog_src)

    if schedule_path is not None:
        hang_xuat, schedule_kind = read_schedule_quantities(schedule_path, delivery_date)
    else:
        agg: dict[str, int] = defaultdict(int)
        for item in pack_items:
            agg[item.part_no] += item.total_pcs
        hang_xuat = dict(agg)
        schedule_kind = "warehouse_only"

    chi_tiet, pl_lines = validate_and_build_packing(hang_xuat, pack_items, catalog)
    invoice_base_no = _format_invoice_base_no(delivery_date)
    all_allocs, po_detail_rows = preview_fifo_po_detailed(po_balance_path, delivery_date, hang_xuat)
    decl_sets = build_declaration_sets(invoice_base_no, all_allocs, pl_lines, catalog)
    summary_usd, usd_by_set = _verify_pre_write_invariants(
        hang_xuat, pl_lines, all_allocs, decl_sets, catalog
    )
    _ = chi_tiet

    # Build rich tables for UI display
    kho_pcs_by_part: dict[str, int] = defaultdict(int)
    kho_ctns_by_part: dict[str, int] = defaultdict(int)
    for pl in pl_lines:
        kho_pcs_by_part[pl.part_no] += pl.total_pcs
        kho_ctns_by_part[pl.part_no] += pl.ctns

    part_rows = []
    for part_no in sorted(hang_xuat):
        m = catalog[part_no]
        s_pcs = hang_xuat[part_no]
        k_pcs = kho_pcs_by_part[part_no]
        nw = ((Decimal(k_pcs) * m.unit_weight_g) / Decimal(1000)).quantize(Decimal("0.01"))
        est_usd = (Decimal(k_pcs) * m.unit_price_usd).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        part_rows.append(
            {
                "part_no": part_no,
                "part_name": m.part_name,
                "schedule_pcs": s_pcs,
                "warehouse_pcs": k_pcs,
                "diff_pcs": k_pcs - s_pcs,
                "ctns": kho_ctns_by_part[part_no],
                "unit_weight_g": str(m.unit_weight_g),
                "unit_price_usd": str(m.unit_price_usd),
                "nw_kg": str(nw),
                "amount_usd": str(est_usd),
            }
        )

    # Map PO rows with set assignment (-1 / -2 or single)
    detail_by_key = {(d["po_num"], d["part_no"]): d for d in po_detail_rows}
    po_rows = []
    for dset in decl_sets:
        for alloc in dset.po_allocations:
            m = catalog[alloc.part_no]
            base_d = detail_by_key.get((alloc.po_num, alloc.part_no), {})
            line_usd = (m.unit_price_usd * Decimal(alloc.qty_pcs)).quantize(
                Decimal("0.01"), rounding=ROUND_HALF_UP
            )
            po_rows.append(
                {
                    "set_name": dset.invoice_no,
                    "suffix": dset.suffix or "ALL",
                    "po_num": alloc.po_num,
                    "part_no": alloc.part_no,
                    "part_name": m.part_name,
                    "start_balance": base_d.get("start_balance", alloc.qty_pcs),
                    "qty_pcs": alloc.qty_pcs,
                    "end_balance": base_d.get("end_balance", 0),
                    "unit_price_usd": str(m.unit_price_usd),
                    "amount_usd": str(line_usd),
                }
            )

    set_by_lot_prefix = {
        "B": decl_sets[0].invoice_no,
        "V": decl_sets[-1].invoice_no,
    }
    packing_rows = [
        {
            "pallet_no": pl.pallet_no,
            "is_first_in_pallet": pl.is_first_in_pallet,
            "set_name": set_by_lot_prefix.get(pl.lot_no[:1].upper(), invoice_base_no),
            "part_no": pl.part_no,
            "part_name": pl.part_name,
            "lot_no": pl.lot_no,
            "lot_group": "Lô B (-1)" if pl.lot_no.upper().startswith("B") else "Lô V (-2)",
            "ctns": pl.ctns,
            "total_pcs": pl.total_pcs,
            "nw_kg": str(pl.nw_kg.quantize(Decimal("0.01"))),
            "gw_kg": str(pl.gw_kg.quantize(Decimal("0.01"))),
            "remark": pl.remark,
        }
        for pl in pl_lines
    ]

    return {
        "ok": True,
        "schedule_kind": schedule_kind,
        "summary": {
            "delivery_date": delivery_date.isoformat(),
            "doc_date": effective_doc_date.isoformat(),
            "invoice_base_no": invoice_base_no,
            "split_mode": len(decl_sets) > 1,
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
            "say_total_by_set": {k: usd_to_say_total(v) for k, v in usd_by_set.items()},
        },
        "part_rows": part_rows,
        "po_rows": po_rows,
        "packing_rows": packing_rows,
    }


def execute_sandbox_job(
    po_balance_path: Path,
    warehouse_path: Path,
    schedule_path: Path | None,
    delivery_date: date,
    doc_date: date | None = None,
    tong_hop_override: Path | None = None,
    bundled_dir: Path | None = None,
    jobs_root: Path | None = None,
) -> dict:
    effective_doc_date = doc_date or date.today()
    bdir = ensure_bundled_dir(bundled_dir)
    jroot = jobs_root or (DEFAULT_APP_DATA_DIR / "jobs")
    jroot.mkdir(parents=True, exist_ok=True)

    # First run full read-only preview & invariant verification before writing any output
    preview_data = preview_sandbox_job(
        po_balance_path=po_balance_path,
        warehouse_path=warehouse_path,
        schedule_path=schedule_path,
        delivery_date=delivery_date,
        doc_date=effective_doc_date,
        tong_hop_override=tong_hop_override,
        bundled_dir=bdir,
    )

    job_id = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:8]}"
    job_dir = jroot / job_id
    out_dir = job_dir / "outputs"
    out_dir.mkdir(parents=True, exist_ok=True)

    day_mon = format_day_mon(delivery_date)
    invoice_base_no = _format_invoice_base_no(delivery_date)

    # Stage isolated copies inside out_dir (zero mutation of user's uploaded files!)
    po_out = out_dir / f"PO balance - da tru {delivery_date.strftime('%d.%m.%Y')}.xlsx"
    shutil.copy2(po_balance_path, po_out)

    tong_hop_src = tong_hop_override or (bdir / "template_tong_hop.xlsx")
    tong_hop_out = out_dir / f"{day_mon} Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx"
    shutil.copy2(tong_hop_src, tong_hop_out)

    pack_items = read_warehouse_packing(warehouse_path)
    catalog = read_master_catalog(tong_hop_out)
    if schedule_path is not None:
        hang_xuat, schedule_kind = read_schedule_quantities(schedule_path, delivery_date)
    else:
        agg: dict[str, int] = defaultdict(int)
        for item in pack_items:
            agg[item.part_no] += item.total_pcs
        hang_xuat = dict(agg)
        schedule_kind = "warehouse_only"

    hx_out = out_dir / f"PIONEER TPV - hàng xuất {day_mon}.xlsx"
    if schedule_path is not None and schedule_kind == "hang_xuat":
        shutil.copy2(schedule_path, hx_out)
    else:
        _write_generated_hang_xuat(bdir / "template_hang_xuat.xlsx", hx_out, hang_xuat, pack_items)

    chi_tiet, pl_lines = validate_and_build_packing(hang_xuat, pack_items, catalog)
    all_allocs = update_po_balance_workbook(po_out, delivery_date, hang_xuat, job_dir / "_po_backup")
    decl_sets = build_declaration_sets(invoice_base_no, all_allocs, pl_lines, catalog)
    _verify_pre_write_invariants(hang_xuat, pl_lines, all_allocs, decl_sets, catalog)

    wb_paths = build_all_workbooks(
        day_dir=out_dir,
        tong_hop_path=tong_hop_out,
        delivery_date=delivery_date,
        doc_date=effective_doc_date,
        invoice_base_no=invoice_base_no,
        chi_tiet=chi_tiet,
        pl_lines=pl_lines,
        all_allocs=all_allocs,
        decl_sets=decl_sets,
        catalog=catalog,
    )

    pdf_out = out_dir / f"{invoice_base_no}.pdf"
    split_mode = len(decl_sets) > 1
    recalculate_and_export_pdf(
        workbooks_to_recalc=[wb_paths["tong_hop"], wb_paths["bbgn"], wb_paths["xnk"], wb_paths["khach_hang"]],
        bbgn_copy_pair=None,
        khach_hang_xlsx=wb_paths["khach_hang"],
        tpv_root=bdir,
        dau_xlsx=bdir / ".0 Dấu.xlsx",
        pdf_out=pdf_out,
        split_mode=split_mode,
    )

    expected_min_pages = 6 if split_mode else 3
    pdf_pages = _verify_post_recalc_workbooks_and_pdf(
        [wb_paths["tong_hop"], wb_paths["bbgn"], wb_paths["xnk"], wb_paths["khach_hang"]],
        pdf_out,
        expected_min_pages=expected_min_pages,
    )

    ordered_files = [
        ("pdf", "Bản PDF Đóng dấu Yokewin (In gửi KH)", pdf_out),
        ("xnk", "Bộ Tờ khai Hải quan E42 (XNK)", wb_paths["xnk"]),
        ("khach_hang", "Bộ Chứng từ gửi Khách hàng (3 bên)", wb_paths["khach_hang"]),
        ("po_balance", "Sổ Tồn PO đã trừ lùi FIFO", po_out),
        ("tong_hop", "Bảng Tổng hợp & Packing List gốc", wb_paths["tong_hop"]),
        ("bbgn", "List Chứng từ & BBGN Pallet/Thùng nhựa", wb_paths["bbgn"]),
        ("hang_xuat", "Bảng Hàng xuất ngày", hx_out),
    ]

    zip_name = f"{invoice_base_no}_Bo_Chung_Tu.zip"
    zip_path = job_dir / zip_name
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for _, _, fpath in ordered_files:
            zf.write(fpath, arcname=fpath.name)

    files_manifest = [
        {
            "key": key,
            "label": label,
            "filename": fpath.name,
            "size_bytes": fpath.stat().st_size,
        }
        for key, label, fpath in ordered_files
    ]

    result = {
        "ok": True,
        "job_id": job_id,
        "pdf_pages": pdf_pages,
        "zip_filename": zip_name,
        "zip_path": str(zip_path),
        "files": files_manifest,
        **preview_data,
    }
    (job_dir / "manifest.json").write_text(
        json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return result


def _verify_workbook_no_formula_errors(xlsx_path: Path) -> None:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        for sname in wb.sheetnames:
            ws = wb[sname]
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and any(err in v for err in _FORMULA_ERRORS):
                        raise ValueError(
                            f"Lỗi công thức {v!r} trong {xlsx_path.name} [{sname}] R{r}C{c}"
                        )
    finally:
        wb.close()


def _build_staged_job_zip(
    job_dir: Path,
    manifest: dict,
    staging_dir: Path,
    file_overrides: dict[str, Path] | None = None,
) -> tuple[Path, Path]:
    zip_name = Path(manifest["zip_filename"]).name
    zip_path = job_dir / zip_name
    outputs_dir = job_dir / "outputs"
    overrides = file_overrides or {}
    tmp_zip = staging_dir / f".{zip_name}.{uuid.uuid4().hex[:8]}.tmp"
    with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for entry in manifest.get("files", []):
            fname = Path(entry["filename"]).name
            fpath = overrides.get(entry.get("key", "")) or (outputs_dir / fname)
            if not fpath.is_file():
                raise FileNotFoundError(f"Thiếu file khi đóng gói lại ZIP: {fname}")
            zf.write(fpath, arcname=fname)
    return tmp_zip, zip_path


def _normalize_truck_inputs(
    truck_info: str,
    trucks: list[dict] | None,
) -> tuple[str, list[TruckAssignment] | None, int, list[dict]]:
    if not trucks:
        truck_clean = (truck_info or "").strip()
        if not truck_clean:
            raise MissingTruckInfoError()
        drv = resolve_unique_driver_names([truck_clean])[0]
        return (
            truck_clean,
            None,
            1,
            [{"truck_info": truck_clean, "driver_name": drv, "pallets": []}],
        )

    if len(trucks) == 1:
        item = trucks[0] or {}
        t_clean = str(item.get("truck_info") or truck_info or "").strip()
        if not t_clean:
            raise MissingTruckInfoError()
        raw_pals = item.get("pallets")
        has_pals = (
            (isinstance(raw_pals, str) and bool(raw_pals.strip()))
            or (isinstance(raw_pals, (list, tuple)) and len(raw_pals) > 0)
        )
        p_list = parse_pallet_spec(raw_pals) if has_pals else []
        assignments = [TruckAssignment(truck_info=t_clean, pallets=tuple(p_list))] if p_list else None
        drv = resolve_unique_driver_names([t_clean])[0]
        return (
            t_clean,
            assignments,
            1,
            [{"truck_info": t_clean, "driver_name": drv, "pallets": p_list}],
        )

    assignments_out: list[TruckAssignment] = []
    for idx, raw_item in enumerate(trucks, start=1):
        item = raw_item or {}
        t_clean = str(item.get("truck_info") or "").strip()
        if not t_clean:
            raise MissingTruckInfoError(
                f"Vui lòng nhập thông tin biển số xe và tên lái xe cho Xe {idx}."
            )
        raw_pals = item.get("pallets")
        has_pals = (
            (isinstance(raw_pals, str) and bool(raw_pals.strip()))
            or (isinstance(raw_pals, (list, tuple)) and len(raw_pals) > 0)
        )
        if not has_pals:
            raise MultiTruckValidationError(
                f"Vui lòng nhập hoặc chọn số Pallet cho Xe {idx} ({t_clean})."
            )
        try:
            p_list = parse_pallet_spec(raw_pals)
        except MultiTruckValidationError as exc:
            raise MultiTruckValidationError(f"Xe {idx}: {exc}") from exc
        assignments_out.append(TruckAssignment(truck_info=t_clean, pallets=tuple(p_list)))

    drv_names = resolve_unique_driver_names([a.truck_info for a in assignments_out])
    trucks_meta = [
        {
            "truck_info": a.truck_info,
            "driver_name": drv,
            "pallets": list(a.pallets),
        }
        for a, drv in zip(assignments_out, drv_names)
    ]
    truck_summary = f"{len(assignments_out)} xe: " + " · ".join(
        f"{drv} ({len(a.pallets)}P)" for a, drv in zip(assignments_out, drv_names)
    )
    return truck_summary, assignments_out, len(assignments_out), trucks_meta


def inspect_list_chung_tu_source(
    job_id: str | None = None,
    uploaded_xlsx: Path | None = None,
    jobs_root: Path | None = None,
) -> dict:
    jroot = jobs_root or (DEFAULT_APP_DATA_DIR / "jobs")
    if uploaded_xlsx is not None:
        if not uploaded_xlsx.is_file() or uploaded_xlsx.stat().st_size == 0:
            raise MissingSourceError("File Excel nguồn tải lên đang bị rỗng (0 byte).")
        info = inspect_list_chung_tu_pallets(uploaded_xlsx)
        return {"ok": True, "mode": "upload", **info}

    jid = job_id.strip() if job_id else ""
    if not jid:
        raise MissingSourceError()
    if not _SAFE_ID_RE.fullmatch(jid):
        raise InvalidJobIdError()

    job_dir = jroot / jid
    manifest_path = job_dir / "manifest.json"
    if not manifest_path.is_file():
        raise JobNotFoundError()

    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    files_list = manifest.get("files", [])
    outputs_dir = job_dir / "outputs"
    bbgn_entry = next((f for f in files_list if f.get("key") == "bbgn"), None)
    tong_hop_entry = next((f for f in files_list if f.get("key") == "tong_hop"), None)
    if tong_hop_entry is not None and (outputs_dir / Path(tong_hop_entry["filename"]).name).is_file():
        src_path = outputs_dir / Path(tong_hop_entry["filename"]).name
    elif bbgn_entry is not None and (outputs_dir / Path(bbgn_entry["filename"]).name).is_file():
        src_path = outputs_dir / Path(bbgn_entry["filename"]).name
    else:
        raise FileNotFoundError("Không tìm thấy file nguồn Tổng hợp / List chứng từ trong lô này.")

    info = inspect_list_chung_tu_pallets(src_path)
    return {
        "ok": True,
        "mode": "job",
        "job_id": jid,
        **info,
        "saved_truck_info": manifest.get("list_chung_tu_truck_info") or "",
        "saved_truck_count": manifest.get("list_chung_tu_truck_count") or 1,
        "saved_trucks": manifest.get("list_chung_tu_trucks") or [],
    }


def execute_list_chung_tu_task(
    truck_info: str = "",
    job_id: str | None = None,
    uploaded_xlsx: Path | None = None,
    jobs_root: Path | None = None,
    trucks: list[dict] | None = None,
) -> dict:
    truck_summary, assignments, truck_count, trucks_meta = _normalize_truck_inputs(
        truck_info=truck_info,
        trucks=trucks,
    )

    jroot = jobs_root or (DEFAULT_APP_DATA_DIR / "jobs")
    jroot.mkdir(parents=True, exist_ok=True)

    if uploaded_xlsx is not None:
        if not uploaded_xlsx.is_file() or uploaded_xlsx.stat().st_size == 0:
            raise MissingSourceError("File Excel nguồn tải lên đang bị rỗng (0 byte).")

        task_id = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:8]}"
        task_dir = jroot / "_list_ct" / task_id
        task_dir.mkdir(parents=True, exist_ok=True)
        try:
            out_name = infer_list_chung_tu_filename(uploaded_xlsx)
            out_xlsx = task_dir / out_name
            build_list_chung_tu_workbook(
                uploaded_xlsx,
                out_xlsx,
                truck_info=truck_summary if truck_count == 1 else "",
                truck_assignments=assignments,
            )
            recalculate_workbooks([out_xlsx])
            _verify_workbook_no_formula_errors(out_xlsx)
            size_bytes = out_xlsx.stat().st_size
            meta = {
                "ok": True,
                "mode": "upload",
                "task_id": task_id,
                "filename": out_name,
                "size_bytes": size_bytes,
                "truck_info": truck_summary,
                "truck_count": truck_count,
                "trucks": trucks_meta,
            }
            (task_dir / "meta.json").write_text(
                json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            return {**meta, "output_path": str(out_xlsx)}
        except Exception:
            shutil.rmtree(task_dir, ignore_errors=True)
            raise

    jid = job_id.strip() if job_id else ""
    if not jid:
        raise MissingSourceError()
    if not _SAFE_ID_RE.fullmatch(jid):
        raise InvalidJobIdError()

    job_dir = jroot / jid
    manifest_path = job_dir / "manifest.json"
    if not manifest_path.is_file():
        raise JobNotFoundError()

    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    files_list = manifest.get("files", [])
    outputs_dir = job_dir / "outputs"
    bbgn_entry = next((f for f in files_list if f.get("key") == "bbgn"), None)
    tong_hop_entry = next((f for f in files_list if f.get("key") == "tong_hop"), None)
    if bbgn_entry is None:
        raise ValueError("Lô chứng từ này không có file 'bbgn' trong manifest.")

    bbgn_path = outputs_dir / Path(bbgn_entry["filename"]).name
    if tong_hop_entry is not None and (outputs_dir / Path(tong_hop_entry["filename"]).name).is_file():
        src_path = outputs_dir / Path(tong_hop_entry["filename"]).name
    else:
        src_path = bbgn_path
    if not src_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file nguồn: {src_path.name}")

    with tempfile.TemporaryDirectory(dir=job_dir, prefix="_lct_") as td:
        td_path = Path(td)
        staged_out = td_path / bbgn_path.name
        build_list_chung_tu_workbook(
            src_path,
            staged_out,
            truck_info=truck_summary if truck_count == 1 else "",
            truck_assignments=assignments,
        )
        recalculate_workbooks([staged_out])
        _verify_workbook_no_formula_errors(staged_out)

        new_size = staged_out.stat().st_size
        bbgn_entry["size_bytes"] = new_size
        manifest["truck_info"] = truck_summary
        manifest["list_chung_tu_truck_info"] = truck_summary
        manifest["list_chung_tu_truck_count"] = truck_count
        manifest["list_chung_tu_trucks"] = trucks_meta

        zip_pair: tuple[Path, Path] | None = None
        if manifest.get("zip_filename"):
            zip_pair = _build_staged_job_zip(
                job_dir,
                manifest,
                td_path,
                file_overrides={"bbgn": staged_out},
            )

        tmp_manifest = td_path / "manifest.json"
        tmp_manifest.write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
        )

        bbgn_backup: Path | None = None
        if bbgn_path.is_file():
            bbgn_backup = td_path / ".bbgn.bak"
            shutil.copy2(bbgn_path, bbgn_backup)

        zip_backup: Path | None = None
        if zip_pair is not None and zip_pair[1].is_file():
            zip_backup = td_path / ".zip.bak"
            shutil.copy2(zip_pair[1], zip_backup)

        bbgn_committed = False
        zip_committed = False
        try:
            os.replace(staged_out, bbgn_path)
            bbgn_committed = True
            if zip_pair is not None:
                os.replace(zip_pair[0], zip_pair[1])
                zip_committed = True
            os.replace(tmp_manifest, manifest_path)
        except Exception:
            if zip_committed and zip_pair is not None:
                with contextlib.suppress(OSError):
                    if zip_backup is not None:
                        os.replace(zip_backup, zip_pair[1])
                    else:
                        zip_pair[1].unlink(missing_ok=True)
            if bbgn_committed:
                with contextlib.suppress(OSError):
                    if bbgn_backup is not None:
                        os.replace(bbgn_backup, bbgn_path)
                    else:
                        bbgn_path.unlink(missing_ok=True)
            raise

    return {
        "ok": True,
        "mode": "job",
        "job_id": jid,
        "filename": bbgn_path.name,
        "size_bytes": new_size,
        "truck_info": truck_summary,
        "truck_count": truck_count,
        "trucks": trucks_meta,
        "output_path": str(bbgn_path),
    }
