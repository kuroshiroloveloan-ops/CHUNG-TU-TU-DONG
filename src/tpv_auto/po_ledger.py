from __future__ import annotations

from collections import defaultdict
from copy import copy
from datetime import date, datetime
import json
from pathlib import Path
import shutil
import uuid
import openpyxl
from openpyxl.utils import get_column_letter

from tpv_auto.fifo_po import _extract_raw_month_day_year, _resolve_block_dates, _to_int
from tpv_auto.models import MasterItem
from tpv_auto.xlsx_preserve import load_workbook_preserving_row_heights

ACTIVE_XLSX_NAME = "active_po_balance.xlsx"
META_JSON_NAME = "ledger_meta.json"
MAX_BACKUPS = 30


class LedgerNotInitializedError(ValueError):
    """Raised when an operation requires an active PO ledger that has not been initialized yet."""


def _norm_po_num(raw: object) -> str:
    if raw is None:
        return ""
    s = str(raw).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s


def _atomic_save_wb(wb, target_path: Path) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = target_path.with_name(f".tmp_{uuid.uuid4().hex[:8]}_{target_path.name}")
    try:
        wb.save(tmp)
        tmp.replace(target_path)
    finally:
        tmp.unlink(missing_ok=True)


def get_active_ledger_xlsx(ledger_dir: Path) -> Path:
    p = ledger_dir / ACTIVE_XLSX_NAME
    if not p.is_file():
        raise LedgerNotInitializedError(
            "Sổ Cái Tồn PO chưa được khởi tạo. Vui lòng bấm 'Tải file lên (Sổ gốc)' ở Ô File 1 để nạp bảng tồn PO ban đầu."
        )
    return p


def _load_meta(ledger_dir: Path) -> dict:
    mp = ledger_dir / META_JSON_NAME
    if not mp.is_file():
        return {
            "initialized": False,
            "source_filename": None,
            "updated_at": None,
            "last_action": None,
            "manual_edits": {},
            "po_extra": {},
            "history": [],
        }
    try:
        data = json.loads(mp.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            raise ValueError("Root JSON is not an object")
        return data
    except Exception as exc:
        raise ValueError(f"Tệp metadata Sổ Cái PO bị lỗi định dạng JSON ({mp}): {exc}") from exc


def _save_meta(ledger_dir: Path, meta: dict) -> None:
    ledger_dir.mkdir(parents=True, exist_ok=True)
    meta["updated_at"] = datetime.now().isoformat(timespec="seconds")
    mp = ledger_dir / META_JSON_NAME
    tmp = ledger_dir / f".tmp_{uuid.uuid4().hex[:8]}_{META_JSON_NAME}"
    try:
        tmp.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(mp)
    finally:
        tmp.unlink(missing_ok=True)


def _snapshot_before_mutation(ledger_dir: Path, meta: dict, action_label: str) -> None:
    active_xlsx = ledger_dir / ACTIVE_XLSX_NAME
    if not active_xlsx.is_file():
        return
    bk_dir = ledger_dir / "backups"
    bk_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    xlsx_bk_name = f"po_ledger_{ts}.xlsx"
    meta_bk_name = f"po_ledger_{ts}.json"
    shutil.copy2(active_xlsx, bk_dir / xlsx_bk_name)
    meta_copy = {k: v for k, v in meta.items() if k != "history"}
    (bk_dir / meta_bk_name).write_text(
        json.dumps(meta_copy, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    hist = list(meta.get("history", []))
    hist.append(
        {
            "timestamp": datetime.now().isoformat(timespec="seconds"),
            "action_before": meta.get("last_action") or "Trạng thái trước đó",
            "replaced_by": action_label,
            "xlsx_backup": xlsx_bk_name,
            "meta_backup": meta_bk_name,
        }
    )
    while len(hist) > MAX_BACKUPS:
        oldest = hist.pop(0)
        (bk_dir / oldest["xlsx_backup"]).unlink(missing_ok=True)
        (bk_dir / oldest["meta_backup"]).unlink(missing_ok=True)
    meta["history"] = hist


def _parse_date_value(raw: object) -> datetime | None:
    if isinstance(raw, datetime):
        return raw
    if isinstance(raw, date):
        return datetime(raw.year, raw.month, raw.day)
    if isinstance(raw, str) and raw.strip():
        s = raw.strip()
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y", "%Y.%m.%d"):
            try:
                return datetime.strptime(s[:10], fmt)
            except ValueError:
                continue
    return None


def _format_po_num_cell(po_num_str: str) -> int | str:
    s = _norm_po_num(po_num_str)
    return int(s) if s.isdigit() else s


def _find_create_date_col(ws) -> int:
    for c in range(1, ws.max_column + 1):
        val = ws.cell(3, c).value
        if isinstance(val, str) and val.strip().upper() == "CREATE_DATE":
            return c
    raise ValueError("Không tìm thấy cột 'CREATE_DATE' trên dòng 3 của sheet 'LỌC PO'.")


def _infer_block_anchor_year(ws, start_col: int, end_col_inclusive: int, ref_date: date) -> int:
    for c in range(start_col, end_col_inclusive + 1):
        parsed = _extract_raw_month_day_year(ws.cell(3, c).value)
        if parsed is None:
            continue
        m, _, y = parsed
        if y is not None:
            return y
        if ref_date.month <= 2 and m >= 11:
            return ref_date.year - 1
        return ref_date.year
    return ref_date.year


def _rewrite_helper_formulas(ws, create_date_col: int, po_rows: list[int]) -> None:
    v_col = create_date_col + 1
    w_col = create_date_col + 2
    x_col = create_date_col + 3
    v_let = get_column_letter(v_col)
    w_let = get_column_letter(w_col)
    for r in po_rows:
        ws.cell(r, v_col).value = f"=VLOOKUP(F{r},DO!A:B,2,0)"
        ws.cell(r, w_col).value = f"=SUMIF($F$3:F{r},F{r},$J$3:J{r})"
        ws.cell(r, x_col).value = (
            f"=IF({w_let}{r}<={v_let}{r},J{r},IF(F{r}=F{r-1},{v_let}{r-1}-{w_let}{r-1},{v_let}{r}))"
        )


def _extract_tabular_cu_rows(ws) -> list[dict]:
    """Parse rows from a tabular PO sheet such as 'CU' in PO BALANCE VONMAX."""
    hdr_row: int | None = None
    col_idx: dict[str, int] = {}
    for r in range(1, min(15, ws.max_row + 1)):
        row_map: dict[str, int] = {}
        for c in range(1, min(30, ws.max_column + 1)):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip():
                row_map[v.strip().upper()] = c
        if "PO_NUM" in row_map and "ITEM" in row_map:
            hdr_row = r
            col_idx = row_map
            break
    if hdr_row is None:
        return []

    c_po = col_idx["PO_NUM"]
    c_line = col_idx.get("PO_LINE")
    c_mas = col_idx.get("MAS_LOC")
    c_ven = col_idx.get("VENDOR")
    c_pur = col_idx.get("PUR_LOC")
    c_item = col_idx["ITEM"]
    c_reqd = col_idx.get("REQD_DATE")
    c_ord = col_idx.get("ORD_QTY")
    c_rec = col_idx.get("REC_QTY")
    c_bal = col_idx.get("BALANCE_QTY")
    c_price = col_idx.get("UNIT_PRICE")
    c_status = col_idx.get("STATUS")

    rows: list[dict] = []
    for r in range(hdr_row + 1, ws.max_row + 1):
        raw_po = ws.cell(r, c_po).value
        raw_item = ws.cell(r, c_item).value
        if raw_po is None or raw_item is None:
            continue
        po_num = _norm_po_num(raw_po)
        item = str(raw_item).strip()
        if not po_num or not item or po_num.upper() == "PO_NUM":
            continue
        po_line_raw = ws.cell(r, c_line).value if c_line else "0001"
        po_line = _norm_po_num(po_line_raw or "0001")
        if po_line.isdigit() and len(po_line) < 4:
            po_line = po_line.zfill(4)

        ord_qty = _to_int(ws.cell(r, c_ord).value) if c_ord else 0
        rec_qty = _to_int(ws.cell(r, c_rec).value) if c_rec else 0
        bal_qty = _to_int(ws.cell(r, c_bal).value) if c_bal else max(0, ord_qty - rec_qty)
        status_val = str(ws.cell(r, c_status).value or "").strip().upper() if c_status else ""
        if status_val == "C" or bal_qty < 0:
            bal_qty = 0

        price_val = ws.cell(r, c_price).value if c_price else None
        rows.append(
            {
                "po_num": po_num,
                "po_line": po_line,
                "mas_loc": str(ws.cell(r, c_mas).value or "SP").strip() if c_mas else "SP",
                "vendor": str(ws.cell(r, c_ven).value or "7Z0023").strip() if c_ven else "7Z0023",
                "pur_loc": str(ws.cell(r, c_pur).value or "USD").strip() if c_pur else "USD",
                "item": item,
                "reqd_date": _parse_date_value(ws.cell(r, c_reqd).value) if c_reqd else None,
                "ord_qty": ord_qty if ord_qty > 0 else bal_qty,
                "rec_qty": rec_qty,
                "balance_qty": bal_qty,
                "unit_price": str(price_val) if price_val is not None else None,
            }
        )
    return rows


def _extract_po_vonmax_rows(wb) -> tuple[list[dict], list[str]]:
    """Parse weekly purchase order sheets ('PO', 'PO (2)', ...) in PO VONMAX YYYY.MM.DD.xlsx."""
    rows: list[dict] = []
    intra_skipped: list[str] = []
    seen_po: set[str] = set()
    for sname in wb.sheetnames:
        if "tổng hợp" in sname.strip().lower():
            continue
        ws = wb[sname]
        hdr_r: int | None = None
        c_po: int | None = None
        c_part: int | None = None
        c_qty: int | None = None
        c_price: int | None = None
        c_deliv: int | None = None

        for r in range(1, min(30, ws.max_row + 1)):
            row_po = row_part = row_qty = row_price = row_deliv = None
            for c in range(1, min(20, ws.max_column + 1)):
                v = ws.cell(r, c).value
                if not isinstance(v, str):
                    continue
                low = v.lower().strip()
                if low == "po number" or low.startswith("po number\n") or low == "po_num":
                    row_po = c
                elif low.startswith("part no") or low == "item":
                    row_part = c
                elif low.startswith("quantity") or low.startswith("số lượng"):
                    row_qty = c
                elif "unitprice" in low.replace(" ", "") or "đơn giá" in low:
                    row_price = c
                elif low.startswith("delivery date") or "thời hạn" in low:
                    row_deliv = c
            if row_po and row_part and row_qty:
                hdr_r = r
                c_po, c_part, c_qty, c_price, c_deliv = row_po, row_part, row_qty, row_price, row_deliv
                break

        if hdr_r is None:
            continue

        for r in range(hdr_r + 1, ws.max_row + 1):
            raw_po = ws.cell(r, c_po).value
            raw_part = ws.cell(r, c_part).value
            if raw_po is None or raw_part is None:
                continue
            po_s = _norm_po_num(raw_po)
            part_s = str(raw_part).strip()
            if not po_s or not part_s or not any(ch.isdigit() for ch in po_s):
                continue
            if po_s.upper() in {"PO NUMBER", "TOTAL", "TỔNG"}:
                continue
            qty = _to_int(ws.cell(r, c_qty).value)
            if qty <= 0:
                continue
            if po_s in seen_po:
                intra_skipped.append(po_s)
                continue
            seen_po.add(po_s)
            p_val = ws.cell(r, c_price).value if c_price else None
            d_val = _parse_date_value(ws.cell(r, c_deliv).value) if c_deliv else None
            rows.append(
                {
                    "po_num": po_s,
                    "po_line": "0001",
                    "mas_loc": "SP",
                    "vendor": "7Z0023",
                    "pur_loc": "USD",
                    "item": part_s,
                    "reqd_date": d_val,
                    "ord_qty": qty,
                    "rec_qty": 0,
                    "balance_qty": qty,
                    "unit_price": str(p_val) if p_val is not None else None,
                }
            )
    return rows, intra_skipped


def _build_canonical_loc_po_workbook(cu_rows: list[dict], dst_xlsx: Path) -> dict[str, str]:
    grouped: dict[str, list[dict]] = defaultdict(list)
    for row in cu_rows:
        grouped[row["item"]].append(row)
    ordered_rows: list[dict] = []
    for item_code in sorted(grouped):
        ordered_rows.extend(grouped[item_code])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LỌC PO"

    ws.cell(1, 6).value = "B2: sắp xếp theo mã item từ A-Z"
    ws.cell(1, 9).value = "Note: Kiểm tra trừ lùi trước khi lọc"
    ws.cell(2, 8).value = "Số lượng PO ban đầu"
    ws.cell(2, 9).value = "Số lượng đã giao hàng"
    ws.cell(2, 10).value = "Lượng còn lại hiện tại"
    ws.cell(2, 11).value = "Lượng còn lại gốc"

    headers_r3 = [
        "PO_NUM",
        "PO_LINE",
        "MAS_LOC",
        "VENDOR",
        "PUR_LOC",
        "ITEM",
        "REQD_DATE",
        "ORD_QTY",
        "REC_QTY",
        "BALANCE_QTY",
        "BALANCE_QTY",
        "CREATE_DATE",
        "Vlookup số lượng các mã theo từng invoice",
        "CT cộng dồn PO",
        "Lọc các dòng có giá trị dương",
    ]
    for c_i, h_text in enumerate(headers_r3, start=1):
        ws.cell(3, c_i).value = h_text

    po_extra: dict[str, str] = {}
    po_row_indices: list[int] = []
    for idx, rec in enumerate(ordered_rows):
        r = 4 + idx
        po_row_indices.append(r)
        ws.cell(r, 1).value = _format_po_num_cell(rec["po_num"])
        ws.cell(r, 2).value = rec["po_line"]
        ws.cell(r, 3).value = rec["mas_loc"]
        ws.cell(r, 4).value = rec["vendor"]
        ws.cell(r, 5).value = rec["pur_loc"]
        ws.cell(r, 6).value = rec["item"]
        ws.cell(r, 7).value = rec["reqd_date"]
        if rec["reqd_date"] is not None:
            ws.cell(r, 7).number_format = "yyyy-mm-dd"
        ws.cell(r, 8).value = rec["ord_qty"]
        ws.cell(r, 9).value = rec["rec_qty"]
        ws.cell(r, 10).value = rec["balance_qty"]
        ws.cell(r, 11).value = rec["balance_qty"]
        if rec.get("unit_price"):
            po_extra[rec["po_num"]] = rec["unit_price"]

    _rewrite_helper_formulas(ws, create_date_col=12, po_rows=po_row_indices)

    ws_do = wb.create_sheet("DO")
    ws_do.cell(1, 1).value = "ITEM"
    ws_do.cell(1, 2).value = "QTY"

    _atomic_save_wb(wb, dst_xlsx)
    wb.close()
    return po_extra


def _normalize_loc_po_current_balance_in_place(xlsx_path: Path) -> None:
    wb = load_workbook_preserving_row_heights(xlsx_path, data_only=False)
    wb_val = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        ws = wb["LỌC PO"]
        ws_val = wb_val["LỌC PO"]
        create_col = _find_create_date_col(ws_val)
        po_rows = [
            r
            for r in range(4, ws_val.max_row + 1)
            if (ws_val.cell(r, 1).value is not None or ws.cell(r, 1).value is not None)
            and (ws_val.cell(r, 6).value is not None or ws.cell(r, 6).value is not None)
        ]
        latest_pop_col: int | None = None
        for c in range(create_col - 1, 11, -1):
            if any(ws_val.cell(r, c).value is not None for r in po_rows):
                latest_pop_col = c
                break

        for r in po_rows:
            if latest_pop_col is not None and ws_val.cell(r, latest_pop_col).value is not None:
                cur_bal = _to_int(ws_val.cell(r, latest_pop_col).value)
            elif ws_val.cell(r, 10).value is not None:
                cur_bal = _to_int(ws_val.cell(r, 10).value)
            else:
                cur_bal = _to_int(ws_val.cell(r, 11).value)
            ws.cell(r, 10).value = cur_bal
        _atomic_save_wb(wb, xlsx_path)
    finally:
        wb.close()
        wb_val.close()


def _read_existing_po_nums(active_xlsx: Path) -> set[str]:
    wb = openpyxl.load_workbook(active_xlsx, data_only=True, read_only=True)
    try:
        ws = wb["LỌC PO"]
        out: set[str] = set()
        for r in ws.iter_rows(min_row=4, values_only=True):
            if len(r) >= 6 and r[0] is not None and r[5] is not None and str(r[5]).strip():
                po_s = _norm_po_num(r[0])
                if po_s:
                    out.add(po_s)
        return out
    finally:
        wb.close()


def init_po_ledger(
    uploaded_path: Path,
    ledger_dir: Path,
    source_filename: str | None = None,
) -> dict:
    if not uploaded_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file PO tải lên: {uploaded_path}")

    fname = source_filename or uploaded_path.name
    ledger_dir.mkdir(parents=True, exist_ok=True)
    meta = _load_meta(ledger_dir)

    wb_check = openpyxl.load_workbook(uploaded_path, data_only=True)
    try:
        has_loc_po = "LỌC PO" in wb_check.sheetnames
        cu_rows: list[dict] = []
        if not has_loc_po:
            ws_first = wb_check["CU"] if "CU" in wb_check.sheetnames else wb_check[wb_check.sheetnames[0]]
            cu_rows = _extract_tabular_cu_rows(ws_first)
            if not cu_rows:
                raise ValueError(
                    "File tải lên không đúng định dạng Sổ Tồn PO (cần có sheet 'LỌC PO' hoặc bảng 'CU' có cột PO_NUM & ITEM)."
                )
    finally:
        wb_check.close()

    _snapshot_before_mutation(ledger_dir, meta, f"Nhập sổ gốc mới ({fname})")

    active_xlsx = ledger_dir / ACTIVE_XLSX_NAME
    tmp_xlsx = ledger_dir / f".tmp_{uuid.uuid4().hex[:8]}_{ACTIVE_XLSX_NAME}"
    po_extra: dict[str, str] = {}
    try:
        if has_loc_po:
            shutil.copy2(uploaded_path, tmp_xlsx)
            _normalize_loc_po_current_balance_in_place(tmp_xlsx)
        else:
            po_extra = _build_canonical_loc_po_workbook(cu_rows, tmp_xlsx)
        tmp_xlsx.replace(active_xlsx)
    finally:
        tmp_xlsx.unlink(missing_ok=True)

    meta["initialized"] = True
    meta["source_filename"] = fname
    meta["last_action"] = f"Nhập sổ gốc: {fname}"
    meta["manual_edits"] = {}
    meta["po_extra"] = po_extra
    _save_meta(ledger_dir, meta)
    return get_po_ledger_detail(ledger_dir)


def get_po_ledger_detail(
    ledger_dir: Path,
    catalog: dict[str, MasterItem] | None = None,
) -> dict:
    active_xlsx = ledger_dir / ACTIVE_XLSX_NAME
    meta = _load_meta(ledger_dir)
    if not active_xlsx.is_file():
        return {
            "ok": True,
            "initialized": False,
            "source_filename": None,
            "updated_at": None,
            "last_action": None,
            "can_undo": False,
            "total_po_rows": 0,
            "open_po_rows": 0,
            "total_remaining_pcs": 0,
            "distinct_parts": 0,
            "deducted_dates": [],
            "manual_edit_count": 0,
            "by_part": [],
            "rows": [],
        }

    def _cell_at(row_vals: tuple, col_1based: int) -> object:
        idx = col_1based - 1
        return row_vals[idx] if 0 <= idx < len(row_vals) else None

    wb_val = openpyxl.load_workbook(active_xlsx, data_only=True, read_only=True)
    try:
        ws = wb_val["LỌC PO"]
        sheet_rows = list(ws.iter_rows(min_row=1, values_only=True))
    finally:
        wb_val.close()

    row3 = sheet_rows[2] if len(sheet_rows) >= 3 else ()
    create_col: int | None = None
    for c_idx, val in enumerate(row3, start=1):
        if isinstance(val, str) and val.strip().upper() == "CREATE_DATE":
            create_col = c_idx
            break
    if create_col is None:
        raise ValueError("Không tìm thấy cột 'CREATE_DATE' trên dòng 3 của sheet 'LỌC PO'.")

    x_col = create_col + 3
    max_col_r3 = len(row3)
    today_dt = date.today()
    anchor_yr = today_dt.year
    for c in range(x_col + 1, max_col_r3 + 1):
        parsed = _extract_raw_month_day_year(_cell_at(row3, c))
        if parsed is None:
            continue
        m, _, y = parsed
        if y is not None:
            anchor_yr = y
        elif today_dt.month <= 2 and m >= 11:
            anchor_yr = today_dt.year - 1
        else:
            anchor_yr = today_dt.year
        break

    right_dates: dict[int, date] = {}
    running_year: int | None = None
    prev_md: tuple[int, int] | None = None
    for c in range(x_col + 1, max_col_r3 + 1):
        parsed = _extract_raw_month_day_year(_cell_at(row3, c))
        if parsed is None:
            continue
        m, d, y = parsed
        if running_year is None:
            running_year = y if y is not None else anchor_yr
        else:
            if y is not None and y > running_year:
                running_year = y
            elif prev_md is not None and m < prev_md[0]:
                running_year += 1
        prev_md = (m, d)
        try:
            right_dates[c] = date(running_year, m, d)
        except ValueError:
            continue
    sorted_right = sorted(right_dates.items(), key=lambda kv: kv[0])

    manual_map: dict = meta.get("manual_edits", {})
    po_extra: dict = meta.get("po_extra", {})

    rows: list[dict] = []
    deducted_dates_set: set[str] = set()
    part_agg: dict[str, dict] = {}

    for r in range(4, len(sheet_rows) + 1):
        r_vals = sheet_rows[r - 1]
        raw_po = _cell_at(r_vals, 1)
        raw_item = _cell_at(r_vals, 6)
        if raw_po is None or raw_item is None:
            continue
        po_num = _norm_po_num(raw_po)
        item = str(raw_item).strip()
        if not po_num or not item:
            continue

        po_line = _norm_po_num(_cell_at(r_vals, 2) or "0001")
        if po_line.isdigit() and len(po_line) < 4:
            po_line = po_line.zfill(4)
        reqd_dt = _parse_date_value(_cell_at(r_vals, 7))
        ord_qty = _to_int(_cell_at(r_vals, 8))
        rec_qty = _to_int(_cell_at(r_vals, 9))
        cur_bal = _to_int(_cell_at(r_vals, 10))

        deductions: dict[str, int] = {}
        for c_r, dt_r in sorted_right:
            shipped_q = _to_int(_cell_at(r_vals, c_r))
            if shipped_q > 0:
                iso = dt_r.isoformat()
                deductions[iso] = shipped_q
                deducted_dates_set.add(iso)

        m_key = f"{po_num}|{item}"
        m_info = manual_map.get(m_key, {})
        cat_item = catalog.get(item) if catalog else None
        u_price = po_extra.get(po_num) or (str(cat_item.unit_price_usd) if cat_item else "")

        rows.append(
            {
                "row_index": r,
                "po_num": po_num,
                "po_line": po_line,
                "item": item,
                "part_name": cat_item.part_name if cat_item else "",
                "reqd_date": reqd_dt.date().isoformat() if reqd_dt else None,
                "ord_qty": ord_qty,
                "rec_qty": rec_qty,
                "current_balance": cur_bal,
                "unit_price": u_price,
                "deductions_by_date": deductions,
                "total_deducted_in_app": sum(deductions.values()),
                "manual_delta_pcs": int(m_info.get("delta_pcs", 0)),
                "manual_note": m_info.get("note", ""),
                "is_manual": bool(m_info),
            }
        )

        agg = part_agg.setdefault(
            item,
            {
                "part_no": item,
                "part_name": cat_item.part_name if cat_item else "",
                "total_po_count": 0,
                "open_po_count": 0,
                "remaining_pcs": 0,
            },
        )
        agg["total_po_count"] += 1
        if cur_bal > 0:
            agg["open_po_count"] += 1
            agg["remaining_pcs"] += cur_bal

    return {
        "ok": True,
        "initialized": True,
        "source_filename": meta.get("source_filename"),
        "updated_at": meta.get("updated_at"),
        "last_action": meta.get("last_action"),
        "can_undo": len(meta.get("history", [])) > 0,
        "total_po_rows": len(rows),
        "open_po_rows": sum(1 for x in rows if x["current_balance"] > 0),
        "total_remaining_pcs": sum(x["current_balance"] for x in rows),
        "distinct_parts": len(part_agg),
        "deducted_dates": sorted(deducted_dates_set),
        "manual_edit_count": sum(1 for x in rows if x["is_manual"]),
        "by_part": [part_agg[k] for k in sorted(part_agg)],
        "rows": rows,
    }


def _copy_row_styles(ws, src_row: int, dst_row: int, max_col: int) -> None:
    if src_row < 4 or src_row > ws.max_row:
        return
    for c in range(1, max_col + 1):
        sc = ws.cell(src_row, c)
        dc = ws.cell(dst_row, c)
        if sc.has_style:
            dc.font = copy(sc.font)
            dc.fill = copy(sc.fill)
            dc.border = copy(sc.border)
            dc.alignment = copy(sc.alignment)
            dc.number_format = sc.number_format


def _insert_po_rows_fifo(
    active_xlsx: Path,
    incoming_rows: list[dict],
) -> tuple[list[dict], list[str]]:
    wb = load_workbook_preserving_row_heights(active_xlsx, data_only=False)
    wb_val = openpyxl.load_workbook(active_xlsx, data_only=True)
    try:
        ws = wb["LỌC PO"]
        ws_val = wb_val["LỌC PO"]
        create_col = _find_create_date_col(ws_val)

        po_rows: list[int] = []
        existing_po_nums: set[str] = set()
        for r in range(4, ws_val.max_row + 1):
            raw_po = ws_val.cell(r, 1).value
            if raw_po is None:
                raw_po = ws.cell(r, 1).value
            raw_item = ws_val.cell(r, 6).value
            if raw_item is None:
                raw_item = ws.cell(r, 6).value
            if raw_po is not None and raw_item is not None and str(raw_item).strip():
                po_s = _norm_po_num(raw_po)
                existing_po_nums.add(po_s)
                po_rows.append(r)

        populated_left_cols = [
            c
            for c in range(12, create_col)
            if any(ws_val.cell(r, c).value is not None for r in po_rows)
        ]

        added: list[dict] = []
        skipped: list[str] = []
        to_insert: list[dict] = []
        for rec in incoming_rows:
            po_s = _norm_po_num(rec["po_num"])
            rec = {**rec, "po_num": po_s}
            if po_s in existing_po_nums:
                skipped.append(po_s)
                continue
            existing_po_nums.add(po_s)
            to_insert.append(rec)
            added.append(rec)

        if not to_insert:
            return [], skipped

        max_col = max(ws.max_column, create_col + 3)

        for rec in to_insert:
            target_item = rec["item"].strip()
            last_same_item_row: int | None = None
            first_greater_item_row: int | None = None
            last_any_po_row = 3
            for r in range(4, ws.max_row + 1):
                rp = ws.cell(r, 1).value
                ri = ws.cell(r, 6).value
                if rp is None or ri is None or not str(ri).strip():
                    continue
                last_any_po_row = r
                cur_it = str(ri).strip()
                if cur_it == target_item:
                    last_same_item_row = r
                elif cur_it > target_item and first_greater_item_row is None:
                    first_greater_item_row = r

            if last_same_item_row is not None:
                ins_r = last_same_item_row + 1
            elif first_greater_item_row is not None:
                ins_r = first_greater_item_row
            else:
                ins_r = last_any_po_row + 1

            ws.insert_rows(ins_r, 1)
            style_ref = ins_r - 1 if ins_r > 4 else (ins_r + 1 if ins_r + 1 <= ws.max_row else 4)
            _copy_row_styles(ws, style_ref, ins_r, max_col)

            bal = int(rec["balance_qty"])
            ws.cell(ins_r, 1).value = _format_po_num_cell(rec["po_num"])
            ws.cell(ins_r, 2).value = rec.get("po_line", "0001")
            ws.cell(ins_r, 3).value = rec.get("mas_loc", "SP")
            ws.cell(ins_r, 4).value = rec.get("vendor", "7Z0023")
            ws.cell(ins_r, 5).value = rec.get("pur_loc", "USD")
            ws.cell(ins_r, 6).value = target_item
            ws.cell(ins_r, 7).value = rec.get("reqd_date")
            if rec.get("reqd_date") is not None:
                ws.cell(ins_r, 7).number_format = "yyyy-mm-dd"
            ws.cell(ins_r, 8).value = int(rec.get("ord_qty", bal))
            ws.cell(ins_r, 9).value = int(rec.get("rec_qty", 0))
            ws.cell(ins_r, 10).value = bal
            ws.cell(ins_r, 11).value = bal

            for c in range(12, create_col):
                ws.cell(ins_r, c).value = bal if c in populated_left_cols else None
            for c in range(create_col + 4, max_col + 1):
                ws.cell(ins_r, c).value = None

        all_po_rows = [
            r
            for r in range(4, ws.max_row + 1)
            if ws.cell(r, 1).value is not None and ws.cell(r, 6).value is not None and str(ws.cell(r, 6).value).strip()
        ]
        _rewrite_helper_formulas(ws, create_col, all_po_rows)
        _atomic_save_wb(wb, active_xlsx)
        return added, skipped
    finally:
        wb.close()
        wb_val.close()


def append_new_pos_to_ledger(
    uploaded_path: Path,
    ledger_dir: Path,
    source_filename: str | None = None,
) -> dict:
    active_xlsx = get_active_ledger_xlsx(ledger_dir)
    if not uploaded_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file PO mới: {uploaded_path}")

    fname = source_filename or uploaded_path.name
    intra_skipped: list[str] = []
    wb_in = openpyxl.load_workbook(uploaded_path, data_only=True)
    try:
        incoming, intra_skipped = _extract_po_vonmax_rows(wb_in)
        if not incoming:
            ws_first = wb_in["CU"] if "CU" in wb_in.sheetnames else wb_in[wb_in.sheetnames[0]]
            cu_all = _extract_tabular_cu_rows(ws_first)
            incoming = [r for r in cu_all if r["balance_qty"] > 0]
        if not incoming:
            raise ValueError(
                "Không tìm thấy dữ liệu PO mới hợp lệ (> 0 pcs) trong file tải lên (hỗ trợ mẫu 'PO VONMAX' và bảng 'CU')."
            )
    finally:
        wb_in.close()

    # Pre-check against existing POs so pure duplicate re-uploads do NOT create noop backups!
    existing = _read_existing_po_nums(active_xlsx)
    has_any_new = any(_norm_po_num(rec["po_num"]) not in existing for rec in incoming)
    if not has_any_new:
        ledger_skipped = [_norm_po_num(rec["po_num"]) for rec in incoming]
        return {
            "ok": True,
            "source_filename": fname,
            "added_count": 0,
            "skipped_existing_count": len(ledger_skipped),
            "intra_file_duplicate_count": len(intra_skipped),
            "added_total_pcs": 0,
            "added_po_nums": [],
            "skipped_po_nums": ledger_skipped,
        }

    meta = _load_meta(ledger_dir)
    _snapshot_before_mutation(ledger_dir, meta, f"Cộng dồn PO mới ({fname})")

    added, ledger_skipped = _insert_po_rows_fifo(active_xlsx, incoming)
    po_extra = meta.setdefault("po_extra", {})
    for rec in added:
        if rec.get("unit_price"):
            po_extra[rec["po_num"]] = rec["unit_price"]

    added_pcs = sum(int(x["balance_qty"]) for x in added)
    meta["last_action"] = (
        f"Cộng dồn PO mới từ {fname}: thêm {len(added)} PO (+{added_pcs:,} pcs), bỏ qua {len(ledger_skipped)} PO đã có"
    )
    _save_meta(ledger_dir, meta)

    return {
        "ok": True,
        "source_filename": fname,
        "added_count": len(added),
        "skipped_existing_count": len(ledger_skipped),
        "intra_file_duplicate_count": len(intra_skipped),
        "added_total_pcs": added_pcs,
        "added_po_nums": [x["po_num"] for x in added],
        "skipped_po_nums": ledger_skipped,
    }


def manual_edit_po_balance(
    ledger_dir: Path,
    po_num: str,
    item: str,
    new_balance: int,
    note: str = "",
) -> dict:
    if new_balance < 0:
        raise ValueError("Số lượng tồn PO sửa tay không được nhỏ hơn 0.")
    active_xlsx = get_active_ledger_xlsx(ledger_dir)
    target_po = _norm_po_num(po_num)
    target_item = item.strip()

    wb = load_workbook_preserving_row_heights(active_xlsx, data_only=False)
    wb_val = openpyxl.load_workbook(active_xlsx, data_only=True)
    try:
        ws = wb["LỌC PO"]
        ws_val = wb_val["LỌC PO"]
        create_col = _find_create_date_col(ws_val)

        po_rows: list[int] = []
        matched_row: int | None = None
        for r in range(4, ws_val.max_row + 1):
            rp = ws_val.cell(r, 1).value
            if rp is None:
                rp = ws.cell(r, 1).value
            ri = ws_val.cell(r, 6).value
            if ri is None:
                ri = ws.cell(r, 6).value
            if rp is None or ri is None:
                continue
            po_s = _norm_po_num(rp)
            it_s = str(ri).strip()
            if not po_s or not it_s:
                continue
            po_rows.append(r)
            if po_s == target_po and it_s == target_item and matched_row is None:
                matched_row = r

        if matched_row is None:
            raise ValueError(f"Không tìm thấy dòng PO {target_po} của mã {target_item} trong Sổ Cái.")

        old_balance = _to_int(ws_val.cell(matched_row, 10).value)
        delta = new_balance - old_balance

        meta = _load_meta(ledger_dir)
        _snapshot_before_mutation(
            ledger_dir,
            meta,
            f"Sửa tay PO {target_po} ({target_item}): {old_balance:,} -> {new_balance:,} pcs",
        )

        populated_left_cols = [
            c
            for c in range(12, create_col)
            if any(ws_val.cell(rr, c).value is not None for rr in po_rows)
        ]

        ws.cell(matched_row, 10).value = new_balance
        old_k = _to_int(ws_val.cell(matched_row, 11).value)
        ws.cell(matched_row, 11).value = max(0, old_k + delta)
        for c in populated_left_cols:
            cell_raw = ws_val.cell(matched_row, c).value
            if cell_raw is not None:
                ws.cell(matched_row, c).value = max(0, _to_int(cell_raw) + delta)

        _atomic_save_wb(wb, active_xlsx)
    finally:
        wb.close()
        wb_val.close()

    m_key = f"{target_po}|{target_item}"
    manual_map = meta.setdefault("manual_edits", {})
    prev_entry = manual_map.get(m_key, {})
    cum_delta = int(prev_entry.get("delta_pcs", 0)) + delta
    clean_note = note.strip() or "Sửa tay khớp SL mở tờ khai"
    manual_map[m_key] = {
        "po_num": target_po,
        "item": target_item,
        "old_balance": old_balance,
        "new_balance": new_balance,
        "delta_pcs": cum_delta,
        "note": clean_note,
        "edited_at": datetime.now().isoformat(timespec="seconds"),
    }
    meta["last_action"] = f"Sửa tay PO {target_po} ({target_item}): {old_balance:,} -> {new_balance:,} pcs"
    _save_meta(ledger_dir, meta)

    return {
        "ok": True,
        "po_num": target_po,
        "item": target_item,
        "old_balance": old_balance,
        "new_balance": new_balance,
        "delta_pcs": cum_delta,
        "note": clean_note,
    }


def manual_add_po_row(
    ledger_dir: Path,
    po_num: str,
    item: str,
    balance_pcs: int,
    reqd_date: str | None = None,
    unit_price: str | None = None,
    note: str = "",
) -> dict:
    active_xlsx = get_active_ledger_xlsx(ledger_dir)
    clean_po = _norm_po_num(po_num)
    clean_item = item.strip()
    if not clean_po or not clean_item:
        raise ValueError("Số PO và Mã hàng (Part No) là bắt buộc.")
    if balance_pcs <= 0:
        raise ValueError("Số lượng tồn PO thêm mới phải lớn hơn 0.")

    parsed_reqd: datetime | None = None
    if reqd_date and reqd_date.strip():
        parsed_reqd = _parse_date_value(reqd_date)
        if parsed_reqd is None:
            raise ValueError(f"Định dạng ngày hạn giao không hợp lệ: {reqd_date}")

    # Validate non-existence BEFORE snapshotting so errors never leave orphan backup files!
    existing = _read_existing_po_nums(active_xlsx)
    if clean_po in existing:
        raise ValueError(f"Số PO {clean_po} đã tồn tại trong Sổ Cái; hãy bấm 'Sửa tồn' trực tiếp trên dòng PO đó.")

    meta = _load_meta(ledger_dir)
    _snapshot_before_mutation(
        ledger_dir,
        meta,
        f"Thêm PO thủ công {clean_po} ({clean_item}, +{balance_pcs:,} pcs)",
    )

    rec = {
        "po_num": clean_po,
        "po_line": "0001",
        "mas_loc": "SP",
        "vendor": "7Z0023",
        "pur_loc": "USD",
        "item": clean_item,
        "reqd_date": parsed_reqd,
        "ord_qty": int(balance_pcs),
        "rec_qty": 0,
        "balance_qty": int(balance_pcs),
        "unit_price": unit_price.strip() if unit_price else None,
    }
    added, skipped = _insert_po_rows_fifo(active_xlsx, [rec])
    if skipped or not added:
        raise ValueError(f"Số PO {clean_po} đã tồn tại trong Sổ Cái.")

    clean_note = note.strip() or "Thêm PO thủ công"
    m_key = f"{clean_po}|{clean_item}"
    meta.setdefault("manual_edits", {})[m_key] = {
        "po_num": clean_po,
        "item": clean_item,
        "old_balance": 0,
        "new_balance": int(balance_pcs),
        "delta_pcs": int(balance_pcs),
        "note": clean_note,
        "edited_at": datetime.now().isoformat(timespec="seconds"),
    }
    if unit_price and unit_price.strip():
        meta.setdefault("po_extra", {})[clean_po] = unit_price.strip()
    meta["last_action"] = f"Thêm PO thủ công {clean_po} ({clean_item}: +{balance_pcs:,} pcs)"
    _save_meta(ledger_dir, meta)

    return {
        "ok": True,
        "po_num": clean_po,
        "item": clean_item,
        "balance_pcs": int(balance_pcs),
        "note": clean_note,
    }


def commit_deducted_po_workbook(
    deducted_xlsx: Path,
    ledger_dir: Path,
    delivery_date: date,
    invoice_base_no: str,
    total_pcs: int,
) -> None:
    active_xlsx = get_active_ledger_xlsx(ledger_dir)
    meta = _load_meta(ledger_dir)
    _snapshot_before_mutation(
        ledger_dir,
        meta,
        f"Trừ tồn tờ khai {invoice_base_no} (ngày giao {delivery_date.isoformat()})",
    )
    tmp_dst = ledger_dir / f".commit_{uuid.uuid4().hex[:8]}_{ACTIVE_XLSX_NAME}"
    try:
        shutil.copy2(deducted_xlsx, tmp_dst)
        tmp_dst.replace(active_xlsx)
    finally:
        tmp_dst.unlink(missing_ok=True)
    meta["last_action"] = (
        f"Đã trừ tồn {invoice_base_no} · Ngày giao {delivery_date.isoformat()} ({total_pcs:,} pcs)"
    )
    _save_meta(ledger_dir, meta)


def undo_last_po_ledger_change(ledger_dir: Path) -> dict:
    active_xlsx = get_active_ledger_xlsx(ledger_dir)
    meta = _load_meta(ledger_dir)
    hist = list(meta.get("history", []))
    if not hist:
        raise ValueError("Không có thao tác nào trước đó để hoàn tác.")

    last_snap = hist.pop()
    bk_dir = ledger_dir / "backups"
    xlsx_bk = bk_dir / last_snap["xlsx_backup"]
    meta_bk = bk_dir / last_snap["meta_backup"]
    if not xlsx_bk.is_file():
        raise ValueError("Bản sao lưu hoàn tác không còn tồn tại trên đĩa.")

    tmp_restore = ledger_dir / f".undo_{uuid.uuid4().hex[:8]}_{ACTIVE_XLSX_NAME}"
    try:
        shutil.copy2(xlsx_bk, tmp_restore)
        tmp_restore.replace(active_xlsx)
    finally:
        tmp_restore.unlink(missing_ok=True)

    restored_meta = (
        json.loads(meta_bk.read_text(encoding="utf-8"))
        if meta_bk.is_file()
        else meta
    )
    restored_meta["history"] = hist
    restored_meta["last_action"] = f"Đã hoàn tác về trước thao tác: {last_snap.get('replaced_by', '')}"
    _save_meta(ledger_dir, restored_meta)

    xlsx_bk.unlink(missing_ok=True)
    meta_bk.unlink(missing_ok=True)
    return {
        "ok": True,
        "restored_action": restored_meta["last_action"],
        "can_undo": len(hist) > 0,
    }


def _read_customer_po_balances_for_reconcile(uploaded_path: Path, cutoff_date: date) -> dict[str, dict]:
    wb = openpyxl.load_workbook(uploaded_path, data_only=True)
    try:
        if "LỌC PO" in wb.sheetnames:
            ws = wb["LỌC PO"]
            create_col = _find_create_date_col(ws)
            anchor_yr = _infer_block_anchor_year(ws, 12, create_col - 1, cutoff_date)
            left_dates = _resolve_block_dates(ws, ws, 12, create_col - 1, anchor_yr)
            po_rows = [
                r
                for r in range(4, ws.max_row + 1)
                if ws.cell(r, 1).value is not None and ws.cell(r, 6).value is not None
            ]
            match_col = next(
                (
                    c
                    for c, dt in left_dates.items()
                    if dt == cutoff_date and any(ws.cell(r, c).value is not None for r in po_rows)
                ),
                10,
            )
            out: dict[str, dict] = {}
            for r in po_rows:
                po_s = _norm_po_num(ws.cell(r, 1).value)
                it_s = str(ws.cell(r, 6).value).strip()
                out[po_s] = {
                    "po_num": po_s,
                    "item": it_s,
                    "ord_qty": _to_int(ws.cell(r, 8).value),
                    "balance_qty": _to_int(ws.cell(r, match_col).value),
                }
            return out

        ws_cu = wb["CU"] if "CU" in wb.sheetnames else wb[wb.sheetnames[0]]
        cu_rows = _extract_tabular_cu_rows(ws_cu)
        if not cu_rows:
            raise ValueError(
                "Không đọc được bảng tồn PO khách gửi (cần sheet 'CU' có PO_NUM, ITEM, BALANCE_QTY hoặc sheet 'LỌC PO')."
            )
        return {
            rec["po_num"]: {
                "po_num": rec["po_num"],
                "item": rec["item"],
                "ord_qty": rec["ord_qty"],
                "balance_qty": rec["balance_qty"],
            }
            for rec in cu_rows
        }
    finally:
        wb.close()


def reconcile_customer_po_balance(
    uploaded_path: Path,
    ledger_dir: Path,
    cutoff_date: date,
    source_filename: str | None = None,
) -> dict:
    _ = get_active_ledger_xlsx(ledger_dir)
    detail = get_po_ledger_detail(ledger_dir)
    cust_map = _read_customer_po_balances_for_reconcile(uploaded_path, cutoff_date)
    fname = source_filename or uploaded_path.name

    app_seen: set[str] = set()
    rows_out: list[dict] = []
    counts = {
        "MATCH": 0,
        "MISMATCH": 0,
        "ONLY_IN_CUSTOMER": 0,
        "ONLY_IN_APP": 0,
    }

    for r in detail["rows"]:
        po_num = r["po_num"]
        app_seen.add(po_num)
        shipped_after = sum(
            qty
            for d_iso, qty in r["deductions_by_date"].items()
            if date.fromisoformat(d_iso) > cutoff_date
        )
        app_at_cutoff = r["current_balance"] + shipped_after

        if po_num in cust_map:
            cust_bal = cust_map[po_num]["balance_qty"]
            diff = app_at_cutoff - cust_bal
            status = "MATCH" if diff == 0 else "MISMATCH"
        else:
            cust_bal = 0
            diff = app_at_cutoff
            status = "MATCH" if app_at_cutoff == 0 else "ONLY_IN_APP"

        counts[status] += 1
        rows_out.append(
            {
                "status": status,
                "po_num": po_num,
                "item": r["item"],
                "customer_balance": cust_bal,
                "app_balance_at_cutoff": app_at_cutoff,
                "shipped_after_cutoff": shipped_after,
                "app_current_balance": r["current_balance"],
                "diff_pcs": diff,
                "manual_delta_pcs": r["manual_delta_pcs"],
                "manual_note": r["manual_note"],
            }
        )

    for po_num, crec in cust_map.items():
        if po_num in app_seen:
            continue
        cust_bal = crec["balance_qty"]
        if cust_bal <= 0:
            continue
        counts["ONLY_IN_CUSTOMER"] += 1
        rows_out.append(
            {
                "status": "ONLY_IN_CUSTOMER",
                "po_num": po_num,
                "item": crec["item"],
                "customer_balance": cust_bal,
                "app_balance_at_cutoff": 0,
                "shipped_after_cutoff": 0,
                "app_current_balance": 0,
                "diff_pcs": -cust_bal,
                "manual_delta_pcs": 0,
                "manual_note": "",
            }
        )

    priority = {"MISMATCH": 0, "ONLY_IN_CUSTOMER": 1, "ONLY_IN_APP": 2, "MATCH": 3}
    rows_out.sort(key=lambda x: (priority.get(x["status"], 9), x["item"], x["po_num"]))

    return {
        "ok": True,
        "source_filename": fname,
        "cutoff_date": cutoff_date.isoformat(),
        "is_exact_match": counts["MISMATCH"] == 0 and counts["ONLY_IN_CUSTOMER"] == 0,
        "summary": {
            "match_count": counts["MATCH"],
            "mismatch_count": counts["MISMATCH"],
            "only_in_customer_count": counts["ONLY_IN_CUSTOMER"],
            "only_in_app_count": counts["ONLY_IN_APP"],
            "total_compared": len(rows_out),
        },
        "rows": rows_out,
    }
