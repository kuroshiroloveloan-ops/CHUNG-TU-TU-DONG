from __future__ import annotations

from collections.abc import Callable
from datetime import date
from decimal import Decimal
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import threading
from urllib.parse import quote
import uuid

from fastapi import FastAPI, File, Form, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from starlette.background import BackgroundTask

from tpv_auto import __version__, updater as updater_service

from tpv_auto.fifo_po import InsufficientPoBalanceError
from tpv_auto.file_inspectors import (
    detect_po_cutoff_date,
    inspect_schedule_detail,
    inspect_warehouse_detail,
)
from tpv_auto.list_chung_tu import MultiTruckValidationError
from tpv_auto.models import MasterItem
from tpv_auto.po_ledger import (
    ACTIVE_XLSX_NAME,
    LedgerNotInitializedError,
    append_new_pos_to_ledger,
    commit_deducted_po_workbook,
    get_active_ledger_xlsx,
    get_po_ledger_detail,
    init_po_ledger,
    manual_add_po_row,
    manual_edit_po_balance,
    reconcile_customer_po_balance,
    undo_last_po_ledger_change,
)
from tpv_auto.readers import (
    EmptyHangXuatError,
    QuantityMismatchError,
    UnknownPartError,
    read_master_catalog,
)
from tpv_auto.sandbox_service import (
    DEFAULT_APP_DATA_DIR,
    DEFAULT_BUNDLED_DIR,
    InvalidJobIdError,
    JobNotFoundError,
    MissingSourceError,
    MissingTruckInfoError,
    ScheduleDateNotFoundError,
    ensure_bundled_dir,
    execute_list_chung_tu_task,
    execute_sandbox_job,
    import_catalog_xlsx,
    inspect_list_chung_tu_source,
    list_catalog_items,
    preview_sandbox_job,
    upsert_catalog_item,
)

def _resolve_static_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        cand = Path(getattr(sys, "_MEIPASS")) / "tpv_auto" / "webapp" / "static"
        if cand.is_dir():
            return cand
    return Path(__file__).resolve().parent / "static"


STATIC_DIR = _resolve_static_dir()
_COM_GENERATION_LOCK = threading.RLock()
_SAFE_JOB_ID_RE = re.compile(r"^[A-Za-z0-9_\-]+$")


class CatalogItemPayload(BaseModel):
    part_no: str
    part_name: str
    spec: str = ""
    unit_weight_g: str
    unit_price_usd: str
    std_pcs_per_ctn: int


class ManualEditPoPayload(BaseModel):
    po_num: str
    item: str
    new_balance: int
    note: str = ""


class ManualAddPoPayload(BaseModel):
    po_num: str
    item: str
    balance_pcs: int
    reqd_date: str | None = None
    unit_price: str | None = None
    note: str = ""


def _save_upload(upload: UploadFile | None, dst_dir: Path, fallback_name: str) -> Path | None:
    if upload is None or not upload.filename:
        return None
    safe_name = Path(upload.filename).name or fallback_name
    out = dst_dir / safe_name
    with out.open("wb") as fp:
        shutil.copyfileobj(upload.file, fp)
    if out.stat().st_size == 0:
        out.unlink(missing_ok=True)
        return None
    return out


def _domain_error_response(exc: Exception) -> JSONResponse:
    if isinstance(exc, MissingTruckInfoError):
        return JSONResponse(
            status_code=422,
            content={
                "ok": False,
                "error_code": "MISSING_TRUCK_INFO",
                "message": str(exc),
                "details": {},
            },
        )
    if isinstance(exc, MultiTruckValidationError):
        return JSONResponse(
            status_code=422,
            content={
                "ok": False,
                "error_code": "INVALID_TRUCK_PALLETS",
                "message": str(exc),
                "details": {},
            },
        )
    if isinstance(exc, MissingSourceError):
        return JSONResponse(
            status_code=400,
            content={
                "ok": False,
                "error_code": "MISSING_SOURCE",
                "message": str(exc),
                "details": {},
            },
        )
    if isinstance(exc, InvalidJobIdError):
        return JSONResponse(
            status_code=400,
            content={
                "ok": False,
                "error_code": "INVALID_JOB_ID",
                "message": str(exc),
                "details": {},
            },
        )
    if isinstance(exc, JobNotFoundError):
        return JSONResponse(
            status_code=404,
            content={
                "ok": False,
                "error_code": "JOB_NOT_FOUND",
                "message": str(exc),
                "details": {},
            },
        )
    if isinstance(exc, LedgerNotInitializedError):
        return JSONResponse(
            status_code=400,
            content={
                "ok": False,
                "error_code": "LEDGER_NOT_INITIALIZED",
                "message": str(exc),
                "details": {},
            },
        )
    if isinstance(exc, QuantityMismatchError):
        diffs = [
            {"part_no": part, "schedule_pcs": hx_q, "warehouse_pcs": kho_q, "diff_pcs": diff}
            for part, (hx_q, kho_q, diff) in sorted(exc.diffs.items())
        ]
        return JSONResponse(
            status_code=422,
            content={
                "ok": False,
                "error_code": "QUANTITY_MISMATCH",
                "message": "Số lượng giữa file Lịch giao / Hàng xuất và file Kho đóng gói bị lệch.",
                "details": {"diffs": diffs},
            },
        )
    if isinstance(exc, InsufficientPoBalanceError):
        shortages = [
            {"part_no": part, "needed_pcs": need, "available_pcs": avail, "short_pcs": need - avail}
            for part, (need, avail) in sorted(exc.shortages.items())
        ]
        return JSONResponse(
            status_code=422,
            content={
                "ok": False,
                "error_code": "INSUFFICIENT_PO_BALANCE",
                "message": "Số dư tồn PO không đủ để trừ lùi cho một số mã hàng.",
                "details": {"shortages": shortages},
            },
        )
    if isinstance(exc, UnknownPartError):
        raw_msg = str(exc.args[0]) if exc.args else str(exc)
        missing_parts = [
            p.strip()
            for p in raw_msg.split(":", 1)[-1].split(",")
            if p.strip()
        ]
        return JSONResponse(
            status_code=422,
            content={
                "ok": False,
                "error_code": "UNKNOWN_PART",
                "message": "Có mã hàng mới chưa có đơn giá / trọng lượng trong Danh mục Tổng hợp.",
                "details": {"missing_parts": missing_parts},
            },
        )
    if isinstance(exc, ScheduleDateNotFoundError):
        return JSONResponse(
            status_code=422,
            content={
                "ok": False,
                "error_code": "SCHEDULE_DATE_NOT_FOUND",
                "message": str(exc),
                "details": {
                    "target_date": exc.target.isoformat(),
                    "available_dates": exc.available_dates,
                },
            },
        )
    if isinstance(exc, EmptyHangXuatError):
        return JSONResponse(
            status_code=422,
            content={
                "ok": False,
                "error_code": "EMPTY_SCHEDULE",
                "message": "File Lịch giao / Hàng xuất đang để trống số lượng (bằng 0).",
                "details": {},
            },
        )
    return JSONResponse(
        status_code=422,
        content={
            "ok": False,
            "error_code": "VALIDATION_ERROR",
            "message": str(exc),
            "details": {},
        },
    )


def _decorate_job_urls(job_data: dict) -> dict:
    jid = job_data["job_id"]
    files_out = []
    for f in job_data.get("files", []):
        item = dict(f)
        item["download_url"] = f"/api/jobs/{jid}/files/{f['key']}"
        if f["key"] == "pdf":
            item["inline_url"] = f"/api/jobs/{jid}/files/pdf?inline=1"
        files_out.append(item)
    return {
        **job_data,
        "zip_url": f"/api/jobs/{jid}/zip",
        "pdf_preview_url": f"/api/jobs/{jid}/files/pdf?inline=1",
        "files": files_out,
    }


def _resolve_default_icon_path() -> Path | None:
    candidates: list[Path] = []
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        candidates.append(Path(getattr(sys, "_MEIPASS")) / "assets" / "app_icon.ico")
    candidates.append(Path(__file__).resolve().parents[3] / "assets" / "app_icon.ico")
    return next((p for p in candidates if p.is_file()), None)


def create_app(
    bundled_dir: Path | None = None,
    jobs_root: Path | None = None,
    ledger_dir: Path | None = None,
    app_data_dir: Path | None = None,
    icon_path: Path | None = None,
    restart_callback: Callable[[Path], None] | None = None,
    pick_file_callback: Callable[[str], Path | None] | None = None,
) -> FastAPI:
    adata = app_data_dir or DEFAULT_APP_DATA_DIR
    adata.mkdir(parents=True, exist_ok=True)
    resolved_icon = icon_path or _resolve_default_icon_path()
    bdir = ensure_bundled_dir(bundled_dir or DEFAULT_BUNDLED_DIR)
    jroot = jobs_root or (adata / "jobs")
    jroot.mkdir(parents=True, exist_ok=True)
    ldir = ledger_dir or (adata / "po_ledger")
    ldir.mkdir(parents=True, exist_ok=True)

    _local_files_lock = threading.Lock()
    _registered_local_files: dict[str, Path] = {}

    def _register_picked_file(picked_path: Path) -> dict:
        resolved = picked_path.resolve()
        with _local_files_lock:
            token = next((k for k, v in _registered_local_files.items() if v == resolved), None)
            if token is None:
                token = uuid.uuid4().hex
                _registered_local_files[token] = resolved
        st = resolved.stat()
        return {
            "ok": True,
            "cancelled": False,
            "token": token,
            "name": resolved.name,
            "size": st.st_size,
        }

    def _stage_upload_or_token(
        upload: UploadFile | None,
        token: str | None,
        dst_dir: Path,
        fallback_name: str,
    ) -> tuple[Path | None, str | None, bool]:
        if upload is not None and bool(upload.filename):
            saved = _save_upload(upload, dst_dir, fallback_name)
            return saved, (upload.filename or (saved.name if saved else fallback_name)), True

        tok = (token or "").strip()
        if tok:
            with _local_files_lock:
                src_path = _registered_local_files.get(tok)
            if src_path is None:
                raise MissingSourceError(
                    "Phiên liên kết tệp đã hết hạn hoặc ứng dụng vừa khởi động lại. Vui lòng bấm 'Tải file lên' để chọn lại tệp."
                )
            if not src_path.is_file():
                raise MissingSourceError(
                    f"Không tìm thấy tệp '{src_path.name}' trên ổ đĩa (có thể đã bị đổi tên hoặc di chuyển). Vui lòng chọn lại tệp."
                )
            if src_path.stat().st_size == 0:
                return None, src_path.name, True
            slot_dir = dst_dir / f"tok_{uuid.uuid4().hex[:8]}"
            slot_dir.mkdir(parents=True, exist_ok=True)
            staged = slot_dir / src_path.name
            shutil.copy2(src_path, staged)
            return staged, src_path.name, True

        return None, None, False

    app = FastAPI(
        title="CustomsHub — Hệ Thống Chứng Từ Xuất Hàng",
        version=__version__,
    )
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

    @app.get("/", response_class=HTMLResponse)
    def index() -> HTMLResponse:
        html = (STATIC_DIR / "index.html").read_text(encoding="utf-8")
        return HTMLResponse(content=html)

    _catalog_count_cache: dict[str, object] = {"sig": None, "count": 0}

    def _fast_catalog_count() -> int:
        tpl_path = bdir / "template_tong_hop.xlsx"
        try:
            st = tpl_path.stat()
            sig: tuple[int, int] | None = (st.st_mtime_ns, st.st_size)
        except OSError:
            return len(list_catalog_items(bdir))
        if _catalog_count_cache["sig"] != sig:
            _catalog_count_cache["count"] = len(list_catalog_items(bdir))
            _catalog_count_cache["sig"] = sig
        return int(_catalog_count_cache["count"])

    @app.get("/api/health")
    def health() -> dict:
        return {
            "ok": True,
            "version": updater_service.format_short_version(__version__),
            "frozen": bool(getattr(sys, "frozen", False)),
            "native_file_dialog": pick_file_callback is not None,
            "catalog_count": _fast_catalog_count(),
            "ledger_initialized": (ldir / ACTIVE_XLSX_NAME).is_file(),
            "today": date.today().isoformat(),
        }

    @app.post("/api/desktop/pick-file")
    def desktop_pick_file(slot: str = Form("")) -> JSONResponse:
        if pick_file_callback is None:
            return JSONResponse(
                status_code=404,
                content={
                    "ok": False,
                    "error_code": "NO_NATIVE_DIALOG",
                    "message": "Chế độ trình duyệt không hỗ trợ hộp thoại chọn tệp gốc.",
                },
            )
        chosen = pick_file_callback(slot.strip())
        if chosen is None:
            return JSONResponse(content={"ok": True, "cancelled": True})
        if not chosen.is_file():
            return JSONResponse(
                status_code=400,
                content={
                    "ok": False,
                    "error_code": "MISSING_SOURCE",
                    "message": f"Không tìm thấy tệp đã chọn: {chosen.name}",
                },
            )
        return JSONResponse(content=_register_picked_file(chosen))

    @app.get("/api/app-icon.ico")
    def get_app_icon() -> FileResponse:
        if resolved_icon is None or not resolved_icon.is_file():
            raise HTTPException(status_code=404, detail="Icon not found")
        return FileResponse(path=resolved_icon, media_type="image/x-icon")

    @app.get("/api/updater/check")
    def check_app_update() -> JSONResponse:
        cur_short = updater_service.format_short_version(__version__)
        try:
            latest = updater_service.fetch_latest_github_release()
            has_newer = updater_service.is_newer_version(cur_short, latest["tag_name"])
            return JSONResponse(
                status_code=200,
                content={
                    "ok": True,
                    "current_version": cur_short,
                    "frozen": bool(getattr(sys, "frozen", False)),
                    "update_available": has_newer,
                    "latest": latest,
                },
            )
        except updater_service.UpdaterError as exc:
            return JSONResponse(
                status_code=exc.status_code,
                content={
                    "ok": False,
                    "error_code": exc.error_code,
                    "message": str(exc),
                    "current_version": cur_short,
                },
            )

    @app.post("/api/updater/apply")
    def apply_app_update() -> JSONResponse:
        cur_short = updater_service.format_short_version(__version__)
        if not getattr(sys, "frozen", False):
            return JSONResponse(
                status_code=409,
                content={
                    "ok": False,
                    "error_code": "NOT_FROZEN_EXECUTABLE",
                    "message": "Ứng dụng đang mở từ mã nguồn Python (chế độ phát triển) nên không ghi đè file .exe. Hãy chạy từ file CustomsHub-TPV.exe để tự động nâng cấp.",
                    "current_version": cur_short,
                },
            )

        current_exe = Path(sys.executable).resolve()
        try:
            latest = updater_service.fetch_latest_github_release()
            staged_exe = updater_service.download_verified_release_exe(
                latest,
                current_exe.parent,
            )
            updater_service.atomic_swap_running_executable(current_exe, staged_exe)
            if restart_callback is not None:
                restart_callback(current_exe)
            return JSONResponse(
                status_code=200,
                content={
                    "ok": True,
                    "previous_version": cur_short,
                    "updated_to": latest["tag_name"],
                    "restarting": restart_callback is not None,
                    "message": f"Đã nâng cấp thành công lên {latest['tag_name']}! Ứng dụng đang tự khởi động lại...",
                },
            )
        except updater_service.UpdaterError as exc:
            return JSONResponse(
                status_code=exc.status_code,
                content={
                    "ok": False,
                    "error_code": exc.error_code,
                    "message": str(exc),
                    "current_version": cur_short,
                },
            )

    @app.get("/api/catalog")
    def get_catalog() -> dict:
        items = list_catalog_items(bdir)
        return {"ok": True, "count": len(items), "items": items}

    @app.post("/api/catalog/item")
    def save_catalog_item(payload: CatalogItemPayload) -> dict:
        try:
            master = MasterItem(
                part_no=payload.part_no.strip(),
                part_name=payload.part_name.strip(),
                spec=payload.spec.strip(),
                unit_weight_g=Decimal(payload.unit_weight_g.strip()),
                unit_price_usd=Decimal(payload.unit_price_usd.strip()),
                std_pcs_per_ctn=int(payload.std_pcs_per_ctn),
            )
            if not master.part_no or not master.part_name or master.std_pcs_per_ctn <= 0:
                raise ValueError("Mã hàng, Tên hàng và PCS/Thùng (>0) là bắt buộc.")
        except Exception as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from exc
        res = upsert_catalog_item(master, bdir)
        _catalog_count_cache["sig"] = None
        return {"ok": True, **res}

    @app.post("/api/catalog/import")
    def import_catalog(
        file: UploadFile | None = File(None),
        file_token: str | None = Form(None),
    ) -> dict:
        with tempfile.TemporaryDirectory(prefix="tpv_cat_") as td:
            try:
                saved, _, _ = _stage_upload_or_token(file, file_token, Path(td), "tong_hop.xlsx")
            except MissingSourceError as exc:
                raise HTTPException(status_code=400, detail=str(exc)) from exc
            if saved is None:
                raise HTTPException(status_code=400, detail="Chưa chọn file Tổng hợp (.xlsx).")
            try:
                stats = import_catalog_xlsx(saved, bdir)
            except Exception as exc:
                raise HTTPException(status_code=422, detail=str(exc)) from exc
            _catalog_count_cache["sig"] = None
            return {"ok": True, **stats}

    # --- Persistent Master PO Ledger Endpoints ---
    @app.get("/api/po-ledger")
    def get_po_ledger() -> dict:
        catalog = read_master_catalog(bdir / "template_tong_hop.xlsx")
        with _COM_GENERATION_LOCK:
            return get_po_ledger_detail(ldir, catalog=catalog)

    @app.post("/api/po-ledger/init")
    def po_ledger_init(
        file: UploadFile | None = File(None),
        file_token: str | None = Form(None),
    ) -> JSONResponse:
        with tempfile.TemporaryDirectory(prefix="tpv_po_init_") as td:
            try:
                saved, src_name, _ = _stage_upload_or_token(file, file_token, Path(td), "po_balance.xlsx")
                if saved is None:
                    return JSONResponse(
                        status_code=400,
                        content={"ok": False, "error_code": "MISSING_FILE", "message": "Chưa chọn file Sổ Tồn PO."},
                    )
                with _COM_GENERATION_LOCK:
                    init_po_ledger(saved, ldir, source_filename=src_name or saved.name)
                    catalog = read_master_catalog(bdir / "template_tong_hop.xlsx")
                    return JSONResponse(content=get_po_ledger_detail(ldir, catalog=catalog))
            except Exception as exc:
                return _domain_error_response(exc)

    @app.post("/api/po-ledger/append-new")
    def po_ledger_append_new(
        file: UploadFile | None = File(None),
        file_token: str | None = Form(None),
    ) -> JSONResponse:
        with tempfile.TemporaryDirectory(prefix="tpv_po_app_") as td:
            try:
                saved, src_name, _ = _stage_upload_or_token(file, file_token, Path(td), "new_po.xlsx")
                if saved is None:
                    return JSONResponse(
                        status_code=400,
                        content={"ok": False, "error_code": "MISSING_FILE", "message": "Chưa chọn file PO mới."},
                    )
                with _COM_GENERATION_LOCK:
                    res = append_new_pos_to_ledger(saved, ldir, source_filename=src_name or saved.name)
                return JSONResponse(content=res)
            except Exception as exc:
                return _domain_error_response(exc)

    @app.post("/api/po-ledger/manual-edit")
    def po_ledger_manual_edit(payload: ManualEditPoPayload) -> JSONResponse:
        try:
            with _COM_GENERATION_LOCK:
                res = manual_edit_po_balance(
                    ledger_dir=ldir,
                    po_num=payload.po_num,
                    item=payload.item,
                    new_balance=payload.new_balance,
                    note=payload.note,
                )
            return JSONResponse(content=res)
        except Exception as exc:
            return _domain_error_response(exc)

    @app.post("/api/po-ledger/manual-add")
    def po_ledger_manual_add(payload: ManualAddPoPayload) -> JSONResponse:
        try:
            with _COM_GENERATION_LOCK:
                res = manual_add_po_row(
                    ledger_dir=ldir,
                    po_num=payload.po_num,
                    item=payload.item,
                    balance_pcs=payload.balance_pcs,
                    reqd_date=payload.reqd_date,
                    unit_price=payload.unit_price,
                    note=payload.note,
                )
            return JSONResponse(content=res)
        except Exception as exc:
            return _domain_error_response(exc)

    @app.post("/api/po-ledger/reconcile")
    def po_ledger_reconcile(
        cutoff_date: str | None = Form(None),
        file: UploadFile | None = File(None),
        file_token: str | None = Form(None),
    ) -> JSONResponse:
        with tempfile.TemporaryDirectory(prefix="tpv_po_rec_") as td:
            try:
                saved, src_name, _ = _stage_upload_or_token(
                    file, file_token, Path(td), "customer_po_balance.xlsx"
                )
                if saved is None:
                    return JSONResponse(
                        status_code=400,
                        content={"ok": False, "error_code": "MISSING_FILE", "message": "Chưa chọn file PO balance của khách."},
                    )
                if cutoff_date and cutoff_date.strip():
                    cutoff_dt = date.fromisoformat(cutoff_date.strip())
                else:
                    detected = detect_po_cutoff_date(src_name or saved.name)
                    if detected is None:
                        return JSONResponse(
                            status_code=422,
                            content={
                                "ok": False,
                                "error_code": "MISSING_CUTOFF_DATE",
                                "message": "Không tự nhận diện được ngày chốt từ tên file; vui lòng chọn Ngày khách chốt tồn.",
                                "details": {},
                            },
                        )
                    cutoff_dt = detected
                with _COM_GENERATION_LOCK:
                    res = reconcile_customer_po_balance(
                        uploaded_path=saved,
                        ledger_dir=ldir,
                        cutoff_date=cutoff_dt,
                        source_filename=src_name or saved.name,
                    )
                return JSONResponse(content=res)
            except Exception as exc:
                return _domain_error_response(exc)

    @app.post("/api/po-ledger/undo")
    def po_ledger_undo() -> JSONResponse:
        try:
            with _COM_GENERATION_LOCK:
                res = undo_last_po_ledger_change(ldir)
            return JSONResponse(content=res)
        except Exception as exc:
            return _domain_error_response(exc)

    @app.get("/api/po-ledger/export")
    def po_ledger_export() -> FileResponse:
        try:
            with _COM_GENERATION_LOCK:
                active_xlsx = get_active_ledger_xlsx(ldir)
                fd_tmp = tempfile.NamedTemporaryFile(prefix="tpv_po_exp_", suffix=".xlsx", delete=False)
                tmp_exp = Path(fd_tmp.name)
                fd_tmp.close()
                shutil.copy2(active_xlsx, tmp_exp)
        except LedgerNotInitializedError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        dl_name = f"So_Ton_PO_TPV_{date.today().strftime('%d.%m.%Y')}.xlsx"
        return FileResponse(
            path=tmp_exp,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=dl_name,
            background=BackgroundTask(lambda p=tmp_exp: p.unlink(missing_ok=True)),
        )

    # --- File Inspection & Generation Endpoints ---
    @app.post("/api/inspect-file")
    def inspect_uploaded_file(
        kind: str = Form(...),
        file: UploadFile | None = File(None),
        file_token: str | None = Form(None),
    ) -> JSONResponse:
        with tempfile.TemporaryDirectory(prefix="tpv_insp_") as td:
            try:
                saved, src_name, _ = _stage_upload_or_token(file, file_token, Path(td), "upload.xlsx")
                if saved is None:
                    return JSONResponse(
                        status_code=400, content={"ok": False, "message": "File tải lên trống."}
                    )
                if kind == "warehouse":
                    return JSONResponse(content=inspect_warehouse_detail(saved))
                if kind == "schedule":
                    return JSONResponse(content=inspect_schedule_detail(saved))
                if kind == "po_cutoff":
                    dt = detect_po_cutoff_date(src_name or saved.name)
                    return JSONResponse(
                        content={
                            "ok": True,
                            "kind": "po_cutoff",
                            "detected_cutoff_date": dt.isoformat() if dt else None,
                        }
                    )
                return JSONResponse(content={"ok": True, "kind": kind})
            except Exception as exc:
                return _domain_error_response(exc)

    @app.post("/api/preview")
    def preview_endpoint(
        delivery_date: str = Form(...),
        doc_date: str | None = Form(None),
        po_balance: UploadFile | None = File(None),
        po_balance_token: str | None = Form(None),
        warehouse: UploadFile | None = File(None),
        warehouse_token: str | None = Form(None),
        schedule: UploadFile | None = File(None),
        schedule_token: str | None = Form(None),
        tong_hop: UploadFile | None = File(None),
        tong_hop_token: str | None = Form(None),
    ) -> JSONResponse:
        try:
            deliv_dt = date.fromisoformat(delivery_date.strip())
            doc_dt = date.fromisoformat(doc_date.strip()) if (doc_date and doc_date.strip()) else date.today()
        except ValueError as exc:
            return JSONResponse(
                status_code=422,
                content={
                    "ok": False,
                    "error_code": "INVALID_DATE",
                    "message": f"Định dạng ngày không hợp lệ: {exc}",
                    "details": {},
                },
            )

        with tempfile.TemporaryDirectory(prefix="tpv_prev_") as td:
            tdir = Path(td)
            try:
                po_p, _, explicit_po_sent = _stage_upload_or_token(
                    po_balance, po_balance_token, tdir, "po_balance.xlsx"
                )
                if explicit_po_sent and po_p is None:
                    return JSONResponse(
                        status_code=400,
                        content={
                            "ok": False,
                            "error_code": "EMPTY_PO_FILE",
                            "message": "File Sổ Tồn PO đính kèm đang bị rỗng (0 byte).",
                            "details": {},
                        },
                    )
                wh_p, _, _ = _stage_upload_or_token(warehouse, warehouse_token, tdir, "warehouse.xlsm")
                sc_p, _, _ = _stage_upload_or_token(schedule, schedule_token, tdir, "schedule.xlsx")
                th_p, _, _ = _stage_upload_or_token(
                    tong_hop, tong_hop_token, tdir, "tong_hop_override.xlsx"
                )
                if wh_p is None:
                    return JSONResponse(
                        status_code=400,
                        content={
                            "ok": False,
                            "error_code": "MISSING_FILES",
                            "message": "Vui lòng chọn File 2: Chi tiết đóng gói xuất hàng của Kho.",
                            "details": {},
                        },
                    )
                if po_p is None:
                    with _COM_GENERATION_LOCK:
                        active_xlsx = get_active_ledger_xlsx(ldir)
                        po_p = tdir / "active_po_snapshot.xlsx"
                        shutil.copy2(active_xlsx, po_p)

                res = preview_sandbox_job(
                    po_balance_path=po_p,
                    warehouse_path=wh_p,
                    schedule_path=sc_p,
                    delivery_date=deliv_dt,
                    doc_date=doc_dt,
                    tong_hop_override=th_p,
                    bundled_dir=bdir,
                )
                return JSONResponse(content=res)
            except Exception as exc:
                return _domain_error_response(exc)

    @app.post("/api/generate")
    def generate_endpoint(
        delivery_date: str = Form(...),
        doc_date: str | None = Form(None),
        po_balance: UploadFile | None = File(None),
        po_balance_token: str | None = Form(None),
        warehouse: UploadFile | None = File(None),
        warehouse_token: str | None = Form(None),
        schedule: UploadFile | None = File(None),
        schedule_token: str | None = Form(None),
        tong_hop: UploadFile | None = File(None),
        tong_hop_token: str | None = Form(None),
    ) -> JSONResponse:
        try:
            deliv_dt = date.fromisoformat(delivery_date.strip())
            doc_dt = date.fromisoformat(doc_date.strip()) if (doc_date and doc_date.strip()) else date.today()
        except ValueError as exc:
            return JSONResponse(
                status_code=422,
                content={
                    "ok": False,
                    "error_code": "INVALID_DATE",
                    "message": f"Định dạng ngày không hợp lệ: {exc}",
                    "details": {},
                },
            )

        with tempfile.TemporaryDirectory(prefix="tpv_gen_") as td:
            tdir = Path(td)
            try:
                po_p, _, explicit_po_sent = _stage_upload_or_token(
                    po_balance, po_balance_token, tdir, "po_balance.xlsx"
                )
                if explicit_po_sent and po_p is None:
                    return JSONResponse(
                        status_code=400,
                        content={
                            "ok": False,
                            "error_code": "EMPTY_PO_FILE",
                            "message": "File Sổ Tồn PO đính kèm đang bị rỗng (0 byte).",
                            "details": {},
                        },
                    )
                wh_p, _, _ = _stage_upload_or_token(warehouse, warehouse_token, tdir, "warehouse.xlsm")
                sc_p, _, _ = _stage_upload_or_token(schedule, schedule_token, tdir, "schedule.xlsx")
                th_p, _, _ = _stage_upload_or_token(
                    tong_hop, tong_hop_token, tdir, "tong_hop_override.xlsx"
                )
                if wh_p is None:
                    return JSONResponse(
                        status_code=400,
                        content={
                            "ok": False,
                            "error_code": "MISSING_FILES",
                            "message": "Vui lòng chọn File 2: Chi tiết đóng gói xuất hàng của Kho.",
                            "details": {},
                        },
                    )
                use_active_ledger = po_p is None
                with _COM_GENERATION_LOCK:
                    if use_active_ledger:
                        active_xlsx = get_active_ledger_xlsx(ldir)
                        po_p = tdir / "active_po_snapshot.xlsx"
                        shutil.copy2(active_xlsx, po_p)

                    res = execute_sandbox_job(
                        po_balance_path=po_p,
                        warehouse_path=wh_p,
                        schedule_path=sc_p,
                        delivery_date=deliv_dt,
                        doc_date=doc_dt,
                        tong_hop_override=th_p,
                        bundled_dir=bdir,
                        jobs_root=jroot,
                    )
                    if use_active_ledger:
                        po_entry = next((f for f in res.get("files", []) if f["key"] == "po_balance"), None)
                        if po_entry is not None:
                            deducted_xlsx = jroot / res["job_id"] / "outputs" / po_entry["filename"]
                            commit_deducted_po_workbook(
                                deducted_xlsx=deducted_xlsx,
                                ledger_dir=ldir,
                                delivery_date=deliv_dt,
                                invoice_base_no=res["summary"]["invoice_base_no"],
                                total_pcs=res["summary"]["total_pcs"],
                            )
                return JSONResponse(content=_decorate_job_urls(res))
            except Exception as exc:
                return _domain_error_response(exc)

    @app.post("/api/list-chung-tu/inspect-pallets")
    def inspect_list_chung_tu_pallets_endpoint(
        job_id: str | None = Form(None),
        file: UploadFile | None = File(None),
        file_token: str | None = Form(None),
    ) -> JSONResponse:
        with tempfile.TemporaryDirectory(prefix="tpv_lct_insp_") as td:
            try:
                saved_xlsx, _, explicit_file_sent = _stage_upload_or_token(
                    file, file_token, Path(td), "source.xlsx"
                )
            except Exception as exc:
                return _domain_error_response(exc)
            if explicit_file_sent and saved_xlsx is None:
                return JSONResponse(
                    status_code=400,
                    content={
                        "ok": False,
                        "error_code": "EMPTY_FILE",
                        "message": "File Excel nguồn tải lên đang bị rỗng (0 byte).",
                        "details": {},
                    },
                )
            job_id_clean = job_id.strip() if job_id and job_id.strip() else None
            if saved_xlsx is None and job_id_clean is None:
                return _domain_error_response(MissingSourceError())
            try:
                res = inspect_list_chung_tu_source(
                    job_id=None if saved_xlsx is not None else job_id_clean,
                    uploaded_xlsx=saved_xlsx,
                    jobs_root=jroot,
                )
                return JSONResponse(content=res)
            except Exception as exc:
                return _domain_error_response(exc)

    @app.post("/api/list-chung-tu/generate")
    def generate_list_chung_tu_endpoint(
        truck_info: str = Form(""),
        trucks_json: str | None = Form(None),
        job_id: str | None = Form(None),
        file: UploadFile | None = File(None),
        file_token: str | None = Form(None),
    ) -> JSONResponse:
        trucks_payload: list[dict] | None = None
        if trucks_json is not None and trucks_json.strip():
            try:
                parsed = json.loads(trucks_json)
            except ValueError:
                return _domain_error_response(
                    MultiTruckValidationError("Dữ liệu phân bổ xe và Pallet không đúng định dạng JSON.")
                )
            if not isinstance(parsed, list) or not parsed:
                return _domain_error_response(
                    MultiTruckValidationError("Danh sách xe đóng hàng không được để trống.")
                )
            for idx, item in enumerate(parsed, start=1):
                if not isinstance(item, dict):
                    return _domain_error_response(
                        MultiTruckValidationError(f"Thông tin Xe {idx} không hợp lệ.")
                    )
                if not str(item.get("truck_info") or "").strip():
                    return _domain_error_response(
                        MissingTruckInfoError(
                            f"Vui lòng nhập thông tin biển số xe và tên lái xe cho Xe {idx}."
                        )
                    )
            trucks_payload = parsed
        elif not truck_info or not truck_info.strip():
            return _domain_error_response(MissingTruckInfoError())

        with tempfile.TemporaryDirectory(prefix="tpv_lct_up_") as td:
            try:
                saved_xlsx, _, explicit_file_sent = _stage_upload_or_token(
                    file, file_token, Path(td), "source.xlsx"
                )
            except Exception as exc:
                return _domain_error_response(exc)
            if explicit_file_sent and saved_xlsx is None:
                return JSONResponse(
                    status_code=400,
                    content={
                        "ok": False,
                        "error_code": "EMPTY_FILE",
                        "message": "File Excel nguồn tải lên đang bị rỗng (0 byte).",
                        "details": {},
                    },
                )
            job_id_clean = job_id.strip() if job_id and job_id.strip() else None
            if saved_xlsx is None and job_id_clean is None:
                return _domain_error_response(MissingSourceError())

            try:
                with _COM_GENERATION_LOCK:
                    res = execute_list_chung_tu_task(
                        truck_info=truck_info,
                        job_id=None if saved_xlsx is not None else job_id_clean,
                        uploaded_xlsx=saved_xlsx,
                        jobs_root=jroot,
                        trucks=trucks_payload,
                    )
                if res["mode"] == "job":
                    res["download_url"] = f"/api/jobs/{res['job_id']}/files/bbgn"
                    res["zip_url"] = f"/api/jobs/{res['job_id']}/zip"
                else:
                    res["download_url"] = f"/api/list-chung-tu/download/{res['task_id']}"
                return JSONResponse(content=res)
            except Exception as exc:
                return _domain_error_response(exc)

    @app.get("/api/list-chung-tu/download/{task_id}")
    def download_list_chung_tu_file(task_id: str) -> FileResponse:
        if not _SAFE_JOB_ID_RE.fullmatch(task_id):
            raise HTTPException(status_code=400, detail="Task ID không hợp lệ.")
        task_dir = jroot / "_list_ct" / task_id
        meta_path = task_dir / "meta.json"
        if not meta_path.is_file():
            raise HTTPException(status_code=404, detail="Không tìm thấy file List chứng từ này.")
        meta = json.loads(meta_path.read_text(encoding="utf-8"))
        fpath = task_dir / Path(meta["filename"]).name
        if not fpath.is_file():
            raise HTTPException(status_code=404, detail="File kết quả không tồn tại trên đĩa.")
        return FileResponse(
            path=fpath,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=meta["filename"],
        )

    @app.get("/api/jobs")
    def list_recent_jobs() -> dict:
        manifests = sorted(
            jroot.glob("*/manifest.json"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )[:20]
        jobs = []
        for mp in manifests:
            try:
                data = json.loads(mp.read_text(encoding="utf-8"))
                dec = _decorate_job_urls(data)
                jobs.append(
                    {
                        "job_id": dec["job_id"],
                        "summary": dec["summary"],
                        "pdf_pages": dec.get("pdf_pages"),
                        "zip_filename": dec["zip_filename"],
                        "zip_url": dec["zip_url"],
                        "pdf_preview_url": dec["pdf_preview_url"],
                        "list_chung_tu_truck_info": data.get("list_chung_tu_truck_info"),
                        "list_chung_tu_truck_count": data.get("list_chung_tu_truck_count"),
                        "list_chung_tu_trucks": data.get("list_chung_tu_trucks"),
                        "files": dec["files"],
                    }
                )
            except Exception:
                continue
        return {"ok": True, "jobs": jobs}

    def _load_job_manifest(job_id: str) -> tuple[Path, dict]:
        if not _SAFE_JOB_ID_RE.fullmatch(job_id):
            raise HTTPException(status_code=400, detail="Job ID không hợp lệ.")
        job_dir = jroot / job_id
        mp = job_dir / "manifest.json"
        if not mp.is_file():
            raise HTTPException(status_code=404, detail="Không tìm thấy lô chứng từ này.")
        return job_dir, json.loads(mp.read_text(encoding="utf-8"))

    @app.get("/api/jobs/{job_id}/zip")
    def download_job_zip(job_id: str) -> FileResponse:
        job_dir, manifest = _load_job_manifest(job_id)
        zpath = job_dir / manifest["zip_filename"]
        if not zpath.is_file():
            raise HTTPException(status_code=404, detail="Không tìm thấy gói ZIP.")
        return FileResponse(
            path=zpath,
            media_type="application/zip",
            filename=manifest["zip_filename"],
        )

    @app.post("/api/jobs/{job_id}/open-folder")
    def open_job_folder(job_id: str) -> dict:
        job_dir, manifest = _load_job_manifest(job_id)
        zpath = (job_dir / manifest["zip_filename"]).resolve()
        target = zpath if zpath.is_file() else (job_dir / "outputs").resolve()
        if sys.platform == "win32":
            if target.is_file():
                subprocess.Popen(["explorer.exe", f"/select,{target}"])
            else:
                subprocess.Popen(["explorer.exe", str(target)])
        return {"ok": True, "path": str(target)}

    @app.get("/api/jobs/{job_id}/files/{file_key}")
    def download_job_file(
        job_id: str,
        file_key: str,
        inline: int = Query(0),
    ) -> FileResponse:
        job_dir, manifest = _load_job_manifest(job_id)
        entry = next((f for f in manifest.get("files", []) if f["key"] == file_key), None)
        if entry is None:
            raise HTTPException(status_code=404, detail="Không tìm thấy loại file yêu cầu.")
        fpath = job_dir / "outputs" / entry["filename"]
        if not fpath.is_file():
            raise HTTPException(status_code=404, detail="File kết quả không tồn tại trên đĩa.")
        media = "application/pdf" if file_key == "pdf" else (
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        if inline and file_key == "pdf":
            encoded = quote(entry["filename"])
            return FileResponse(
                path=fpath,
                media_type=media,
                headers={"Content-Disposition": f"inline; filename*=UTF-8''{encoded}"},
            )
        return FileResponse(
            path=fpath,
            media_type=media,
            filename=entry["filename"],
        )

    return app


app = create_app()
