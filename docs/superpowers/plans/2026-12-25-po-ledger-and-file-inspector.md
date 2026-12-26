# PO Ledger & File 1–2–3 Detail Inspector Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Tách thao tác bấm xem chi tiết với nút tải file lên cho File 1–2–3, đồng thời xây dựng Sổ Cái Tồn PO lưu trữ bền vững (trừ trực tiếp hàng ngày, sửa tay tồn khi thiếu PO mở tờ khai sớm, đối chiếu bảng tồn khách gửi theo ngày chốt và cộng dồn PO mới nối đuôi FIFO).

**Architecture:** Giữ Sổ Cái PO dưới dạng workbook chuẩn `active_po_balance.xlsx` (sheet `LỌC PO` + `DO`) kèm sidecar `ledger_meta.json` và thư mục `backups/` trong `app_data/po_ledger/` để tương thích 100% với `fifo_po.py`. Tách tầng đọc chi tiết File 2/File 3 sang `file_inspectors.py`, nghiệp vụ Sổ Cái sang `po_ledger.py`, mở rộng REST API trong `webapp/app.py`, và nâng cấp frontend bằng các hộp thoại `<dialog closedby="any">` theo chuẩn Modern Web Guidance.

**Tech Stack:** Python 3.12+, FastAPI, OpenPyXL, Pytest, Vanilla HTML5 (`<dialog>`, `<search>`), CSS3, ES Modules.

**Spec:** `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\docs\superpowers\specs\2026-12-25-po-ledger-and-file-inspector-design.md`

## Global Constraints

- Tuyệt đối không ghi đè hay sửa bất kỳ file nào trong `D:\TPV`; mọi test phải sao chép dữ liệu vào `tmp_path`.
- Không tự động ghi đè Sổ Cái khi đối chiếu bảng `PO BALANCE` khách gửi (`/api/po-ledger/reconcile` là thao tác chỉ đọc).
- Chỉ cập nhật `active_po_balance.xlsx` sau khi toàn bộ `execute_sandbox_job` (bao gồm kiểm tra bất biến và xuất PDF đóng dấu) hoàn tất 100%.
- Không trừ trùng khi chạy lại cùng 1 `delivery_date` và không cộng trùng `PO_NUM` đã có trong Sổ Cái (kể cả PO đã trừ về `0`).
- Sửa tay số tồn (`manual_edit_po_balance`) phải tịnh tiến đồng bộ `col J`, `col K` và các cột ngày bên trái đã có dữ liệu để chạy mới ngày kế tiếp lẫn chạy lại ngày vừa trừ đều giữ nguyên lượng sửa tay.

## Review Focus

1. File `HÀNG GIAO DO` đang để trống số lượng (`0 pcs`): `inspect_schedule_detail` vẫn phải trả về danh sách rỗng `total_pcs=0` để xem chi tiết mà không văng lỗi 422 khi mới chọn file.
2. Tải lại cùng 1 file `PO VONMAX YYYY.MM.DD.xlsx` lần thứ 2 (hoặc file có `PO_NUM` trùng giữa hai sheet): `append_new_pos_to_ledger` phải bỏ qua 100% số PO trùng (`added_count=0`, `skipped_existing_count=N`).
3. Sửa tay tăng số tồn của 1 PO cũ vừa về `0`, chạy trừ ngày mới, rồi chạy lại (re-run) chính ngày đó: lượng sửa tay không bị mất khi `fifo_po.py` lùi cột tính lại.
4. Đối chiếu bảng tồn khách chốt ngày `21/12` trong khi Sổ Cái đã trừ tiếp các ngày `24/12`, `25/12`, `28/12`, `29/12`, `04/01`: `reconcile_customer_po_balance` phải cộng hoàn lại đúng tổng đã xuất sau `21/12` để báo `MATCH` chính xác trên 268 PO gốc.
5. `execute_sandbox_job` gặp lỗi giữa chừng (ví dụ lệch số lượng hoặc thiếu mã): `active_po_balance.xlsx` phải còn nguyên trạng không bị trừ dở dang.

---

### Task 1: Bộ Đọc Chi Tiết File 2 (Kho) & File 3 (Lịch Giao / Hàng Xuất)

**Files:**
- Create: `src/tpv_auto/file_inspectors.py`
- Test: `tests/test_file_inspectors.py`

**Interfaces:**
- Consumes: `tpv_auto.readers.read_warehouse_packing`, `tpv_auto.sandbox_service.detect_warehouse_delivery_date`, `tpv_auto.sandbox_service._scan_kh_schedule_date_columns`
- Produces:
  - `inspect_warehouse_detail(path: Path) -> dict`
  - `inspect_schedule_detail(path: Path) -> dict`
  - `detect_po_cutoff_date(filename: str, fallback_year: int | None = None) -> date | None`

- [ ] **Step 1: Viết test thất bại trong `tests/test_file_inspectors.py`** kiểm tra:
  - `inspect_warehouse_detail` trên `tpv 29.12.xlsm` trả đủ `total_pcs == 266600`, `total_pallets == 16`, danh sách `rows` có `pack_case` (`full`, `full_and_odd`, `odd_only`).
  - `inspect_schedule_detail` trên `PIONEER TPV 2026.12.21 KH.xlsx` trả `schedule_type == "kh_plan"`, `available_dates`, `totals_by_date["2026-12-29"] == 266600`, và mảng `rows`.
  - `inspect_schedule_detail` trên `template_hang_xuat.xlsx` (trống `0 pcs`) trả `schedule_type == "hang_xuat"`, `total_pcs == 0`, không văng `EmptyHangXuatError`.
  - `detect_po_cutoff_date` nhận diện cả `"PO BALANCE VONMAX 21.DEC.xlsx"` -> `date(2026, 12, 21)` và `"PO BALANCE VONMAX - 2026.12.14.xlsx"` -> `date(2026, 12, 14)`.
- [ ] **Step 2: Chạy pytest xác nhận FAIL (`ModuleNotFoundError`)**
- [ ] **Step 3: Cài đặt `src/tpv_auto/file_inspectors.py`**
- [ ] **Step 4: Chạy pytest xác nhận PASS**

---

### Task 2: Sổ Cái Tồn PO Lưu Trữ, Sửa Tay, Cộng Dồn FIFO & Đối Chiếu Khách

**Files:**
- Create: `src/tpv_auto/po_ledger.py`
- Test: `tests/test_po_ledger.py`

**Interfaces:**
- Consumes: `tpv_auto.fifo_po._resolve_block_dates`, `tpv_auto.fifo_po.update_po_balance_workbook`, `tpv_auto.models.MasterItem`
- Produces:
  - `LedgerNotInitializedError(ValueError)`
  - `get_active_ledger_xlsx(ledger_dir: Path) -> Path`
  - `init_po_ledger(uploaded_path: Path, ledger_dir: Path, source_filename: str | None = None) -> dict`
  - `get_po_ledger_detail(ledger_dir: Path, catalog: dict[str, MasterItem] | None = None) -> dict`
  - `manual_edit_po_balance(ledger_dir: Path, po_num: str, item: str, new_balance: int, note: str = "") -> dict`
  - `manual_add_po_row(ledger_dir: Path, po_num: str, item: str, balance_pcs: int, reqd_date: str | None = None, unit_price: str | None = None, note: str = "") -> dict`
  - `append_new_pos_to_ledger(uploaded_path: Path, ledger_dir: Path, source_filename: str | None = None) -> dict`
  - `reconcile_customer_po_balance(uploaded_path: Path, ledger_dir: Path, cutoff_date: date, source_filename: str | None = None) -> dict`
  - `commit_deducted_po_workbook(deducted_xlsx: Path, ledger_dir: Path, delivery_date: date, invoice_base_no: str, total_pcs: int) -> None`
  - `undo_last_po_ledger_change(ledger_dir: Path) -> dict`

- [ ] **Step 1: Viết bộ test đầy đủ trong `tests/test_po_ledger.py`** bao phủ:
  - Khởi tạo từ cả `PO balance 2026.xlsx` (`LỌC PO`) và `PO BALANCE VONMAX 21.DEC.xlsx` (`CU` -> dựng `LỌC PO` chuẩn chạy được `update_po_balance_workbook`).
  - `append_new_pos_to_ledger` với `PO VONMAX 2026.12.21.xlsx` (`71` PO): trên sổ `21.DEC` (`268` PO) thêm đúng `71` PO nối đuôi từng `ITEM`; chạy lần 2 trên cùng file thêm `0` PO, `skipped_existing_count == 71`.
  - `manual_edit_po_balance` + `manual_add_po_row`: sửa tăng tồn PO thiếu, chạy `update_po_balance_workbook` cho ngày mới VÀ chạy lại (re-run) chính ngày đó vẫn bảo toàn lượng sửa tay; gắn đúng `manual_delta_pcs`.
  - `reconcile_customer_po_balance`: sổ `PO balance 2026.xlsx` (đã trừ đến `1/4` và thêm 1 PO mới `186730901`) đối chiếu với `PO BALANCE VONMAX 21.DEC.xlsx` tại `cutoff_date = date(2026, 12, 21)` -> báo khớp `268` PO gốc (`match_count == 268`, `mismatch_count == 0`, `only_in_app_count == 1`), không làm thay đổi `active_po_balance.xlsx`.
  - `undo_last_po_ledger_change`: khôi phục chính xác trạng thái trước lần sửa/trừ gần nhất.
- [ ] **Step 2: Chạy pytest xác nhận FAIL**
- [ ] **Step 3: Cài đặt `src/tpv_auto/po_ledger.py`**
- [ ] **Step 4: Chạy pytest xác nhận PASS toàn bộ `tests/test_po_ledger.py` và `tests/test_fifo_po.py`**

---

### Task 3: Tích Hợp REST API Sổ Cái PO & Xem Chi Tiết File (`webapp/app.py`)

**Files:**
- Modify: `src/tpv_auto/webapp/app.py`
- Test: `tests/test_webapp_po_ledger_api.py`

**Interfaces:**
- Consumes: `file_inspectors.*`, `po_ledger.*`
- Produces:
  - `create_app(bundled_dir=None, jobs_root=None, ledger_dir=None) -> FastAPI`
  - `GET /api/po-ledger`, `POST /api/po-ledger/init`, `POST /api/po-ledger/manual-edit`, `POST /api/po-ledger/manual-add`, `POST /api/po-ledger/append-new`, `POST /api/po-ledger/reconcile`, `POST /api/po-ledger/undo`, `GET /api/po-ledger/export`
  - Mở rộng `POST /api/inspect-file`, `POST /api/preview`, `POST /api/generate` (tự lấy Sổ Cái lưu sẵn khi không đính kèm `po_balance`, chỉ commit cập nhật Sổ Cái khi tạo thành công, giữ nguyên tương thích ngược khi có đính kèm `po_balance`).

- [ ] **Step 1: Viết test thất bại trong `tests/test_webapp_po_ledger_api.py`** kiểm tra toàn bộ vòng đời API: chưa nạp sổ báo `LEDGER_NOT_INITIALIZED` -> `init` -> `GET /api/po-ledger` -> `reconcile` -> `append-new` -> `manual-edit` -> `preview` không cần gửi `po_balance` -> `generate` tự trừ vào Sổ Cái -> `undo` khôi phục tồn cũ -> `export` tải được file `.xlsx`, kèm test lỗi `QUANTITY_MISMATCH` không làm biến đổi Sổ Cái.
- [ ] **Step 2: Chạy pytest xác nhận FAIL**
- [ ] **Step 3: Cập nhật `src/tpv_auto/webapp/app.py`**
- [ ] **Step 4: Chạy pytest xác nhận PASS cả `test_webapp_po_ledger_api.py` và `test_webapp_api.py`**

---

### Task 4: Nâng Cấp Giao Diện Thẻ File 1–2–3 & Các Hộp Thoại Xem Chi Tiết / Quản Lý PO

**Files:**
- Modify: `src/tpv_auto/webapp/static/index.html`
- Modify: `src/tpv_auto/webapp/static/styles.css`
- Modify: `src/tpv_auto/webapp/static/app.js`
- Modify: `tests/test_webapp_po_ledger_api.py` (thêm kiểm tra cấu trúc HTML các thẻ & dialog mới)

- [ ] **Step 1: Thêm test kiểm tra HTML/static contract trong `tests/test_webapp_po_ledger_api.py` (không dùng `<label for="file-...">` bọc toàn thẻ, có đủ `#po-ledger-dialog`, `#warehouse-dialog`, `#schedule-dialog`, các nút hành động tách rời) và chạy xác nhận FAIL**
- [ ] **Step 2: Cập nhật `index.html`, `styles.css`, `app.js`** tuân thủ Modern Web Guidance (`<dialog closedby="any">` + fallback light-dismiss cho mọi dialog, không lồng `<form>`, `<search>`, `inputmode="numeric"`, sticky table, nút tắt *"Mở Sổ PO để sửa tay ngay"* từ khung báo thiếu PO).
- [ ] **Step 3: Chạy toàn bộ `pytest` xác nhận PASS 100%**

---

### Task 5: Khởi Động Lại Server, Kiểm Thử Trình Duyệt Thực Tế & Rà Soát Code Cuối

**Files:**
- Update skill doc if needed: `C:\Users\VONMAX-KDPC03\.gemini\config\skills\tpv-customs-declaration\SKILL.md`

- [ ] **Step 1: Khởi động lại daemon `task-505` trên cổng `8765` để nạp code backend + frontend mới**
- [ ] **Step 2: Kiểm thử thực tế trên trình duyệt qua `browser` subagent (`http://127.0.0.1:8765`)**: xác nhận bấm thân ô File 1, 2, 3 mở đúng hộp chi tiết (không bật hộp chọn file), nạp sổ PO mẫu bản sao, mở xem chi tiết & sửa tay tồn PO, đối chiếu tồn khách, cộng dồn PO mới, xem chi tiết File 2 & File 3, chạy `Kiểm tra & Xem trước` mượt mà và `0` lỗi console.
- [ ] **Step 3: Mời Senior Code Reviewer subagent (`research`) rà soát độc lập toàn bộ thay đổi, xử lý triệt để nếu có phát hiện quan trọng và chạy lại full `pytest` xanh 100%**
