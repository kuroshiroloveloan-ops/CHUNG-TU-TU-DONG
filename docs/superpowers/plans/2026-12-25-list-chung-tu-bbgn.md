# List Chứng Từ & BBGN Automation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Automate the complete `{dd.mmm} List chứng từ & BBGN PIONEER TPV.xlsx` formatting workflow (both blank-truck draft during initial declaration generation and standalone truck-fill task in the Web/Desktop App).

**Architecture:** Extract a pure workbook transformer `build_list_chung_tu_workbook` in a new focused module `src/tpv_auto/list_chung_tu.py` that converts any `Tổng hợp chi tiết xuất hàng` or `List chứng từ & BBGN` `.xlsx` into the standardized 4-sheet `List chứng từ & BBGN` layout (sheet pruning, A→Z part sorting with formula row-ref rewriting, per-part outer group borders, `TPV phôi in` empty-area merge + upward diagonal slash, and 3-sheet truck/driver stamping), followed by Excel COM formula recalculation. Expose this through initial bundle generation (`truck_info=""`) and a new standalone task endpoint + UI mode (`POST /api/list-chung-tu/generate`) accepting either an existing `job_id` or an uploaded `.xlsx`.

**Tech Stack:** Python 3.12, `openpyxl`, `pywin32` (Excel COM recalculation), FastAPI, Vanilla HTML/CSS/JS, PyInstaller (`PIONEER_TPV_Chung_Tu.exe`), `pytest`.

**Spec:** `docs/superpowers/specs/2026-12-25-list-chung-tu-bbgn-design.md`

## Global Constraints

- Never modify or overwrite files inside `D:\TPV` in place during web/sandbox operations.
- Output filename format must always use zero-padded `dd.mmm` (`{dd.mmm} List chứng từ & BBGN PIONEER TPV.xlsx`, e.g. `05.Jan List chứng từ & BBGN PIONEER TPV.xlsx`).
- `TPV phôi in` cell `E3` (month) and `F3` (day) must remain zero-padded 2-digit strings (`"01".."12"`, `"01".."31"`).
- Keep `{dd.mmm} Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx` intact with all 7 sheets and warehouse pallet row ordering, while clearing stale template truck text (`"99E-01279     Mr Từ"`) from `TPV phôi in!C2` and `bbgn !E3`.
- Always invoke Python/pytest via `uv.exe` (`C:\Users\VONMAX-KDPC03\AppData\Local\Microsoft\WinGet\Packages\astral-sh.uv_Microsoft.Winget.Source_8wekyb3d8bbwe\uv.exe`).

## Review Focus

1. **`recalculate_and_export_pdf` previously overwrote `bbgn` with `tong_hop` via `bbgn_copy_pair`:** If `bbgn_copy_pair` is left active, Excel COM recalculation copies the 7-sheet unsorted `tong_hop` back over `bbgn`. `bbgn` must instead be passed in `workbooks_to_recalc` directly with `bbgn_copy_pair=None`. (Pinned in Task 1 `test_initial_bundle_exports_standardized_blank_truck_list_chung_tu`).
2. **External real workbooks contain `ArrayFormula` (`XLOOKUP`) on `Chi tiết hàng XH hàng ngày` columns `E` and `H`:** Sorting rows `3..last_data` A→Z must rewrite both string formulas and `openpyxl.worksheet.formula.ArrayFormula` `.ref` and `.text` row numbers without corrupting `$A$3:$A$991` anchored ranges. (Pinned in Task 1 `test_build_list_chung_tu_sorts_array_formulas_and_groups_borders`).
3. **Template `template_tong_hop.xlsx` has `A41:H41` pre-merged with `C41:F41` cleared:** If a shipment has 35 or 36 unique parts (occupying row 40 or all rows `6..41`), `TPV phôi in` must first unmerge any existing merges in rows `6..41` and restore `C..F` formulas on all active rows `6..(5 + num_unique)` before merging/slashing `A(6 + num_unique):H41` (or skipping merge when `num_unique >= 36`). (Pinned in Task 1 `test_tpv_phoi_in_handles_35_and_36_unique_parts_without_stale_merge`).
4. **Re-running `build_list_chung_tu_workbook` on an already-processed 4-sheet `List chứng từ & BBGN.xlsx`:** Users may upload an existing `List chứng từ` file (where `Invoice`, `Packing list`, `SALES CONTRACT` were already deleted) to update or fix the truck number; transformation must be idempotent. (Pinned in Task 1 `test_build_list_chung_tu_is_idempotent_on_4_sheet_workbook`).
5. **Derived output filename when user uploads a standalone `.xlsx` without `dd.mmm` prefix:** When generating from an uploaded file (e.g. `tong_hop_nhap.xlsx`), derive `{dd.mmm}` from `Chi tiết hàng XH hàng ngày!K1` (or `bbgn !D4`) date cell so the downloaded filename is still `{dd.mmm} List chứng từ & BBGN PIONEER TPV.xlsx`. (Pinned in Task 2 `test_api_list_chung_tu_from_uploaded_file_derives_dd_mmm_filename`).

---

### Task 1: Core `List chứng từ & BBGN` Workbook Builder & Initial Pipeline Integration

**Files:**
- Create: `src/tpv_auto/list_chung_tu.py`
- Modify: `src/tpv_auto/workbook_builder.py`
- Modify: `src/tpv_auto/pdf_stamper.py`
- Modify: `src/tpv_auto/cli.py`
- Modify: `src/tpv_auto/sandbox_service.py`
- Test: `tests/test_list_chung_tu.py`

**Interfaces:**
- Produces in `src/tpv_auto/list_chung_tu.py`:
  - `build_list_chung_tu_workbook(source_xlsx: Path, out_xlsx: Path, truck_info: str = "") -> Path`
  - `infer_list_chung_tu_filename(xlsx_path: Path) -> str`
- Produces in `src/tpv_auto/pdf_stamper.py`:
  - `recalculate_workbooks(workbooks_to_recalc: list[Path]) -> None`

- [ ] **Step 1: Write failing unit & integration tests in `tests/test_list_chung_tu.py`**

Create `tests/test_list_chung_tu.py` testing:
1. `test_build_list_chung_tu_sorts_array_formulas_and_groups_borders(tmp_path)`:
   - Copies `D:\TPV\2026\202612\20261228\28.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx` (which contains real `ArrayFormula` `XLOOKUP` in cols `E`/`H` and 7 sheets) to `tmp_path`, runs `build_list_chung_tu_workbook(src, out, truck_info="99F-00966     Mr Huy")` + `recalculate_workbooks([out])`.
   - Asserts `wb.sheetnames == ["Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in", "bbgn "]`.
   - Asserts `Chi tiết hàng XH hàng ngày` rows `3..33` are sorted A→Z (`TYC5031-B/VI` first, `TYP7056-A/VI` last), `I3..I33` all equal `"99F-00966     Mr Huy"`, multi-row part `TYC7086-A/VI` (`r8..r10`) has `top="thin"` only on `r8`, `bottom="thin"` only on `r10`, `left="thin"` only on col `A`, `right="thin"` only on col `K`, and zero formula errors (`#N/A`, `#REF!`, `#VALUE!`).
   - Asserts `TPV phôi in!C2 == "99F-00966     Mr Huy"`, active rows `6..22` have `F42 == 339` and `E42 == 99000`, `A23:H41` is merged with `A23.border.diagonalUp is True` and `A23.border.diagonal.style == "thin"`, and `C23..F41` are `None`.
   - Asserts `bbgn !E3 == "99F-00966     Mr Huy"` and `bbgn !E40` evaluates to `"99F-00966     Mr Huy"`.
2. `test_tpv_phoi_in_handles_35_and_36_unique_parts_without_stale_merge(tmp_path)`:
   - Builds synthetic `Chi tiết hàng XH hàng ngày` from `template_tong_hop.xlsx` with 36 distinct catalog parts; runs `build_list_chung_tu_workbook`; asserts `A41:H41` is NOT merged and `C41`, `D41`, `E41`, `F41` all contain active row-41 formulas (`=L41&" "&K41`, etc.).
3. `test_build_list_chung_tu_is_idempotent_on_4_sheet_workbook(tmp_path)`:
   - Runs `build_list_chung_tu_workbook` once with `truck_info=""`, then runs it again on that 4-sheet output with `truck_info="29H-12345     Mr Nam"`, asserting all 3 truck locations update to `"29H-12345     Mr Nam"` and sheet/merge/border structure stays intact.
4. `test_initial_bundle_exports_standardized_blank_truck_list_chung_tu(tmp_path)`:
   - Runs `build_all_workbooks` + `recalculate_and_export_pdf` (with `workbooks_to_recalc=[tong_hop, bbgn, xnk, khach_hang]`, `bbgn_copy_pair=None`) for `date(2027, 1, 5)` and asserts:
     - `tong_hop` still has 7 sheets, and `TPV phôi in!C2` & `bbgn !E3` are `None` (no stale `"99E-01279     Mr Từ"`).
     - `bbgn` (`05.Jan List chứng từ & BBGN PIONEER TPV.xlsx`) has 4 sheets, A→Z sorted `Chi tiết hàng XH hàng ngày`, `I3` is `None`, `TPV phôi in!C2` is `None`, `bbgn !E3` is `None`, `A8:H41` merged with `diagonalUp=True`, and zero formula errors.

- [ ] **Step 2: Run `pytest tests/test_list_chung_tu.py -v` to verify RED failure**

Expected: FAIL (`ModuleNotFoundError: No module named 'tpv_auto.list_chung_tu'`).

- [ ] **Step 3: Implement `src/tpv_auto/list_chung_tu.py` and wire `workbook_builder.py`, `pdf_stamper.py`, `cli.py`, `sandbox_service.py`**

1. Create `src/tpv_auto/list_chung_tu.py`:
   - `build_list_chung_tu_workbook(source_xlsx: Path, out_xlsx: Path, truck_info: str = "") -> Path`:
     - Loads `source_xlsx` via `openpyxl.load_workbook(source_xlsx)`.
     - Deletes sheets matching `{"invoice", "packing list", "sales contract"}` (case-insensitive, stripped).
     - Normalizes `truck_val = truck_info.strip() or None`.
     - On `Chi tiết hàng XH hàng ngày`:
       - Locates summary row `sr` (first row `>= 3` where col `B` formula contains `SUM(B3:` or `AGGREGATE(9,6,B3:`, or first row where col `A` is empty and col `B` is non-empty); `last_data = sr - 1`.
       - Snapshots rows `3..last_data` (`height`, values, styles, `ArrayFormula`s), stably sorts them by `str(row_a_val).strip()`, writes them back to `3..last_data` while rewriting relative row refs `(?<!\$)\b([A-R]){old_r}\b` → `\g<1>{new_r}` in formula strings and `ArrayFormula` objects.
       - Sets `ws.cell(r, 9).value = truck_val` for `r in range(3, last_data + 1)`.
       - Applies `Outside Borders` (`Side(style="thin")`) across cols `1..11` (`A..K`) for each contiguous block of identical `Part No` (clearing interior borders inside each block).
       - Counts `num_unique = len({str(ws.cell(r, 1).value).strip() for r in range(3, last_data + 1) if ws.cell(r, 1).value})`.
     - On `TPV phôi in`:
       - Sets `ws_phoi["C2"].value = truck_val`.
       - Ensures `E3` and `F3` are zero-padded 2-digit strings if integer month/day values are present (`f"{int(v):02d}"`).
       - Unmerges any merged range whose `min_row >= 6 and max_row <= 41`.
       - Snapshots styles of row 6 cols `1..8` (`A..H`), restores active formulas on `r in range(6, min(41, 5 + num_unique) + 1)`:
         - `C{r}`: `=IF(K{r}="","",L{r}&" "&K{r})` (or `=L{r}&" "&K{r}` matching row 6 style/font/number_format)
         - `D{r}`: `=IF(K{r}="","",M{r}&"PCS/CTN*"&N{r}&IF(AND(O{r}>0,P{r}>0),"+"&O{r}&"PCS/CTN*"&P{r},"")&IF(AND(Q{r}>0,R{r}>0),"+"&Q{r}&"PCS/CTN*"&R{r},""))`
         - `E{r}`: `=(M{r}*N{r}+(O{r}*P{r}))+(Q{r}*R{r})`
         - `F{r}`: `=N{r}+P{r}+R{r}`
         - Clears diagonal borders on active rows `6..min(41, 5 + num_unique)`.
       - If `num_unique < 36`:
         - `first_blank = 6 + num_unique`
         - Clears cell values and interior/diagonal borders on `r in range(first_blank, 42)`, `c in range(1, 9)`.
         - Merges `A{first_blank}:H41` and applies `Border(diagonal=Side(style="thin"), diagonalUp=True)` across `A{first_blank}:H41` so Excel/WPS renders the full merged upward slash `/`.
     - On `bbgn ` (matched via `s.strip().lower() == "bbgn"`):
       - Sets `ws_bb["E3"].value = truck_val` and ensures `ws_bb["E40"].value = "=E3"`.
     - Saves to `out_xlsx`.
   - `infer_list_chung_tu_filename(xlsx_path: Path) -> str`:
     - Extracts date from `Chi tiết hàng XH hàng ngày!K1` or `bbgn !D4` (if `datetime`/`date`), falling back to `dd.mmm` / `d.mmm` regex on `xlsx_path.name`, and returns `f"{format_day_mon(dt)} List chứng từ & BBGN PIONEER TPV.xlsx"`.
2. In `src/tpv_auto/workbook_builder.py`:
   - In `_update_chi_tiet_and_bbgn`: clear stale template truck placeholders `ws_phoi["C2"].value = None` and `ws_bb["E3"].value = None`.
   - In `build_all_workbooks`: replace `shutil.copy2(tong_hop_path, bbgn_out)` with `build_list_chung_tu_workbook(tong_hop_path, bbgn_out, truck_info="")`.
3. In `src/tpv_auto/pdf_stamper.py`:
   - Add `recalculate_workbooks(workbooks_to_recalc: list[Path]) -> None` using Excel COM `CalculateFull()` + `Save()` so standalone `List chứng từ & BBGN` jobs don't need PDF export.
4. In `src/tpv_auto/cli.py` and `src/tpv_auto/sandbox_service.py`:
   - Include `wb_paths["bbgn"]` in `workbooks_to_recalc` and `_verify_post_recalc_workbooks_and_pdf`, and pass `bbgn_copy_pair=None` to `recalculate_and_export_pdf`.

- [ ] **Step 4: Run `pytest tests/test_list_chung_tu.py tests/test_formatting_refinements.py -v` to verify GREEN**

Expected: All tests PASS.

---

### Task 2: Standalone `List chứng từ & BBGN` Service & FastAPI Endpoints

**Files:**
- Modify: `src/tpv_auto/sandbox_service.py`
- Modify: `src/tpv_auto/webapp/app.py`
- Test: `tests/test_list_chung_tu_api.py`

**Interfaces:**
- Consumes: `build_list_chung_tu_workbook`, `infer_list_chung_tu_filename`, `recalculate_workbooks` from Task 1.
- Produces in `src/tpv_auto/sandbox_service.py`:
  - `execute_list_chung_tu_task(truck_info: str, job_id: str | None = None, uploaded_xlsx: Path | None = None, jobs_root: Path | None = None) -> dict`
- Produces in `src/tpv_auto/webapp/app.py`:
  - `POST /api/list-chung-tu/generate` (multipart form: `truck_info: str`, optional `job_id: str`, optional `file: UploadFile`)
  - `GET /api/list-chung-tu/download/{task_id}` (`FileResponse` for standalone generated `.xlsx`)

- [ ] **Step 1: Write failing API tests in `tests/test_list_chung_tu_api.py`**

Create `tests/test_list_chung_tu_api.py` testing:
1. `test_api_list_chung_tu_from_existing_job_updates_job_bbgn_and_zip(tmp_path)`:
   - Generates a sandbox job (or stages a valid job folder with `manifest.json`, `outputs/05.Jan Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx`, `outputs/05.Jan List chứng từ & BBGN PIONEER TPV.xlsx`, and `.zip`).
   - Calls `POST /api/list-chung-tu/generate` with `job_id` and `truck_info="99F-00966     Mr Huy"`.
   - Asserts HTTP 200, `filename == "05.Jan List chứng từ & BBGN PIONEER TPV.xlsx"`, downloaded `.xlsx` via `download_url` has 4 sheets, `I3 == "99F-00966     Mr Huy"`, `TPV phôi in!C2 == "99F-00966     Mr Huy"`, `bbgn !E3 == "99F-00966     Mr Huy"`, AND the job's `.zip` archive now contains the updated `05.Jan List chứng từ & BBGN PIONEER TPV.xlsx` with the truck info!
2. `test_api_list_chung_tu_from_uploaded_file_derives_dd_mmm_filename(tmp_path)`:
   - Uploads `template_tong_hop.xlsx` renamed as `random_input.xlsx` (whose `K1` date is `2026-12-29`, or `2027-01-05`) with `truck_info="15C-888.99     Mr Tuấn"`.
   - Asserts HTTP 200, derived filename is `"05.Jan List chứng từ & BBGN PIONEER TPV.xlsx"` (when `K1 = 2027-01-05`), and downloaded `.xlsx` has 4 sheets, zero formula errors, and `"15C-888.99     Mr Tuấn"` in all 3 locations.
3. `test_api_list_chung_tu_validation_errors(tmp_path)`:
   - Empty `truck_info` returns 422 (`MISSING_TRUCK_INFO`).
   - Missing both `job_id` and `file` returns 400 (`MISSING_SOURCE`).

- [ ] **Step 2: Run `pytest tests/test_list_chung_tu_api.py -v` to verify RED failure**

Expected: FAIL (404 on `/api/list-chung-tu/generate`).

- [ ] **Step 3: Implement `execute_list_chung_tu_task` in `sandbox_service.py` and endpoints in `webapp/app.py`**

- In `sandbox_service.py`:
  - `execute_list_chung_tu_task`:
    - Validates `truck_clean = truck_info.strip()` is non-empty.
    - Branch 1 (`job_id` provided): loads `job_dir / "manifest.json"`, locates `tong_hop` (falling back to `bbgn`) in `job_dir / "outputs"`, builds `bbgn_path = job_dir / "outputs" / bbgn_filename`, runs `recalculate_workbooks([bbgn_path])`, verifies zero formula errors across all 4 sheets, refreshes `bbgn` `size_bytes` + `"truck_info": truck_clean` in `manifest.json`, and updates the job `.zip` archive so all 7 files in the `.zip` stay current. Returns `{"ok": True, "mode": "job", "job_id": job_id, "filename": bbgn_path.name, "size_bytes": bbgn_path.stat().st_size, "truck_info": truck_clean, "output_path": str(bbgn_path)}`.
    - Branch 2 (`uploaded_xlsx` provided): creates `jroot / "_list_ct" / task_id`, derives `out_name = infer_list_chung_tu_filename(uploaded_xlsx)`, builds `out_xlsx`, runs `recalculate_workbooks([out_xlsx])`, verifies zero formula errors, saves `meta.json`, and returns `{"ok": True, "mode": "upload", "task_id": task_id, "filename": out_name, "size_bytes": out_xlsx.stat().st_size, "truck_info": truck_clean, "output_path": str(out_xlsx)}`.
- In `webapp/app.py`:
  - Add `POST /api/list-chung-tu/generate` (guarded by `_COM_GENERATION_LOCK`) returning JSON with `download_url` (`/api/jobs/{job_id}/files/bbgn` for `mode=="job"`, or `/api/list-chung-tu/download/{task_id}` for `mode=="upload"`).
  - Add `GET /api/list-chung-tu/download/{task_id}` returning `FileResponse`.

- [ ] **Step 4: Run `pytest tests/test_list_chung_tu_api.py -v` to verify GREEN**

Expected: All tests PASS.

---

### Task 3: Web App Dedicated Task UI ("2. Làm List Chứng Từ & BBGN (Khi có xe)") & Desktop `.exe` Packaging

**Files:**
- Modify: `src/tpv_auto/webapp/static/index.html`
- Modify: `src/tpv_auto/webapp/static/styles.css`
- Modify: `src/tpv_auto/webapp/static/app.js`
- Modify: `tests/test_webapp_ui_contract.py`

**Interfaces:**
- Consumes: `POST /api/list-chung-tu/generate`, `GET /api/jobs` from Task 2.
- Produces: Top-level task switcher in `#main-content` left panel switching cleanly between:
  - **Tác vụ 1: Mở tờ khai & Trừ tồn PO** (`#task-panel-declaration`)
  - **Tác vụ 2: Làm List chứng từ & BBGN (Khi có xe)** (`#task-panel-list-ct`)
  Plus 1-click shortcut buttons (`"Điền số xe · Xuất List CT"`) in `#download-panel` and `#history-list` that jump straight into Tác vụ 2 pre-selecting that `job_id` and focusing the truck input!

- [ ] **Step 1: Write failing UI contract test in `tests/test_webapp_ui_contract.py`**

Add `test_list_chung_tu_task_mode_ui_elements_present()` asserting `index.html` and `app.js` expose:
- Task switcher tabs/buttons `#btn-mode-declaration` and `#btn-mode-list-ct`
- Dedicated form `#list-ct-form` with source radio/toggle (`job` vs `upload`), job selector `#select-list-ct-job`, file upload `#file-list-ct-source`, truck input `#input-truck-info`, submit button `#btn-generate-list-ct`, and result download card `#list-ct-result-box`
- Wiring to `/api/list-chung-tu/generate`.

- [ ] **Step 2: Run `pytest tests/test_webapp_ui_contract.py -v` to verify RED failure**

Expected: FAIL on missing `#list-ct-form` / `/api/list-chung-tu/generate`.

- [ ] **Step 3: Implement UI in `index.html`, `styles.css`, and `app.js`**

- Add segmented task switcher at top of `.form-panel`:
  1. `1. Mở tờ khai & Trừ PO`
  2. `2. List chứng từ & BBGN (Có xe)`
- Inside `#task-panel-list-ct`:
  - Source selector pills: **"Chọn lô tờ khai đã tạo trên App"** (default when jobs exist; `<select id="select-list-ct-job">`) vs **"Tải file Excel từ máy lên"** (`<input type="file" id="file-list-ct-source" accept=".xlsx,.xlsm">`).
  - Single paste-ready input `<input type="text" id="input-truck-info" placeholder="VD: 99F-00966     Mr Huy" required>` with helper note explaining it fills `Chi tiết hàng XH (Cột I)`, `TPV phôi in (C2)` and `BBGN (E3 & E40)`, sorts mã A→Z, đóng khung & gạch chéo phôi in.
  - Submit button `#btn-generate-list-ct` (`"Xuất file List chứng từ & BBGN"`): calls `POST /api/list-chung-tu/generate`, triggers instant browser download of the finished `.xlsx`, displays `#list-ct-result-box` with re-download link + `"Mở thư mục"` button (when linked to a job), and refreshes `loadRecentJobs()`.
  - Add shortcut button `"Điền xe · Xuất List CT"` in `#download-panel` and each `#history-list` row to switch directly to Tác vụ 2 with that job preselected and `#input-truck-info` focused.

- [ ] **Step 4: Run full test suite & rebuild `PIONEER_TPV_Chung_Tu.exe`**

Run:
1. `uv run pytest tests -v` — verify 100% of tests pass with 0 failures.
2. `uv run python scripts/build_desktop_exe.py` — verify `dist/PIONEER_TPV_Chung_Tu/PIONEER_TPV_Chung_Tu.exe` builds cleanly and `app_data` remains intact.
