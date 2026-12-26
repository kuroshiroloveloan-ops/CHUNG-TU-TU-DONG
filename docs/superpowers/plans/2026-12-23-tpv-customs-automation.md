# TPV Customs Declaration Automation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a deterministic CLI tool and global Antigravity Skill that automatically generates the full daily PIONEER TPV customs & customer document suite (`.xlsx` + stamped `.pdf`) and updates FIFO PO balances from the daily shipment folder.

**Architecture:** A focused Python package (`tpv_auto`, managed by `uv`) reads the pre-filled quantities in `PIONEER TPV - hàng xuất DD.Dec.xlsx` and warehouse packing details in `tpv DD.MM.xlsm`, performs idempotent FIFO PO allocation against `PO balance 2026.xlsx`, populates the daily master/XNK/Customer `.xlsx` workbooks via `openpyxl` preserving exact template formatting/formulas, and uses headless WPS Spreadsheets COM (`Excel.Application`) to recalculate formulas, stamp the circular Yokewin seal from `.0 Dấu.xlsx`, and export `TPV-VM<YYMMDD>.pdf`. A global Antigravity skill (`~/.gemini/config/skills/tpv-customs-declaration/SKILL.md`) exposes one-sentence invocation across any session.

**Tech Stack:** Python 3.12 (`uv`), `openpyxl`, `pywin32` (WPS Spreadsheets `Excel.Application` COM), `pypdf`, `pytest`.

**Spec:** `C:\Users\VONMAX-KDPC03\.gemini\antigravity\brain\d007484e-84e0-4c43-8f52-100ceacc8822\quy_luat_chung_tu_tpv.md`

## Global Constraints

- Platform: Windows PowerShell 5.1 + WPS Office (`Excel.Application` COM ProgID `{00024500-0000-0000-C000-000000000046}`) + `uv 0.13+` (no Microsoft Store `python.exe` direct invocation; always invoke via `uv run`).
- Source of truth for declaration quantities: `PIONEER TPV - hàng xuất DD.Dec.xlsx` -> sheet `HÀNG GIAO DO` -> column `C` (`SL giao thực tế`, falling back to column `B` when column `C` holds an uncalculated `=B<row>` formula).
- Packing & Lot source: `tpv DD.MM.xlsm` -> sheet `chi tiết` (`Số Kiện`, `Mã SP`, `LOTNO`, `Số thùng nguyên`, `PCS/BOX`, `SL lẻ`, `BOX lẻ`).
- Lot split rule:
  - When both `B*` and `V*` lots exist on the delivery day: split into `-1` (`Lot number` starting with `B`) and `-2` (`Lot number` starting with `V`), producing 9-sheet `TPV-VM<YYMMDD> XNK.xlsx`, 9-sheet `TPV-VM<YYMMDD> KHÁCH HÀNG.xlsx`, and 6-sheet `TPV-VM<YYMMDD>.pdf`.
  - When a single `Part No` has both `B*` and `V*` lots on the same day: split its FIFO PO allocations in order so `-1` receives oldest PO quantities up to total `B*` pcs (splitting a single PO row across `-1` and `-2` if the boundary falls mid-PO) and `-2` receives the remainder.
  - When only one lot prefix exists on the delivery day (e.g., all `V/` or all `B`): do NOT add `-1`/`-2` suffixes; keep `TPV-VM<YYMMDD>` as 3 sheets (`Invoice`, `Packing list`, `SALES CONTRACT`) in `XNK.xlsx`, `KHÁCH HÀNG.xlsx`, and `TPV-VM<YYMMDD>.pdf`.
- Document numbering & dates: Invoice number = `TPV-VM<YYMMDD>` (from delivery date); Document `Date` = execution day (`D-MMM`, e.g., `23-Dec`), overridable via `--doc-date YYYY-MM-DD`.
- Tare weights: Carton = `0.50 kg`/box; Pallet = `10.50 kg`/physical pallet added ONLY on the first row of each physical pallet (`I = H + M + N` on first row, `I = H + M` on subsequent rows of the same merged pallet).
- Safety: Never mutate `PO balance 2026.xlsx` without creating a timestamped backup under `D:\TPV\PO Balance\backups\` first; support `--work-dir` / `--po-balance` overrides so tests never touch production `D:\TPV` files.

## Review Focus

1. **Re-running the same delivery date on `PO balance 2026.xlsx`**: Must be idempotent — if the target date column (`M/D`, e.g., `12/29`) already contains shipped quantities, restore pre-deduction balances from the immediately preceding date column before computing FIFO, instead of subtracting from `BALANCE_QTY` (`J`) a second time.
2. **Same `Part No` split across both `B*` and `V*` lots on the same day**: Must split FIFO PO allocations cleanly at the `qty_b` boundary (including mid-PO split where one `PO_NUM` appears once in `-1` and once in `-2` summing to the PO's allocated quantity) and assert `Amount(-1) + Amount(-2)` and `Kg(-1) + Kg(-2)` match row formulas.
3. **Single-lot-type delivery day (all `V/` or all `B*`)**: Must emit 3-sheet `XNK.xlsx`, 3-sheet `KHÁCH HÀNG.xlsx`, and 3-sheet stamped `TPV-VM<YYMMDD>.pdf` with invoice number `TPV-VM<YYMMDD>` (no `-1`/`-2`).
4. **Quantity mismatch between `PIONEER TPV - hàng xuất` and warehouse `tpv DD.MM.xlsm` (or unknown `Part No` missing from `Tổng hợp`)**: Must fail fast before modifying `PO balance 2026.xlsx`, reporting every mismatched `Part No` with `(hang_xuat_qty, kho_qty, diff)`.
5. **Unrenamed template files in fresh daily folder (e.g., `.Dec Tổng hợp...xlsx` or `30.Dec Tổng hợp...xlsx`) & USD amounts with `.00` cents**: Template resolver must locate either `.Dec` or `DD.Dec` filenames and rename in place; USD-to-words must handle both non-zero cents (`AND THIRTY CENTS`) and zero cents (`ONLY`) without trailing `"AND ZERO CENTS"`.

---

## File Structure

Project root: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation`
Global skill: `C:\Users\VONMAX-KDPC03\.gemini\config\skills\tpv-customs-declaration\SKILL.md`

- `pyproject.toml` — `uv` project config (`openpyxl`, `pywin32`, `pypdf`, `pytest`).
- `src/tpv_auto/__init__.py` — package marker.
- `src/tpv_auto/models.py` — typed dataclasses (`MasterItem`, `WarehousePackItem`, `ChiTietLine`, `PackingListLine`, `PoLineAllocation`, `DeclarationSet`).
- `src/tpv_auto/usd_words.py` — `usd_to_say_total(amount: Decimal) -> str`.
- `src/tpv_auto/readers.py` — readers & cross-validators for `PIONEER TPV - hàng xuất`, `tpv DD.MM.xlsm`, and `Tổng hợp` master catalog, plus template file renamer.
- `src/tpv_auto/fifo_po.py` — pure FIFO allocator + idempotent `PO balance 2026.xlsx` updater + mixed-`B`/`V` PO splitter.
- `src/tpv_auto/workbook_builder.py` — `openpyxl` builders for `DD.Dec Tổng hợp...xlsx`, `DD.Dec List chứng từ & BBGN...xlsx`, `TPV-VM<YYMMDD> XNK.xlsx`, and `TPV-VM<YYMMDD> KHÁCH HÀNG.xlsx`.
- `src/tpv_auto/pdf_stamper.py` — headless WPS `Excel.Application` COM runner to recalculate workbooks, paste Yokewin stamp from `.0 Dấu.xlsx` onto customer sheets, and export `TPV-VM<YYMMDD>.pdf`.
- `src/tpv_auto/cli.py` — CLI orchestrator + 5-invariant verifier.
- `tests/test_usd_words.py` — unit tests against 2026-12-25, 2026-12-28, 2026-12-29 exact strings and `.00` edge cases.
- `tests/test_readers_and_packing.py` — tests for 3-case carton expansion (full-only, full+odd, odd-only), multi-item pallet tare weights, and mismatch detection.
- `tests/test_fifo_po.py` — tests for FIFO allocation, mixed `B`/`V` mid-PO splitting, single-lot mode, and same-day re-run idempotency.
- `tests/test_e2e_20261229.py` — full sandboxed regression test against a copy of `20261229` inputs + pre-`12/29` PO balances, asserting 100% cell-by-cell match with `TPV-VM261229 XNK.xlsx`, `TPV-VM261229 KHÁCH HÀNG.xlsx`, and 7-page `TPV-VM261229.pdf`.

---

### Task 1: Project Scaffolding, Domain Models & USD-to-Words Converter

**Files:**
- Create: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\pyproject.toml`
- Create: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\src\tpv_auto\__init__.py`
- Create: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\src\tpv_auto\models.py`
- Create: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\src\tpv_auto\usd_words.py`
- Test: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\tests\test_usd_words.py`

**Interfaces:**
- Produces:
  - `usd_to_say_total(amount: Decimal | float | str) -> str` in `tpv_auto.usd_words`
  - Dataclasses `MasterItem`, `WarehousePackItem`, `ChiTietLine`, `PackingListLine`, `PoLineAllocation`, `DeclarationSet` in `tpv_auto.models`

- [ ] **Step 1: Initialize `pyproject.toml` and write failing `tests/test_usd_words.py`**

```python
from decimal import Decimal
from tpv_auto.usd_words import usd_to_say_total

def test_historical_say_totals():
    assert usd_to_say_total(Decimal("3225.30")) == (
        "SAY TOTAL: US DOLLAR THREE THOUSAND TWO HUNDRED TWENTY FIVE AND THIRTY CENTS"
    )
    assert usd_to_say_total(Decimal("18713.83")) == (
        "SAY TOTAL: US DOLLAR EIGHTEEN THOUSAND SEVEN HUNDRED THIRTEEN AND EIGHTY THREE CENTS"
    )
    assert usd_to_say_total(Decimal("21939.13")) == (
        "SAY TOTAL: US DOLLAR TWENTY ONE THOUSAND NINE HUNDRED THIRTY NINE AND THIRTEEN CENTS"
    )
    assert usd_to_say_total(Decimal("1857.24")) == (
        "SAY TOTAL: US DOLLAR ONE THOUSAND EIGHT HUNDRED FIFTY SEVEN AND TWENTY FOUR CENTS"
    )

def test_zero_and_single_cents():
    assert usd_to_say_total(Decimal("1500.00")) == (
        "SAY TOTAL: US DOLLAR ONE THOUSAND FIVE HUNDRED ONLY"
    )
    assert usd_to_say_total(Decimal("100.01")) == (
        "SAY TOTAL: US DOLLAR ONE HUNDRED AND ONE CENT"
    )
```

- [ ] **Step 2: Run `pytest` via `uv` to verify failure**

Run: `uv run --project C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation pytest tests/test_usd_words.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'tpv_auto'`

- [ ] **Step 3: Implement `models.py` and `usd_to_say_total` in `usd_words.py`**

Use space-separated uppercase cardinal English words without hyphens (`TWENTY FIVE`, not `TWENTY-FIVE`) and without `"AND"` after `"HUNDRED"`, matching all historical `TPV-VM2612*` workbooks.

- [ ] **Step 4: Run `pytest` to verify PASS**

Run: `uv run --project C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation pytest tests/test_usd_words.py -v`
Expected: PASS (2 passed)

---

### Task 2: Input Readers, Carton Expansion, Tare Weight Rules & Cross-Validation

**Files:**
- Create: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\src\tpv_auto\readers.py`
- Test: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\tests\test_readers_and_packing.py`

**Interfaces:**
- Consumes: `MasterItem`, `WarehousePackItem`, `ChiTietLine`, `PackingListLine` from `tpv_auto.models`
- Produces:
  - `prepare_daily_filenames(day_dir: Path, delivery_date: date) -> dict[str, Path]`
  - `read_hang_xuat_quantities(path: Path) -> dict[str, int]`
  - `read_warehouse_packing(xlsm_path: Path) -> list[WarehousePackItem]`
  - `read_master_catalog(tong_hop_path: Path) -> dict[str, MasterItem]`
  - `validate_and_build_packing(hang_xuat: dict[str, int], pack_items: list[WarehousePackItem], catalog: dict[str, MasterItem]) -> tuple[list[ChiTietLine], list[PackingListLine]]`
  - `QuantityMismatchError` exception carrying structured per-part diffs

- [ ] **Step 1: Write failing tests in `tests/test_readers_and_packing.py`**

```python
from pathlib import Path
from decimal import Decimal
import pytest
from tpv_auto.readers import (
    read_hang_xuat_quantities,
    read_warehouse_packing,
    read_master_catalog,
    validate_and_build_packing,
    QuantityMismatchError,
)

def test_20261229_packing_expansion_and_tare_weights():
    day_dir = Path(r"D:\TPV\2026\202612\20261229")
    hx = read_hang_xuat_quantities(day_dir / "PIONEER TPV - hàng xuất 29.Dec.xlsx")
    pack = read_warehouse_packing(day_dir / "tpv 29.12.xlsm")
    cat = read_master_catalog(day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    chi_tiet, pl_lines = validate_and_build_packing(hx, pack, cat)

    assert sum(hx.values()) == 266_600
    assert len(pack) == 39
    assert len(chi_tiet) == 51  # 39 warehouse lines + 12 odd-box split lines
    assert sum(r.total_pcs for r in pl_lines) == 266_600
    assert sum(r.ctns for r in pl_lines) == 912
    assert len({r.pallet_no for r in pl_lines}) == 21
    assert sum(r.nw_kg for r in pl_lines) == Decimal("13043.93")
    assert sum(r.gw_kg for r in pl_lines) == Decimal("13720.43")

def test_mismatch_between_hang_xuat_and_warehouse_raises():
    day_dir = Path(r"D:\TPV\2026\202612\20261229")
    hx = read_hang_xuat_quantities(day_dir / "PIONEER TPV - hàng xuất 29.Dec.xlsx")
    hx["TYP7056-A/VI"] = 999
    pack = read_warehouse_packing(day_dir / "tpv 29.12.xlsm")
    cat = read_master_catalog(day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    with pytest.raises(QuantityMismatchError, match="TYP7056-A/VI"):
        validate_and_build_packing(hx, pack, cat)
```

- [ ] **Step 2: Run `pytest` to verify failure**

Run: `uv run --project C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation pytest tests/test_readers_and_packing.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'tpv_auto.readers'`

- [ ] **Step 3: Implement `readers.py`**

Implement:
- `prepare_daily_filenames`: locates `.Dec` or `DD.Mon` templates in `day_dir` and renames unnumbered `.Dec` templates to `<D>.<Mon>` (e.g., `30.Dec`).
- `read_hang_xuat_quantities`: reads `HÀNG GIAO DO` rows `4..`, evaluating column `C` (`SL giao thực tế`), falling back to column `B` if column `C` is formula `=B<r>` without cached value.
- `read_warehouse_packing`: reads `tpv DD.MM.xlsm` sheet `chi tiết` rows `3..`, forward-filling `Số Kiện` (column `A`) when blank on multi-item pallets, stopping when `Mã SP` (column `E`) is empty or `"0"`.
- `validate_and_build_packing`: checks every `Part No` exists in `catalog` and `sum_by_part(pack) == hang_xuat`; builds `ChiTietLine` (3 cases: full-only, full + yellow odd row, green odd-only row) and `PackingListLine` (adding `10.50` pallet weight ONLY on the first row of each `pallet_no`).

- [ ] **Step 4: Run `pytest` to verify PASS**

Run: `uv run --project C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation pytest tests/test_readers_and_packing.py -v`
Expected: PASS (2 passed)

---

### Task 3: Idempotent FIFO PO Allocator, Mixed `B`/`V` PO Splitter & Single-Lot Mode

**Files:**
- Create: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\src\tpv_auto\fifo_po.py`
- Test: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\tests\test_fifo_po.py`

**Interfaces:**
- Consumes: `PackingListLine`, `MasterItem`, `PoLineAllocation`, `DeclarationSet` from `tpv_auto.models`
- Produces:
  - `allocate_fifo_pos(po_rows: list[dict], needed_by_part: dict[str, int]) -> list[PoLineAllocation]`
  - `build_declaration_sets(invoice_base_no: str, allocations: list[PoLineAllocation], pl_lines: list[PackingListLine], catalog: dict[str, MasterItem]) -> list[DeclarationSet]`
  - `update_po_balance_workbook(po_balance_path: Path, delivery_date: date, needed_by_part: dict[str, int], backup_dir: Path) -> list[PoLineAllocation]`

- [ ] **Step 1: Write failing tests in `tests/test_fifo_po.py`**

```python
from datetime import date
from decimal import Decimal
from pathlib import Path
import shutil
import openpyxl
from tpv_auto.fifo_po import (
    allocate_fifo_pos,
    build_declaration_sets,
    update_po_balance_workbook,
)
from tpv_auto.models import MasterItem, PackingListLine

def test_mixed_b_and_v_lot_splits_fifo_po_mid_line():
    po_rows = [
        {"po_num": "PO1", "item": "PART-X", "balance": 1000},
        {"po_num": "PO2", "item": "PART-X", "balance": 2000},
    ]
    allocs = allocate_fifo_pos(po_rows, {"PART-X": 2500})
    cat = {"PART-X": MasterItem("PART-X", "YOKE", "10*10", Decimal("100"), Decimal("0.2000"), 100)}
    pl = [
        PackingListLine(1, True, "PART-X", "YOKE", "B04/LOT1", "10*10", 15, 1500, Decimal("150.00"), Decimal("168.00"), "100PCS/CTN*15", Decimal("100")),
        PackingListLine(2, True, "PART-X", "YOKE", "V/LOT2", "10*10", 10, 1000, Decimal("100.00"), Decimal("115.50"), "100PCS/CTN*10", Decimal("100")),
    ]
    sets = build_declaration_sets("TPV-VM261230", allocs, pl, cat)
    assert [s.suffix for s in sets] == ["-1", "-2"]
    assert [(a.po_num, a.qty_pcs) for a in sets[0].po_allocations] == [("PO1", 1000), ("PO2", 500)]
    assert [(a.po_num, a.qty_pcs) for a in sets[1].po_allocations] == [("PO2", 1000)]

def test_single_lot_type_keeps_unsuffixed_invoice_no():
    po_rows = [{"po_num": "PO1", "item": "PART-X", "balance": 1000}]
    allocs = allocate_fifo_pos(po_rows, {"PART-X": 1000})
    cat = {"PART-X": MasterItem("PART-X", "YOKE", "10*10", Decimal("100"), Decimal("0.2000"), 100)}
    pl = [
        PackingListLine(1, True, "PART-X", "YOKE", "V/LOT2", "10*10", 10, 1000, Decimal("100.00"), Decimal("115.50"), "100PCS/CTN*10", Decimal("100")),
    ]
    sets = build_declaration_sets("TPV-VM261230", allocs, pl, cat)
    assert len(sets) == 1
    assert sets[0].suffix == ""
    assert sets[0].invoice_no == "TPV-VM261230"

def test_po_balance_update_is_idempotent_on_rerun_and_matches_20261229(tmp_path):
    po_copy = tmp_path / "PO balance 2026.xlsx"
    shutil.copy2(r"D:\TPV\PO balance 2026.xlsx", po_copy)
    from tpv_auto.readers import read_hang_xuat_quantities
    hx = read_hang_xuat_quantities(Path(r"D:\TPV\2026\202612\20261229\PIONEER TPV - hàng xuất 29.Dec.xlsx"))

    first = update_po_balance_workbook(po_copy, date(2026, 12, 29), hx, tmp_path / "backups")
    second = update_po_balance_workbook(po_copy, date(2026, 12, 29), hx, tmp_path / "backups")
    assert len(first) == 43
    assert [(a.po_num, a.part_no, a.qty_pcs) for a in first] == [
        (a.po_num, a.part_no, a.qty_pcs) for a in second
    ]
```

- [ ] **Step 2: Run `pytest` to verify failure**

Run: `uv run --project C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation pytest tests/test_fifo_po.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'tpv_auto.fifo_po'`

- [ ] **Step 3: Implement `fifo_po.py`**

Key implementation details:
- In `update_po_balance_workbook`: locate the target `(month, day)` column in row 3 of `LỌC PO` in both the left balance-history block (`L..` before `CREATE_DATE`) and right shipped-history block (`Y..`). If not present, append/configure the next free column in both blocks. If the target date column ALREADY has non-empty values (a re-run of that date!), read pre-deduction balances from the immediately preceding date column (`col_idx - 1`) instead of column `J` (`BALANCE_QTY`), so re-running is 100% idempotent! Always write a timestamped backup to `backup_dir` before saving, and clear temporary rows in sheet `DO`.
- Raise `InsufficientPoBalanceError` if total PO balance for any `Part No` is less than `needed_by_part[part]`.

- [ ] **Step 4: Run `pytest` to verify PASS**

Run: `uv run --project C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation pytest tests/test_fifo_po.py -v`
Expected: PASS (3 passed)

---

### Task 4: Excel Workbook Builders (`Tổng hợp`, `List chứng từ & BBGN`, `XNK.xlsx`, `KHÁCH HÀNG.xlsx`) & WPS Stamped PDF Exporter

**Files:**
- Create: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\src\tpv_auto\workbook_builder.py`
- Create: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\src\tpv_auto\pdf_stamper.py`
- Create: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\src\tpv_auto\cli.py`
- Test: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\tests\test_e2e_20261229.py`

**Interfaces:**
- Consumes: `readers.py`, `fifo_po.py`, `usd_words.py`, `models.py`
- Produces:
  - `build_all_workbooks(day_dir: Path, delivery_date: date, doc_date: date, chi_tiet: list[ChiTietLine], pl_lines: list[PackingListLine], all_allocs: list[PoLineAllocation], decl_sets: list[DeclarationSet], catalog: dict[str, MasterItem], customer_template_path: Path) -> dict[str, Path]`
  - `stamp_and_export_pdf(khach_hang_xlsx: Path, dau_xlsx: Path, pdf_out: Path, split_mode: bool) -> Path`
  - `run_daily_pipeline(delivery_date: date, doc_date: date | None, tpv_root: Path, day_dir_override: Path | None, po_balance_override: Path | None, dry_run: bool) -> dict`

- [ ] **Step 1: Write failing E2E regression test `tests/test_e2e_20261229.py`**

Stage an isolated temp directory containing:
- Fresh template `30.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx` copied as `.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx` (plus any newer master rows from `29.Dec Tổng hợp`),
- `PIONEER TPV - hàng xuất 29.Dec.xlsx`,
- `tpv 29.12.xlsm`,
- Copy of `PO balance 2026.xlsx`.
Run `run_daily_pipeline(delivery_date=date(2026, 12, 29), doc_date=date(2026, 12, 23), ...)` against the temp directory and assert against the real reference files in `D:\TPV\2026\202612\20261229\`:
- `TPV-VM261229 XNK.xlsx` has exact 9 sheets (`Invoice`, `TPV-VM261229-1`, `TPV-VM261229-2`, `Packing list`, `Packing list-1`, `Packing list-2`, `SALES CONTRACT`, `SALES CONTRACT-1`, `SALES CONTRACT-2`); totals match `266,600 pcs` / `13,043.93 kg` / `21,939.13 USD` (total), `14,800 pcs` / `1,733.42 kg` / `1,819.42 kg GW` / `3,225.30 USD` / `3 PALLET` (`-1`), and `251,800 pcs` / `11,310.51 kg` / `11,901.01 kg GW` / `18,713.83 USD` / `18 PALLET` (`-2`).
- `TPV-VM261229 KHÁCH HÀNG.xlsx` has Seller = `YOKEWIN CORPORATION LIMITED`, Buyer = `TOHOKU PIONEER VIET NAM CO.,LTD`, Deliverer = `VIET NAM VONMAX INDUSTRIAL CO.,LIMITED`, 9-column Invoices (`A..I`), `LUONG XUAN VINH` on Sales Contracts, and zero `#REF!`/`#N/A` cells.
- `TPV-VM261229.pdf` exists, has 7 pages (`pypdf.PdfReader`), and contains non-empty page content & embedded stamp images.

- [ ] **Step 2: Run `pytest` to verify failure**

Run: `uv run --project C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation pytest tests/test_e2e_20261229.py -v`
Expected: FAIL with `ModuleNotFoundError`

- [ ] **Step 3: Implement `workbook_builder.py`, `pdf_stamper.py`, and `cli.py`**

Key implementation details:
- Preserve exact row/column styles, borders, fonts, number formats, print areas, and column widths by cloning sheet templates from `DD.Dec Tổng hợp...xlsx` and `TPV-VM Khách hàng mẫu.xlsx` rather than building unstyled grids from scratch.
- Eliminate ALL external workbook formula references (`'[62]Tổng hợp'!`) in `XNK.xlsx` and `KHÁCH HÀNG.xlsx` by writing resolved `Part Name`, `TLĐ`, `Quantity(Kg)`, `Unit price/pcs` values directly while keeping self-contained `ROUND(H*G, 2)`, `M/E` (or `I/E`), and `SUM(...)` formulas!
- In `pdf_stamper.py`: open `.0 Dấu.xlsx` and `TPV-VM<YYMMDD> KHÁCH HÀNG.xlsx` in a headless WPS `Excel.Application` instance (`Visible = False`, `DisplayAlerts = False`), copy `Shape(1)` (circular blue Yokewin stamp + signature) onto a temporary workbook containing the 6 split sheets (or 3 sheets in single-lot mode), anchor the stamp directly beneath `(Signature and Stamp)` on Invoices/Packing Lists and beneath `SELLER (YOKEWIN)` on Sales Contracts, call `ExportAsFixedFormat(0, str(pdf_out))`, and ensure `Quit()` + `ReleaseComObject` in a `finally:` block so no orphan `et.exe` process remains.
- In `cli.py`: verify all 5 invariants from the Spec before returning exit code 0.

- [ ] **Step 4: Run full `pytest` suite to verify all unit + E2E tests PASS**

Run: `uv run --project C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation pytest -v`
Expected: PASS (all tests green, 0 orphan `et.exe` processes)

---

### Task 5: Global Antigravity Skill Creation & Subagent Verification (`writing-skills` TDD)

**Files:**
- Create: `C:\Users\VONMAX-KDPC03\.gemini\config\skills\tpv-customs-declaration\SKILL.md`

**Interfaces:**
- Consumes: `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation\src\tpv_auto\cli.py`
- Produces: Global Antigravity skill `tpv-customs-declaration` discoverable across all future sessions.

- [ ] **Step 1: RED — Run baseline subagent scenario WITHOUT the skill**

Dispatch a read-only `research` subagent with prompt: *"Người dùng nhắn: 'Làm chứng từ tờ khai TPV ngày 30/12'. Hãy cho biết bạn sẽ đọc file nào, chạy công cụ hay quy trình nào trên máy này để tạo bộ chứng từ."* Confirm baseline agent does NOT know about `tpv_auto.cli`, the `B*` (`-1`) / `V*` (`-2`) lot split, `10.50 kg` single-pallet tare rule, or `.0 Dấu.xlsx` stamp export.

- [ ] **Step 2: GREEN — Write `C:\Users\VONMAX-KDPC03\.gemini\config\skills\tpv-customs-declaration\SKILL.md`**

Frontmatter:
- `name: tpv-customs-declaration`
- `description: Use when the user asks to create, prepare, check, or re-run daily customs declaration documents, Invoice, Packing List, Sales Contract, PO balance FIFO deduction, or stamped PDF for PIONEER TPV (chứng từ tờ khai TPV, hàng xuất TPV, TPV-VM).`
Body:
- Prerequisite checklist (`PIONEER TPV - hàng xuất DD.Dec.xlsx` has quantities; `tpv DD.MM.xlsm` is in `D:\TPV\YYYY\YYYYMM\YYYYMMDD`).
- Exact `uv run --project "C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation" python -m tpv_auto.cli --date YYYY-MM-DD` command (plus `--doc-date`, `--dry-run` flags).
- Output checklist & error-handling playbook (e.g., what to tell the user if `QuantityMismatchError` or `InsufficientPoBalanceError` occurs).

- [ ] **Step 3: Verify GREEN with fresh subagent reading the skill**

Dispatch a fresh `research` subagent given the skill path and variation scenarios (normal day `30/12`, custom document date, and dry-run preview) to confirm 100% accurate command & edge-case handling; refactor any ambiguity in `SKILL.md` if found.

- [ ] **Step 4: Initialize git repo in `tpv-automation` and commit verified codebase**

Run: `git -C C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation init; git -C C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation add .; git -C C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation commit -m "feat: automated PIONEER TPV customs declaration generator"`
Expected: Clean git working tree (`git status --short` empty).
