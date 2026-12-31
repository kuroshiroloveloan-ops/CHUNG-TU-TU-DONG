import re
from pathlib import Path
from fastapi.testclient import TestClient

from tpv_auto.webapp.app import create_app


def test_frontend_slots_split_click_to_inspect_from_upload_buttons(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)
    res = client.get("/")
    assert res.status_code == 200
    html = res.text

    # 1. File 1, 2, 3 cards must NOT wrap cards in <label for="file-...">
    assert 'for="file-po-balance"' not in html
    assert 'for="file-warehouse"' not in html
    assert 'for="file-schedule"' not in html

    # 2. Dedicated inspect triggers for File 1, File 2, File 3
    for inspect_id in ("btn-inspect-po", "btn-inspect-warehouse", "btn-inspect-schedule"):
        assert f'id="{inspect_id}"' in html

    # 3. Dedicated upload / PO ledger action buttons
    for btn_id in (
        "btn-po-init",
        "btn-po-append",
        "btn-po-reconcile",
        "btn-upload-warehouse",
        "btn-upload-schedule",
    ):
        assert f'id="{btn_id}"' in html

    # 4. Native <dialog closedby="any"> modals without redundant role="dialog" or aria-modal
    for dlg_id in ("po-ledger-dialog", "warehouse-dialog", "schedule-dialog", "catalog-dialog"):
        assert f'id="{dlg_id}"' in html
    assert 'role="dialog"' not in html
    assert "aria-modal" not in html

    # 5. No nested <form> inside #generator-form
    gen_form_match = re.search(r'<form[^>]*id="generator-form"[^>]*>(.*?)</form>', html, flags=re.DOTALL)
    assert gen_form_match is not None
    assert "<form" not in gen_form_match.group(1)


def test_modal_css_prevents_table_flex_collapse_and_uses_native_confirm_dialog(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)
    html = client.get("/").text
    css = client.get("/static/styles.css").text
    js = client.get("/static/app.js").text

    assert 'id="po-confirm-init-dialog"' in html
    assert "window.confirm" not in js
    assert "toISOString().slice(0, 10)" not in js
    assert "min-block-size: 280px" in css
    assert "flex-shrink: 0" in css


def test_list_chung_tu_task_mode_ui_elements_present(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)
    html = client.get("/").text
    css = client.get("/static/styles.css").text
    js = client.get("/static/app.js").text

    # 1. Task mode switcher buttons & dedicated panels
    assert 'id="btn-mode-declaration"' in html
    assert 'id="btn-mode-list-ct"' in html
    assert 'id="task-panel-declaration"' in html
    assert 'id="task-panel-list-ct"' in html

    # 2. Dedicated form and controls inside #list-ct-form (not nested inside #generator-form)
    lct_form_match = re.search(r'<form[^>]*id="list-ct-form"[^>]*>(.*?)</form>', html, flags=re.DOTALL)
    assert lct_form_match is not None
    lct_form_html = lct_form_match.group(1)
    assert "<form" not in lct_form_html

    gen_form_match = re.search(r'<form[^>]*id="generator-form"[^>]*>(.*?)</form>', html, flags=re.DOTALL)
    assert gen_form_match is not None
    assert 'id="list-ct-form"' not in gen_form_match.group(1)

    for control_id in (
        "select-list-ct-job",
        "file-list-ct-source",
        "input-truck-info",
        "btn-generate-list-ct",
    ):
        assert f'id="{control_id}"' in lct_form_html

    # Source radio toggle for "job" vs "upload"
    assert re.search(r'type="radio"[^>]*value="job"', lct_form_html) is not None
    assert re.search(r'type="radio"[^>]*value="upload"', lct_form_html) is not None

    # Result download card & 1-click shortcut in #download-panel
    assert 'id="list-ct-result-box"' in html
    assert 'id="btn-goto-list-ct-current"' in html

    # 3. JS wiring to API contract, shortcut class, and truck info history badge
    assert "/api/list-chung-tu/generate" in js
    assert "btn-hist-list-ct" in js
    assert "list_chung_tu_truck_info" in js
    assert "task-switcher" in css


def test_ui_polish_scrollbar_unblocked_nowrap_pills_job_select_and_task_switcher(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)
    html = client.get("/").text
    css = client.get("/static/styles.css").text
    js = client.get("/static/app.js").text

    # 1. Tabpanels must NOT overlay hidden="until-found" on grid-area: 1 / 1 (blocks table horizontal scrollbar drag)
    assert 'hidden="until-found"' not in html
    assert 'setAttribute("hidden", "until-found")' not in js
    assert "grid-area: 1 / 1" not in css

    # 2. Pills must never wrap onto 2 lines (e.g. "Bước có / xe")
    pill_rule = re.search(r"\.pill\s*\{([^}]*)\}", css)
    assert pill_rule is not None
    assert "white-space: nowrap" in pill_rule.group(1)

    # 3. Task 2 job dropdown option label shows only batch + date (no total_pcs quantity)
    fn_match = re.search(r"function renderListCtJobOptions\b(.*?)function setTaskMode\b", js, flags=re.DOTALL)
    assert fn_match is not None
    assert "total_pcs" not in fn_match.group(1)

    # 4. Task switcher uses clean structured title + subtitle spans
    assert "task-switch-title" in html
    assert "task-switch-sub" in html


def test_frontend_guards_against_err_upload_file_changed_failed_to_fetch(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)
    js = client.get("/static/app.js").text

    # Must not serialize #generator-form via raw `new FormData(form)` (breaks with ERR_UPLOAD_FILE_CHANGED)
    assert "new FormData(form)" not in js
    assert "materializeUploadFile" in js
    assert "FILE_CHANGED_ON_DISK" in js
    assert "/api/desktop/pick-file" in js


def test_multi_truck_list_chung_tu_ui_controls_and_wiring(tmp_path: Path):
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "po_ledger",
    )
    client = TestClient(app)
    html = client.get("/").text
    css = client.get("/static/styles.css").text
    js = client.get("/static/app.js").text

    lct_form_match = re.search(r'<form[^>]*id="list-ct-form"[^>]*>(.*?)</form>', html, flags=re.DOTALL)
    assert lct_form_match is not None
    lct_form_html = lct_form_match.group(1)

    for elem_id in (
        "btn-pick-lct-source",
        "select-lct-truck-count",
        "lct-truck-count-pills",
        "btn-lct-add-truck",
        "lct-single-truck-wrap",
        "lct-multi-truck-wrap",
        "lct-pallet-summary-bar",
        "lct-pallet-chips-grid",
        "lct-multi-truck-rows",
    ):
        assert f'id="{elem_id}"' in lct_form_html

    assert "/api/list-chung-tu/inspect-pallets" in js
    assert "trucks_json" in js
    assert "btn-fill-remaining-pallets" in js
    assert ".lct-truck-row-card" in css
    assert ".lct-pallet-chip" in css
