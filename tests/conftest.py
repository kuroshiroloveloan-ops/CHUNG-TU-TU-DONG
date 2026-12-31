from __future__ import annotations

import inspect
import os
from pathlib import Path
import sys
import pytest


def _has_spreadsheet_com() -> bool:
    if sys.platform != "win32" or os.environ.get("TPV_SIMULATE_HEADLESS_CI") == "1":
        return False
    import winreg

    for prog_id in ("Ket.Application", "et.Application", "Excel.Application"):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id):
                return True
        except OSError:
            continue
    return False


_HAS_TPV_FIXTURES = (
    os.environ.get("TPV_SIMULATE_HEADLESS_CI") != "1" and Path(r"D:\TPV").is_dir()
)
_HAS_COM_OFFICE = _has_spreadsheet_com()


def pytest_collection_modifyitems(config, items):
    if _HAS_TPV_FIXTURES and _HAS_COM_OFFICE:
        return

    for item in items:
        try:
            fn_src = inspect.getsource(item.obj)
            mod_src = inspect.getsource(item.module) if item.module is not None else ""
        except OSError:
            continue

        needs_tpv = (
            r"D:\TPV" in fn_src
            or "D:/TPV" in fn_src
            or "_REAL_28DEC" in fn_src
            or "_REAL_29DEC" in fn_src
            or ("_copy_po_2026" in fn_src and r"D:\TPV" in mod_src)
            or ("isolated_day29" in fn_src and r"D:\TPV" in mod_src)
        )
        if not _HAS_TPV_FIXTURES and needs_tpv:
            item.add_marker(pytest.mark.skip(reason="Requires local D:\\TPV fixture directory"))
            continue

        needs_com = (
            (
                "recalculate_and_export_pdf(" in fn_src
                or "recalculate_workbooks(" in fn_src
                or "_make_recalculated_sample_source" in fn_src
                or "_stage_job_folder(" in fn_src
                or "staged_job_env" in getattr(item, "fixturenames", ())
                or "recalc_sample_source" in getattr(item, "fixturenames", ())
                or "/api/list-chung-tu/generate" in fn_src
            )
            and 'monkeypatch.setattr(sandbox_service, "recalculate_workbooks"' not in fn_src
        )
        if not _HAS_COM_OFFICE and needs_com:
            item.add_marker(pytest.mark.skip(reason="Requires Windows Excel or WPS Office COM"))
