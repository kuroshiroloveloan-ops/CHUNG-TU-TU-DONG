from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
import io
import json
import os
from pathlib import Path
import shutil
import zipfile

from fastapi.testclient import TestClient
import openpyxl
import pytest

from tpv_auto.fifo_po import allocate_fifo_pos, build_declaration_sets
from tpv_auto.models import ChiTietLine, PackingListLine
from tpv_auto.pdf_stamper import recalculate_and_export_pdf
from tpv_auto.readers import format_day_mon, read_master_catalog
from tpv_auto import sandbox_service
from tpv_auto.sandbox_service import DEFAULT_BUNDLED_DIR, execute_list_chung_tu_task
from tpv_auto.webapp.app import create_app
from tpv_auto.workbook_builder import build_all_workbooks

_FORMULA_ERRORS = ("#REF!", "#N/A", "#VALUE!", "#NAME?", "#DIV/0!", "Err:")


def _assert_no_formula_errors_bytes(xlsx_bytes: bytes, label: str) -> None:
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    try:
        for sname in wb.sheetnames:
            ws = wb[sname]
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    v = ws.cell(r, c).value
                    if isinstance(v, str) and any(err in v for err in _FORMULA_ERRORS):
                        raise AssertionError(
                            f"Formula error {v!r} in {label} [{sname}] R{r}C{c}"
                        )
    finally:
        wb.close()


def _stage_job_folder(jobs_root: Path, job_id: str, delivery_date: date) -> tuple[Path, Path]:
    job_dir = jobs_root / job_id
    out_dir = job_dir / "outputs"
    out_dir.mkdir(parents=True, exist_ok=True)

    tpl = DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx"
    catalog = read_master_catalog(tpl)
    part_b = "TYC1066-A/VI-02"
    part_v = "TYC7086-A/VI"
    master_b = catalog[part_b]
    master_v = catalog[part_v]

    day_mon = format_day_mon(delivery_date)
    tong_hop_out = out_dir / f"{day_mon} Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx"
    shutil.copy2(tpl, tong_hop_out)

    # Deliberately put part_v before part_b so warehouse order != A->Z order
    chi_tiet = [
        ChiTietLine(part_no=part_v, ctns=10, pcs_per_ctn_override=None, pallet_no=1, highlight_hex=None),
        ChiTietLine(part_no=part_b, ctns=10, pcs_per_ctn_override=None, pallet_no=2, highlight_hex=None),
    ]
    qty_b = 10 * master_b.std_pcs_per_ctn
    qty_v = 10 * master_v.std_pcs_per_ctn
    nw_b = (Decimal(qty_b) * master_b.unit_weight_g) / Decimal(1000)
    nw_v = (Decimal(qty_v) * master_v.unit_weight_g) / Decimal(1000)

    pl_lines = [
        PackingListLine(
            pallet_no=1,
            is_first_in_pallet=True,
            part_no=part_v,
            part_name=master_v.part_name,
            lot_no="V/5104-261019005",
            spec=master_v.spec,
            ctns=10,
            total_pcs=qty_v,
            nw_kg=nw_v,
            gw_kg=nw_v + Decimal("5.0") + Decimal("10.5"),
            remark=f"{master_v.std_pcs_per_ctn}PCS/CTN*10",
            unit_weight_g=master_v.unit_weight_g,
        ),
        PackingListLine(
            pallet_no=2,
            is_first_in_pallet=True,
            part_no=part_b,
            part_name=master_b.part_name,
            lot_no="B02/5104-251127003",
            spec=master_b.spec,
            ctns=10,
            total_pcs=qty_b,
            nw_kg=nw_b,
            gw_kg=nw_b + Decimal("5.0") + Decimal("10.5"),
            remark=f"{master_b.std_pcs_per_ctn}PCS/CTN*10",
            unit_weight_g=master_b.unit_weight_g,
        ),
    ]

    all_allocs = allocate_fifo_pos(
        [
            {"po_num": "186096001", "item": part_b, "balance": qty_b + 500},
            {"po_num": "186113601", "item": part_v, "balance": qty_v + 500},
        ],
        {part_b: qty_b, part_v: qty_v},
    )
    invoice_base_no = f"TPV-VM{delivery_date.strftime('%y%m%d')}"
    decl_sets = build_declaration_sets(invoice_base_no, all_allocs, pl_lines, catalog)

    wb_paths = build_all_workbooks(
        day_dir=out_dir,
        tong_hop_path=tong_hop_out,
        delivery_date=delivery_date,
        doc_date=date(2026, 12, 25),
        invoice_base_no=invoice_base_no,
        chi_tiet=chi_tiet,
        pl_lines=pl_lines,
        all_allocs=all_allocs,
        decl_sets=decl_sets,
        catalog=catalog,
    )

    pdf_out = out_dir / f"{invoice_base_no}.pdf"
    recalculate_and_export_pdf(
        workbooks_to_recalc=[
            wb_paths["tong_hop"],
            wb_paths["bbgn"],
            wb_paths["xnk"],
            wb_paths["khach_hang"],
        ],
        bbgn_copy_pair=None,
        khach_hang_xlsx=wb_paths["khach_hang"],
        tpv_root=DEFAULT_BUNDLED_DIR,
        dau_xlsx=DEFAULT_BUNDLED_DIR / ".0 Dấu.xlsx",
        pdf_out=pdf_out,
        split_mode=True,
    )

    po_out = out_dir / f"PO balance - da tru {delivery_date.strftime('%d.%m.%Y')}.xlsx"
    shutil.copy2(tpl, po_out)
    hx_out = out_dir / f"PIONEER TPV - hàng xuất {day_mon}.xlsx"
    shutil.copy2(DEFAULT_BUNDLED_DIR / "template_hang_xuat.xlsx", hx_out)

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

    manifest = {
        "ok": True,
        "job_id": job_id,
        "pdf_pages": 6,
        "zip_filename": zip_name,
        "zip_path": str(zip_path),
        "summary": {
            "delivery_date": delivery_date.isoformat(),
            "invoice_base_no": invoice_base_no,
            "total_pcs": qty_b + qty_v,
        },
        "files": [
            {
                "key": key,
                "label": label,
                "filename": fpath.name,
                "size_bytes": fpath.stat().st_size,
            }
            for key, label, fpath in ordered_files
        ],
    }
    (job_dir / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return job_dir, zip_path


def test_api_list_chung_tu_from_existing_job_updates_job_bbgn_and_zip(tmp_path: Path) -> None:
    jobs_root = tmp_path / "jobs"
    job_id = "20270105_120000_abcd1234"
    job_dir, zip_path = _stage_job_folder(jobs_root, job_id, date(2027, 1, 5))

    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=jobs_root,
        ledger_dir=tmp_path / "ledger",
    )
    client = TestClient(app)

    truck = "99F-00966     Mr Huy"
    resp = client.post(
        "/api/list-chung-tu/generate",
        data={"job_id": job_id, "truck_info": truck},
    )
    assert resp.status_code == 200, resp.text
    payload = resp.json()
    expected_name = "05.Jan List chứng từ & BBGN PIONEER TPV.xlsx"
    assert payload["ok"] is True
    assert payload["mode"] == "job"
    assert payload["job_id"] == job_id
    assert payload["filename"] == expected_name
    assert payload["truck_info"] == truck
    assert payload["download_url"] == f"/api/jobs/{job_id}/files/bbgn"

    r_dl = client.get(payload["download_url"])
    assert r_dl.status_code == 200
    _assert_no_formula_errors_bytes(r_dl.content, expected_name)

    wb_f = openpyxl.load_workbook(io.BytesIO(r_dl.content), data_only=False)
    wb_v = openpyxl.load_workbook(io.BytesIO(r_dl.content), data_only=True)
    try:
        assert wb_f.sheetnames == ["Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in", "bbgn "]
        ws_ct = wb_f["Chi tiết hàng XH hàng ngày"]
        assert ws_ct["A3"].value == "TYC1066-A/VI-02"
        assert ws_ct["A4"].value == "TYC7086-A/VI"
        assert ws_ct["I3"].value == truck
        assert ws_ct["I4"].value == truck
        assert wb_f["TPV phôi in"]["C2"].value == truck
        assert wb_f["TPV phôi in"]["E3"].value == "01"
        assert wb_f["TPV phôi in"]["F3"].value == "05"
        assert wb_f["bbgn "]["E3"].value == truck
        assert wb_f["bbgn "]["E40"].value == "=E3"
        assert wb_v["bbgn "]["E40"].value == truck
    finally:
        wb_f.close()
        wb_v.close()

    # Original tong_hop remains untouched with 7 sheets and blank truck fields
    tong_hop_path = job_dir / "outputs" / "05.Jan Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx"
    wb_th = openpyxl.load_workbook(tong_hop_path, data_only=False)
    try:
        assert len(wb_th.sheetnames) == 7
        assert wb_th["TPV phôi in"]["C2"].value is None
        assert wb_th["bbgn "]["E3"].value is None
    finally:
        wb_th.close()

    # Job ZIP archive includes the updated List chứng từ & BBGN file
    r_zip = client.get(f"/api/jobs/{job_id}/zip")
    assert r_zip.status_code == 200
    assert zip_path.is_file()
    with zipfile.ZipFile(io.BytesIO(r_zip.content), "r") as zf:
        assert len(zf.namelist()) == 7
        assert expected_name in zf.namelist()
        zip_bbgn_bytes = zf.read(expected_name)
    _assert_no_formula_errors_bytes(zip_bbgn_bytes, f"zip:{expected_name}")
    wb_z = openpyxl.load_workbook(io.BytesIO(zip_bbgn_bytes), data_only=False)
    try:
        assert wb_z.sheetnames == ["Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in", "bbgn "]
        assert wb_z["Chi tiết hàng XH hàng ngày"]["I3"].value == truck
        assert wb_z["TPV phôi in"]["C2"].value == truck
        assert wb_z["bbgn "]["E3"].value == truck
    finally:
        wb_z.close()

    # manifest.json and /api/jobs expose truck_info, list_chung_tu_truck_info & refreshed bbgn size_bytes
    manifest = json.loads((job_dir / "manifest.json").read_text(encoding="utf-8"))
    assert manifest["truck_info"] == truck
    assert manifest["list_chung_tu_truck_info"] == truck
    bbgn_entry = next(f for f in manifest["files"] if f["key"] == "bbgn")
    assert bbgn_entry["size_bytes"] == len(r_dl.content)

    r_jobs = client.get("/api/jobs")
    assert r_jobs.status_code == 200
    job_item = next(j for j in r_jobs.json()["jobs"] if j["job_id"] == job_id)
    assert job_item["list_chung_tu_truck_info"] == truck


def test_api_list_chung_tu_from_uploaded_file_derives_dd_mmm_filename(tmp_path: Path) -> None:
    jobs_root = tmp_path / "jobs"
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=jobs_root,
        ledger_dir=tmp_path / "ledger",
    )
    client = TestClient(app)

    upload_src = tmp_path / "random_input.xlsx"
    shutil.copy2(DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx", upload_src)
    wb_in = openpyxl.load_workbook(upload_src)
    try:
        wb_in["Chi tiết hàng XH hàng ngày"]["K1"].value = datetime(2027, 1, 5, 0, 0)
        wb_in["TPV phôi in"]["E3"].value = 1
        wb_in["TPV phôi in"]["F3"].value = 5
        wb_in["bbgn "]["D4"].value = datetime(2027, 1, 5, 0, 0)
        wb_in.save(upload_src)
    finally:
        wb_in.close()

    truck = "15C-888.99     Mr Tuấn"
    resp = client.post(
        "/api/list-chung-tu/generate",
        data={"truck_info": truck},
        files={
            "file": (
                "random_input.xlsx",
                upload_src.read_bytes(),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        },
    )
    assert resp.status_code == 200, resp.text
    payload = resp.json()
    expected_name = "05.Jan List chứng từ & BBGN PIONEER TPV.xlsx"
    assert payload["ok"] is True
    assert payload["mode"] == "upload"
    assert payload["filename"] == expected_name
    assert payload["truck_info"] == truck
    assert payload["download_url"] == f"/api/list-chung-tu/download/{payload['task_id']}"

    r_dl = client.get(payload["download_url"])
    assert r_dl.status_code == 200
    _assert_no_formula_errors_bytes(r_dl.content, expected_name)

    wb_f = openpyxl.load_workbook(io.BytesIO(r_dl.content), data_only=False)
    wb_v = openpyxl.load_workbook(io.BytesIO(r_dl.content), data_only=True)
    try:
        assert wb_f.sheetnames == ["Tổng hợp", "Chi tiết hàng XH hàng ngày", "TPV phôi in", "bbgn "]
        assert wb_f["Chi tiết hàng XH hàng ngày"]["I3"].value == truck
        assert wb_f["TPV phôi in"]["C2"].value == truck
        assert wb_f["TPV phôi in"]["E3"].value == "01"
        assert wb_f["TPV phôi in"]["F3"].value == "05"
        assert wb_f["bbgn "]["E3"].value == truck
        assert wb_f["bbgn "]["E40"].value == "=E3"
        assert wb_v["bbgn "]["E40"].value == truck
    finally:
        wb_f.close()
        wb_v.close()

    # Standalone uploads under _list_ct must not appear in /api/jobs
    r_jobs = client.get("/api/jobs")
    assert r_jobs.status_code == 200
    assert r_jobs.json()["jobs"] == []


def test_api_list_chung_tu_validation_errors(tmp_path: Path) -> None:
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "ledger",
    )
    client = TestClient(app)

    # Empty / whitespace truck_info -> 422 MISSING_TRUCK_INFO
    r_empty_truck = client.post(
        "/api/list-chung-tu/generate",
        data={"truck_info": "   ", "job_id": "some_job"},
    )
    assert r_empty_truck.status_code == 422
    assert r_empty_truck.json()["error_code"] == "MISSING_TRUCK_INFO"

    # Omitted truck_info -> 422 MISSING_TRUCK_INFO
    r_missing_truck = client.post(
        "/api/list-chung-tu/generate",
        data={"job_id": "some_job"},
    )
    assert r_missing_truck.status_code == 422
    assert r_missing_truck.json()["error_code"] == "MISSING_TRUCK_INFO"

    # Missing both job_id and file -> 400 MISSING_SOURCE
    r_no_src = client.post(
        "/api/list-chung-tu/generate",
        data={"truck_info": "99F-00966     Mr Huy"},
    )
    assert r_no_src.status_code == 400
    assert r_no_src.json()["error_code"] == "MISSING_SOURCE"

    # 0-byte uploaded file -> 400 MISSING_SOURCE or EMPTY_FILE
    r_zero = client.post(
        "/api/list-chung-tu/generate",
        data={"truck_info": "99F-00966     Mr Huy"},
        files={
            "file": (
                "empty.xlsx",
                b"",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        },
    )
    assert r_zero.status_code == 400
    assert r_zero.json()["error_code"] in ("MISSING_SOURCE", "EMPTY_FILE")

    # Path traversal job_id -> 400
    r_bad_job = client.post(
        "/api/list-chung-tu/generate",
        data={"truck_info": "99F-00966     Mr Huy", "job_id": "../secret"},
    )
    assert r_bad_job.status_code == 400

    # Non-existent job_id -> 404 JOB_NOT_FOUND
    r_missing_job = client.post(
        "/api/list-chung-tu/generate",
        data={"truck_info": "99F-00966     Mr Huy", "job_id": "does_not_exist_123"},
    )
    assert r_missing_job.status_code == 404
    assert r_missing_job.json()["error_code"] == "JOB_NOT_FOUND"

    # Invalid / missing task_id on download
    r_bad_task = client.get("/api/list-chung-tu/download/bad$task")
    assert r_bad_task.status_code == 400
    r_missing_task = client.get("/api/list-chung-tu/download/nonexistent_task_123")
    assert r_missing_task.status_code == 404


def test_api_list_chung_tu_prefers_uploaded_file_when_both_sent(tmp_path: Path) -> None:
    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "ledger",
    )
    client = TestClient(app)

    upload_src = tmp_path / "07.Jan_sample.xlsx"
    shutil.copy2(DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx", upload_src)
    wb_in = openpyxl.load_workbook(upload_src)
    try:
        wb_in["Chi tiết hàng XH hàng ngày"]["K1"].value = datetime(2027, 1, 7, 0, 0)
        wb_in["bbgn "]["D4"].value = datetime(2027, 1, 7, 0, 0)
        wb_in.save(upload_src)
    finally:
        wb_in.close()

    resp = client.post(
        "/api/list-chung-tu/generate",
        data={"truck_info": "99F-00966     Mr Huy", "job_id": "nonexistent_job_ignored"},
        files={
            "file": (
                "07.Jan_sample.xlsx",
                upload_src.read_bytes(),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        },
    )
    assert resp.status_code == 200, resp.text
    assert resp.json()["mode"] == "upload"
    assert resp.json()["filename"] == "07.Jan List chứng từ & BBGN PIONEER TPV.xlsx"


def test_api_list_chung_tu_missing_zip_member_leaves_bbgn_and_manifest_untouched(tmp_path: Path) -> None:
    jobs_root = tmp_path / "jobs"
    job_id = "20270105_120001_rollback"
    job_dir, zip_path = _stage_job_folder(jobs_root, job_id, date(2027, 1, 5))

    manifest_path = job_dir / "manifest.json"
    orig_manifest_bytes = manifest_path.read_bytes()
    orig_manifest = json.loads(orig_manifest_bytes.decode("utf-8"))
    bbgn_entry = next(f for f in orig_manifest["files"] if f["key"] == "bbgn")
    bbgn_path = job_dir / "outputs" / bbgn_entry["filename"]
    hang_xuat_entry = next(f for f in orig_manifest["files"] if f["key"] == "hang_xuat")
    (job_dir / "outputs" / hang_xuat_entry["filename"]).unlink()

    orig_bbgn_bytes = bbgn_path.read_bytes()
    orig_zip_bytes = zip_path.read_bytes()

    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=jobs_root,
        ledger_dir=tmp_path / "ledger",
    )
    client = TestClient(app)

    resp = client.post(
        "/api/list-chung-tu/generate",
        data={"job_id": job_id, "truck_info": "99F-00966     Mr Huy"},
    )
    assert resp.status_code == 422, resp.text
    assert resp.json()["ok"] is False

    assert bbgn_path.read_bytes() == orig_bbgn_bytes
    assert zip_path.read_bytes() == orig_zip_bytes
    assert manifest_path.read_bytes() == orig_manifest_bytes


def test_api_list_chung_tu_manifest_replace_failure_rolls_back_bbgn_and_zip(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    jobs_root = tmp_path / "jobs"
    job_id = "20270105_120002_manifest_fail"
    job_dir, zip_path = _stage_job_folder(jobs_root, job_id, date(2027, 1, 5))

    manifest_path = job_dir / "manifest.json"
    orig_manifest_bytes = manifest_path.read_bytes()
    orig_manifest = json.loads(orig_manifest_bytes.decode("utf-8"))
    bbgn_entry = next(f for f in orig_manifest["files"] if f["key"] == "bbgn")
    bbgn_path = job_dir / "outputs" / bbgn_entry["filename"]
    orig_bbgn_bytes = bbgn_path.read_bytes()
    orig_zip_bytes = zip_path.read_bytes()

    real_replace = os.replace
    calls = 0

    def flaky_replace(src: str | os.PathLike[str], dst: str | os.PathLike[str]) -> None:
        nonlocal calls
        calls += 1
        if calls == 3:
            assert Path(dst) == manifest_path
            raise OSError("Simulated manifest commit failure")
        real_replace(src, dst)

    monkeypatch.setattr(sandbox_service.os, "replace", flaky_replace)

    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=jobs_root,
        ledger_dir=tmp_path / "ledger",
    )
    client = TestClient(app)

    resp = client.post(
        "/api/list-chung-tu/generate",
        data={"job_id": job_id, "truck_info": "99F-00966     Mr Huy"},
    )
    assert resp.status_code >= 400, resp.text
    assert resp.json()["ok"] is False
    assert calls == 5
    assert bbgn_path.read_bytes() == orig_bbgn_bytes
    assert zip_path.read_bytes() == orig_zip_bytes
    assert manifest_path.read_bytes() == orig_manifest_bytes


def test_execute_list_chung_tu_rollback_ignores_zip_restore_oserror(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    jobs_root = tmp_path / "jobs"
    job_id = "20270105_120003_zip_restore_err"
    job_dir = jobs_root / job_id
    out_dir = job_dir / "outputs"
    out_dir.mkdir(parents=True, exist_ok=True)

    bbgn_path = out_dir / "05.Jan List chứng từ & BBGN PIONEER TPV.xlsx"
    shutil.copy2(DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx", bbgn_path)
    zip_name = "TPV-VM270105_Bo_Chung_Tu.zip"
    zip_path = job_dir / zip_name
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.write(bbgn_path, arcname=bbgn_path.name)

    manifest_path = job_dir / "manifest.json"
    manifest = {
        "ok": True,
        "job_id": job_id,
        "zip_filename": zip_name,
        "files": [
            {
                "key": "bbgn",
                "label": "List Chứng từ & BBGN",
                "filename": bbgn_path.name,
                "size_bytes": bbgn_path.stat().st_size,
            }
        ],
    }
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    orig_bbgn_bytes = bbgn_path.read_bytes()
    orig_manifest_bytes = manifest_path.read_bytes()

    real_replace = os.replace
    calls = 0

    def flaky_replace(src: str | os.PathLike[str], dst: str | os.PathLike[str]) -> None:
        nonlocal calls
        calls += 1
        if calls == 3:
            assert Path(dst) == manifest_path
            raise OSError("manifest commit failed")
        if calls == 4:
            assert Path(dst) == zip_path
            raise OSError("zip locked during rollback")
        real_replace(src, dst)

    monkeypatch.setattr(sandbox_service, "recalculate_workbooks", lambda _: None)
    monkeypatch.setattr(sandbox_service.os, "replace", flaky_replace)

    with pytest.raises(OSError, match="manifest commit failed"):
        execute_list_chung_tu_task(
            truck_info="99F-00966     Mr Huy",
            job_id=job_id,
            jobs_root=jobs_root,
        )

    assert calls == 5
    assert bbgn_path.read_bytes() == orig_bbgn_bytes
    assert manifest_path.read_bytes() == orig_manifest_bytes


def test_api_list_chung_tu_inspect_pallets_and_multi_truck_job_mode(tmp_path: Path) -> None:
    jobs_root = tmp_path / "jobs"
    job_id = "20270105_120010_multitruck"
    job_dir, zip_path = _stage_job_folder(jobs_root, job_id, date(2027, 1, 5))

    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=jobs_root,
        ledger_dir=tmp_path / "ledger",
    )
    client = TestClient(app)

    r_insp = client.post("/api/list-chung-tu/inspect-pallets", data={"job_id": job_id})
    assert r_insp.status_code == 200, r_insp.text
    insp = r_insp.json()
    assert insp["ok"] is True
    assert insp["total_pallets"] == 2
    assert insp["total_ctns"] == 20
    assert [p["pallet_no"] for p in insp["pallets"]] == [1, 2]

    trucks_payload = [
        {"truck_info": "99H-04800     Mr Dũng", "pallets": "2"},
        {"truck_info": "99H-18761      Mr Huy", "pallets": "1"},
    ]
    r_gen = client.post(
        "/api/list-chung-tu/generate",
        data={
            "job_id": job_id,
            "trucks_json": json.dumps(trucks_payload, ensure_ascii=False),
        },
    )
    assert r_gen.status_code == 200, r_gen.text
    gen = r_gen.json()
    assert gen["ok"] is True
    assert gen["truck_count"] == 2
    assert gen["truck_info"] == "2 xe: Dũng (1P) · Huy (1P)"

    r_dl = client.get(gen["download_url"])
    assert r_dl.status_code == 200
    _assert_no_formula_errors_bytes(r_dl.content, gen["filename"])

    wb_v = openpyxl.load_workbook(io.BytesIO(r_dl.content), data_only=True)
    try:
        assert wb_v.sheetnames == [
            "Tổng hợp",
            "Chi tiết hàng XH",
            "Chi tiết hàng XH Dũng",
            "TPV phôi in Dũng",
            "bbgn Dũng",
            "Chi tiết hàng XH Huy",
            "TPV phôi in Huy",
            "bbgn Huy",
        ]
        assert wb_v["bbgn Dũng"]["E18"].value == "1 pallet gỗ"
        assert wb_v["bbgn Huy"]["E18"].value == "1 pallet gỗ"
        assert wb_v["TPV phôi in Dũng"]["F42"].value == 10
        assert wb_v["TPV phôi in Huy"]["F42"].value == 10
    finally:
        wb_v.close()

    # ZIP archive updated with the 8-sheet multi-truck workbook
    with zipfile.ZipFile(zip_path, "r") as zf:
        z_wb = openpyxl.load_workbook(io.BytesIO(zf.read(gen["filename"])), data_only=False)
        try:
            assert len(z_wb.sheetnames) == 8
        finally:
            z_wb.close()

    # /api/jobs and re-inspection expose saved multi-truck assignments
    r_jobs = client.get("/api/jobs")
    job_item = next(j for j in r_jobs.json()["jobs"] if j["job_id"] == job_id)
    assert job_item["list_chung_tu_truck_count"] == 2
    assert len(job_item["list_chung_tu_trucks"]) == 2

    r_insp2 = client.post("/api/list-chung-tu/inspect-pallets", data={"job_id": job_id})
    assert r_insp2.status_code == 200
    assert r_insp2.json()["saved_truck_count"] == 2
    assert r_insp2.json()["saved_trucks"][0]["driver_name"] == "Dũng"
    assert r_insp2.json()["saved_trucks"][0]["pallets"] == [2]
    assert os.path.isdir(job_dir)


def test_api_list_chung_tu_multi_truck_token_upload_and_validation_errors(tmp_path: Path) -> None:
    upload_src = tmp_path / "08.Jan_multi.xlsx"
    shutil.copy2(DEFAULT_BUNDLED_DIR / "template_tong_hop.xlsx", upload_src)
    wb_in = openpyxl.load_workbook(upload_src)
    try:
        wb_in["Chi tiết hàng XH hàng ngày"]["K1"].value = datetime(2027, 1, 8, 0, 0)
        wb_in["bbgn "]["D4"].value = datetime(2027, 1, 8, 0, 0)
        wb_in.save(upload_src)
    finally:
        wb_in.close()

    app = create_app(
        bundled_dir=tmp_path / "bundled",
        jobs_root=tmp_path / "jobs",
        ledger_dir=tmp_path / "ledger",
        pick_file_callback=lambda slot: upload_src,
    )
    client = TestClient(app)

    r_pick = client.post("/api/desktop/pick-file", data={"slot": "list_ct_source"})
    assert r_pick.status_code == 200
    tok = r_pick.json()["token"]

    r_insp = client.post("/api/list-chung-tu/inspect-pallets", data={"file_token": tok})
    assert r_insp.status_code == 200, r_insp.text
    total_p = r_insp.json()["total_pallets"]
    assert total_p == 21

    # Missing truck_info on Truck 2 -> 422 MISSING_TRUCK_INFO
    r_miss_trk = client.post(
        "/api/list-chung-tu/generate",
        data={
            "file_token": tok,
            "trucks_json": json.dumps(
                [
                    {"truck_info": "99H-04800 Mr Dũng", "pallets": "1-10"},
                    {"truck_info": "   ", "pallets": "11-21"},
                ]
            ),
        },
    )
    assert r_miss_trk.status_code == 422
    assert r_miss_trk.json()["error_code"] == "MISSING_TRUCK_INFO"

    # Overlapping pallets -> 422 INVALID_TRUCK_PALLETS
    r_dup = client.post(
        "/api/list-chung-tu/generate",
        data={
            "file_token": tok,
            "trucks_json": json.dumps(
                [
                    {"truck_info": "99H-04800 Mr Dũng", "pallets": "1-12"},
                    {"truck_info": "99H-18761 Mr Huy", "pallets": "12-21"},
                ]
            ),
        },
    )
    assert r_dup.status_code == 422
    assert r_dup.json()["error_code"] == "INVALID_TRUCK_PALLETS"

    # Unassigned pallets -> 422 INVALID_TRUCK_PALLETS
    r_unassigned = client.post(
        "/api/list-chung-tu/generate",
        data={
            "file_token": tok,
            "trucks_json": json.dumps(
                [
                    {"truck_info": "99H-04800 Mr Dũng", "pallets": "1-10"},
                    {"truck_info": "99H-18761 Mr Huy", "pallets": "11-20"},
                ]
            ),
        },
    )
    assert r_unassigned.status_code == 422
    assert r_unassigned.json()["error_code"] == "INVALID_TRUCK_PALLETS"

    # Valid 2-truck generation via file_token
    r_ok = client.post(
        "/api/list-chung-tu/generate",
        data={
            "file_token": tok,
            "trucks_json": json.dumps(
                [
                    {"truck_info": "99H-04800 Mr Dũng", "pallets": "2, 6-10, 14-21"},
                    {"truck_info": "99H-18761 Mr Huy", "pallets": "13+5+3+1+4+11+12"},
                ]
            ),
        },
    )
    assert r_ok.status_code == 200, r_ok.text
    ok_data = r_ok.json()
    assert ok_data["filename"] == "08.Jan List chứng từ & BBGN PIONEER TPV.xlsx"
    assert ok_data["truck_count"] == 2
    r_file = client.get(ok_data["download_url"])
    assert r_file.status_code == 200
    _assert_no_formula_errors_bytes(r_file.content, ok_data["filename"])
