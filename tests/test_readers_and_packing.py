from datetime import date
from decimal import Decimal
from pathlib import Path
import openpyxl
import pytest

from tpv_auto.models import WarehousePackItem
from tpv_auto.readers import (
    QuantityMismatchError,
    UnknownPartError,
    prepare_daily_filenames,
    read_hang_xuat_quantities,
    read_master_catalog,
    read_warehouse_packing,
    validate_and_build_packing,
)


def test_20261229_packing_expansion_and_tare_weights():
    day_dir = Path(r"D:\TPV\2026\202612\20261229")
    hx = read_hang_xuat_quantities(day_dir / "PIONEER TPV - hàng xuất 29.Dec.xlsx")
    pack = read_warehouse_packing(day_dir / "tpv 29.12.xlsm")
    cat = read_master_catalog(day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    chi_tiet, pl_lines = validate_and_build_packing(hx, pack, cat)

    assert len(hx) == 26
    assert sum(hx.values()) == 266_600
    assert len(pack) == 39
    assert len(chi_tiet) == 51
    assert sum(r.total_pcs for r in pl_lines) == 266_600
    assert sum(r.ctns for r in pl_lines) == 912
    assert len({r.pallet_no for r in pl_lines}) == 21
    assert sum(1 for r in pl_lines if r.is_first_in_pallet) == 21
    assert sum(r.nw_kg for r in pl_lines).quantize(Decimal("0.01")) == Decimal("13043.93")
    assert sum(r.gw_kg for r in pl_lines).quantize(Decimal("0.01")) == Decimal("13720.43")


def test_odd_only_and_full_plus_odd_expansion():
    day_dir = Path(r"D:\TPV\2026\202612\20261229")
    cat = read_master_catalog(day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    part = "TYP7056-A/VI"
    std = cat[part].std_pcs_per_ctn
    pack = [
        WarehousePackItem(1, part, "V/LOT1", 2, std, 50, 1, 3, 2 * std + 50),
        WarehousePackItem(1, part, "V/LOT2", 0, std, 100, 1, 1, 100),
    ]
    hx = {part: 2 * std + 150}
    chi_tiet, pl_lines = validate_and_build_packing(hx, pack, cat)

    assert len(chi_tiet) == 3
    assert (chi_tiet[0].ctns, chi_tiet[0].pcs_per_ctn_override, chi_tiet[0].highlight_hex) == (2, None, None)
    assert (chi_tiet[1].ctns, chi_tiet[1].pcs_per_ctn_override, chi_tiet[1].highlight_hex) == (1, 50, "FFFF00")
    assert (chi_tiet[2].ctns, chi_tiet[2].pcs_per_ctn_override, chi_tiet[2].highlight_hex) == (1, 100, "92D050")

    assert pl_lines[0].is_first_in_pallet is True
    assert pl_lines[0].remark == f"{std}PCS/CTN*2+50PCS/CTN*1"
    assert pl_lines[1].is_first_in_pallet is False
    assert pl_lines[1].remark == "100PCS/CTN*1"
    # Second line on same pallet must NOT add 10.50 kg pallet tare
    assert pl_lines[1].gw_kg - pl_lines[1].nw_kg == Decimal("0.50")


def test_mismatch_between_hang_xuat_and_warehouse_raises():
    day_dir = Path(r"D:\TPV\2026\202612\20261229")
    hx = read_hang_xuat_quantities(day_dir / "PIONEER TPV - hàng xuất 29.Dec.xlsx")
    hx["TYP7056-A/VI"] = 999
    pack = read_warehouse_packing(day_dir / "tpv 29.12.xlsm")
    cat = read_master_catalog(day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    with pytest.raises(QuantityMismatchError, match="TYP7056-A/VI"):
        validate_and_build_packing(hx, pack, cat)


def test_unknown_part_raises():
    day_dir = Path(r"D:\TPV\2026\202612\20261229")
    hx = {"UNKNOWN-999": 100}
    pack = [WarehousePackItem(1, "UNKNOWN-999", "V/1", 1, 100, 0, 0, 1, 100)]
    cat = read_master_catalog(day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    with pytest.raises(UnknownPartError, match="UNKNOWN-999"):
        validate_and_build_packing(hx, pack, cat)


def test_prepare_daily_filenames_renames_unnumbered_templates(tmp_path):
    (tmp_path / ".Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx").write_bytes(b"1")
    (tmp_path / "PIONEER TPV - hàng xuất .Dec.xlsx").write_bytes(b"2")
    (tmp_path / "Biên bản giao hàng Vonmax .Dec.xlsx").write_bytes(b"3")
    (tmp_path / "tpv 30.12.xlsm").write_bytes(b"4")

    paths = prepare_daily_filenames(tmp_path, date(2026, 12, 30))
    assert paths["tong_hop"].name == "30.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx"
    assert paths["hang_xuat"].name == "PIONEER TPV - hàng xuất 30.Dec.xlsx"
    assert paths["bbgh"].name == "Biên bản giao hàng Vonmax 30.Dec.xlsx"
    assert paths["warehouse_xlsm"].name == "tpv 30.12.xlsm"
    assert all(p.exists() for p in paths.values())


def test_prepare_daily_filenames_dry_run_does_not_rename(tmp_path):
    orig = tmp_path / ".Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx"
    orig.write_bytes(b"1")
    (tmp_path / "PIONEER TPV - hàng xuất .Dec.xlsx").write_bytes(b"2")
    (tmp_path / "tpv 30.12.xlsm").write_bytes(b"4")

    paths = prepare_daily_filenames(tmp_path, date(2026, 12, 30), allow_rename=False)
    assert paths["tong_hop"] == orig
    assert orig.exists()
    assert not (tmp_path / "30.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx").exists()


def test_empty_hang_xuat_raises_dedicated_error():
    from tpv_auto.readers import EmptyHangXuatError

    day_dir = Path(r"D:\TPV\2026\202612\20261229")
    pack = read_warehouse_packing(day_dir / "tpv 29.12.xlsm")
    cat = read_master_catalog(day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    with pytest.raises(EmptyHangXuatError):
        validate_and_build_packing({}, pack, cat)


def test_warehouse_std_pcs_override_propagates_to_chi_tiet():
    day_dir = Path(r"D:\TPV\2026\202612\20261229")
    cat = read_master_catalog(day_dir / "29.Dec Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx")
    part = "TYP7056-A/VI"  # catalog std is 3500
    pack = [WarehousePackItem(1, part, "V/LOT1", 2, 2000, 0, 0, 2, 4000)]
    chi_tiet, pl_lines = validate_and_build_packing({part: 4000}, pack, cat)
    assert chi_tiet[0].pcs_per_ctn_override == 2000
    assert pl_lines[0].total_pcs == 4000


def test_hang_xuat_blank_col_c_is_zero_and_uncalculated_custom_formula_raises(tmp_path):
    p = tmp_path / "PIONEER TPV - hàng xuất 30.Dec.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "HÀNG GIAO DO"
    ws["A3"], ws["B3"], ws["C3"] = "Part No", "DO plan", "SL giao thực tế"
    # Row 4: col B has planned 500, but col C was deliberately cleared -> must NOT fall back to 500
    ws["A4"], ws["B4"], ws["C4"] = "TYP7056-A/VI", 500, None
    # Row 5: col C is normal =B5 -> falls back to B5 (300)
    ws["A5"], ws["B5"], ws["C5"] = "TYL7199-B/VI", 300, "=B5"
    wb.save(p)
    wb.close()

    res = read_hang_xuat_quantities(p)
    assert res == {"TYL7199-B/VI": 300}

    # Uncalculated non-=B<r> formula in col C must raise ValueError rather than silently taking col B
    wb2 = openpyxl.load_workbook(p)
    wb2["HÀNG GIAO DO"]["C4"] = "=B4+100"
    wb2.save(p)
    wb2.close()
    with pytest.raises(ValueError, match="uncalculated formula"):
        read_hang_xuat_quantities(p)
