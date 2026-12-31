from __future__ import annotations

from pathlib import Path
import posixpath
import xml.etree.ElementTree as ET
import zipfile
import openpyxl

_OOXML_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def hydrate_locked_default_row_heights(
    wb: openpyxl.Workbook,
    xlsx_path: Path,
) -> openpyxl.Workbook:
    """Materialize explicit row heights for OOXML rows with customHeight='1' and omitted 'ht'.

    When Microsoft Excel saves a row whose manually locked height equals
    ``sheetFormatPr/@defaultRowHeight`` (15.0 pt by default), it omits ``ht`` and writes
    ``<row r="N" customHeight="1">``. ``openpyxl`` ignores ``customHeight`` when ``ht`` is
    absent, dropping ``customHeight="1"`` on save and causing Excel / WPS Office to auto-fit
    the row (e.g. expanding merged title rows from 15 pt to 45 pt).
    """
    if not xlsx_path.is_file():
        return wb

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        names = set(zf.namelist())
        if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
            return wb

        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map: dict[str, str] = {}
        for el in rels_xml:
            rid = el.attrib.get("Id")
            tgt = el.attrib.get("Target")
            if not rid or not tgt:
                continue
            rel_map[rid] = (
                tgt.lstrip("/")
                if tgt.startswith("/")
                else posixpath.normpath(posixpath.join("xl", tgt))
            )

        wb_sheetnames = set(wb.sheetnames)
        for sh in wb_xml.findall(f".//{_OOXML_NS}sheet"):
            sname = sh.attrib.get("name")
            if not sname or sname not in wb_sheetnames:
                continue
            rid = next((v for k, v in sh.attrib.items() if k.endswith("}id")), None)
            if not rid or rid not in rel_map:
                continue
            member_path = rel_map[rid]
            if member_path not in names:
                continue

            sxml = ET.fromstring(zf.read(member_path))
            ws = wb[sname]
            sfp = sxml.find(f"{_OOXML_NS}sheetFormatPr")
            if sfp is not None and "defaultRowHeight" in sfp.attrib:
                default_ht = float(sfp.attrib["defaultRowHeight"])
            elif ws.sheet_format.defaultRowHeight is not None:
                default_ht = float(ws.sheet_format.defaultRowHeight)
            else:
                default_ht = 15.0

            for r_el in sxml.findall(f".//{_OOXML_NS}row"):
                if r_el.attrib.get("customHeight") in ("1", "true") and "ht" not in r_el.attrib:
                    r_attr = r_el.attrib.get("r")
                    if r_attr and r_attr.isdigit():
                        ws.row_dimensions[int(r_attr)].height = default_ht

    return wb


def load_workbook_preserving_row_heights(
    filename: Path | str,
    *args,
    **kwargs,
) -> openpyxl.Workbook:
    """Load an openpyxl Workbook while preserving locked default-height rows for mutable saves."""
    wb = openpyxl.load_workbook(filename, *args, **kwargs)
    if not kwargs.get("read_only", False) and not kwargs.get("data_only", False):
        if isinstance(filename, (str, Path)):
            hydrate_locked_default_row_heights(wb, Path(filename))
    return wb
