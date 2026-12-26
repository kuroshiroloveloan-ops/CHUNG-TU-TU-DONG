from __future__ import annotations

from contextlib import contextmanager
import gc
from pathlib import Path
import shutil
import tempfile
import zipfile
import pythoncom
import win32com.client


def _resolve_stamp_png(tpv_root: Path, dau_xlsx: Path, scratch_dir: Path) -> Path:
    direct_png = tpv_root / "Chữ ký Yokewin.png"
    if direct_png.is_file():
        return direct_png
    if not dau_xlsx.is_file():
        raise FileNotFoundError(f"Neither {direct_png} nor {dau_xlsx} found for Yokewin stamp")
    out_png = scratch_dir / "yokewin_stamp.png"
    with zipfile.ZipFile(dau_xlsx) as zf:
        # image8.png is Picture 9 (Yokewin circular stamp + signature)
        target = "xl/media/image8.png"
        if target not in zf.namelist():
            pngs = sorted(n for n in zf.namelist() if n.startswith("xl/media/") and n.endswith(".png"))
            if not pngs:
                raise ValueError(f"No PNG images found inside {dau_xlsx}")
            target = pngs[-1]
        out_png.write_bytes(zf.read(target))
    return out_png


def _find_row_with_text(ws_com, col_idx: int, needle: str, start_row: int, max_row: int) -> int | None:
    needle_up = needle.upper()
    for r in range(start_row, max_row + 1):
        v = ws_com.Cells(r, col_idx).Value
        if v is not None and needle_up in str(v).upper():
            return r
    return None


def _prevent_footer_page_split(ws_com, keep_together_from_row: int, footer_end_row: int) -> None:
    """If an automatic horizontal page break cuts inside the footer/stamp block, break before keep_together_from_row."""
    if keep_together_from_row <= 2:
        return
    try:
        try:
            ws_com.Activate()
            ws_com.Parent.Windows(1).View = 2  # xlPageBreakPreview forces HPageBreaks computation
        except Exception:
            pass
        hbreaks = ws_com.HPageBreaks
        count = int(hbreaks.Count)
        for idx in range(1, count + 1):
            brk_row = int(hbreaks(idx).Location.Row)
            if keep_together_from_row < brk_row <= footer_end_row:
                hbreaks.Add(ws_com.Rows(keep_together_from_row))
                break
    except Exception:
        pass


_TARGET_STAMP_HEIGHT_PT = 175.0


def _place_stamp_on_sheet(ws_com, stamp_png: Path) -> None:
    sname = str(ws_com.Name)
    used_rows = int(ws_com.UsedRange.Rows.Count) + int(ws_com.UsedRange.Row) + 15

    if sname.upper().startswith("SALES CONTRACT"):
        sig_r = _find_row_with_text(ws_com, 1, "SELLER (YOKEWIN)", 20, used_rows)
        if sig_r is None:
            raise ValueError(f"Could not locate 'SELLER (YOKEWIN)' on sheet {sname}")
        _prevent_footer_page_split(ws_com, sig_r, sig_r + 14)
        top_cell = ws_com.Range(f"A{sig_r + 1}")
        bot_cell = ws_com.Range(f"A{sig_r + 13}")
        sig_rng = ws_com.Range(f"A{sig_r}:C{sig_r}")
        avail_h = max(float(bot_cell.Top) - float(top_cell.Top), 80.0)
        stamp_h = min(_TARGET_STAMP_HEIGHT_PT, avail_h * 0.72)
        top = float(top_cell.Top) + 6.0
        align_factor, x_nudge = 0.38, 0.0
    elif sname.upper().startswith("PACKING LIST"):
        sig2 = _find_row_with_text(ws_com, 7, "SIGNATURE AND STAMP", 22, used_rows)
        if sig2 is None:
            raise ValueError(f"Could not locate '(Signature and Stamp)' on sheet {sname}")
        tot_r = sig2 - 3
        keep_from = max(23, tot_r - 1) if tot_r > 23 else tot_r
        _prevent_footer_page_split(ws_com, keep_from, sig2 + 16)
        top_cell = ws_com.Range(f"G{sig2 + 1}")
        bot_cell = ws_com.Range(f"G{sig2 + 15}")
        sig_rng = ws_com.Range(f"G{sig2}:J{sig2}")
        avail_h = max(float(bot_cell.Top) - float(top_cell.Top), 80.0)
        stamp_h = min(_TARGET_STAMP_HEIGHT_PT, avail_h * 0.72)
        top = float(top_cell.Top) + 6.0
        align_factor, x_nudge = 0.50, 6.0
    else:
        # Commercial Invoice sheet ('Invoice' or 'TPV-VM<YYMMDD>-1' / '-2')
        sig2 = _find_row_with_text(ws_com, 4, "SIGNATURE AND STAMP", 22, used_rows)
        if sig2 is None:
            raise ValueError(f"Could not locate '(Signature and Stamp)' on sheet {sname}")
        tot_r = sig2 - 13
        keep_from = max(23, tot_r - 1) if tot_r > 23 else tot_r
        _prevent_footer_page_split(ws_com, keep_from, sig2 + 12)
        top_cell = ws_com.Range(f"D{sig2 + 1}")
        bot_cell = ws_com.Range(f"D{sig2 + 12}")
        sig_rng = ws_com.Range(f"D{sig2}:H{sig2}")
        avail_h = max(float(bot_cell.Top) - float(top_cell.Top), 80.0)
        stamp_h = min(_TARGET_STAMP_HEIGHT_PT, avail_h * 0.72)
        top = float(top_cell.Top) + 6.0
        align_factor, x_nudge = 0.50, 6.0

    pic = ws_com.Pictures().Insert(str(stamp_png))
    pic.Height = stamp_h
    stamp_w = float(pic.Width)
    pic.Left = float(sig_rng.Left) + max(0.0, (float(sig_rng.Width) - stamp_w) * align_factor) + x_nudge
    pic.Top = top
    del pic


@contextmanager
def _excel_session():
    pythoncom.CoInitialize()
    excel = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        for attr in ("AskToUpdateLinks", "EnableEvents"):
            try:
                setattr(excel, attr, False)
            except Exception:
                pass
        yield excel
    finally:
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
            del excel
        gc.collect()
        pythoncom.CoUninitialize()


def _recalc_open_workbooks(excel, workbooks_to_recalc: list[Path]) -> None:
    for wb_path in workbooks_to_recalc:
        wb_com = excel.Workbooks.Open(str(wb_path.resolve()))
        try:
            excel.CalculateFull()
            wb_com.Save()
        finally:
            wb_com.Close(False)
            del wb_com


def recalculate_workbooks(workbooks_to_recalc: list[Path]) -> None:
    if not workbooks_to_recalc:
        return
    with _excel_session() as excel:
        _recalc_open_workbooks(excel, workbooks_to_recalc)


def recalculate_and_export_pdf(
    workbooks_to_recalc: list[Path],
    bbgn_copy_pair: tuple[Path, Path] | None = None,
    khach_hang_xlsx: Path | None = None,
    tpv_root: Path | None = None,
    dau_xlsx: Path | None = None,
    pdf_out: Path | None = None,
    split_mode: bool = False,
) -> Path:
    if khach_hang_xlsx is None or tpv_root is None or dau_xlsx is None or pdf_out is None:
        raise ValueError("khach_hang_xlsx, tpv_root, dau_xlsx, and pdf_out are required")
    with tempfile.TemporaryDirectory(prefix="tpv_pdf_") as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)
        stamp_png = _resolve_stamp_png(tpv_root, dau_xlsx, tmp_dir)

        with _excel_session() as excel:
            # 1. Recalculate & persist cached formula results in generated .xlsx files
            _recalc_open_workbooks(excel, workbooks_to_recalc)

            if bbgn_copy_pair is not None:
                src_th, dst_bbgn = bbgn_copy_pair
                shutil.copy2(src_th, dst_bbgn)

            # 2. Open a temporary copy of KHÁCH HÀNG.xlsx, trim summary sheets if split_mode, stamp, export PDF
            temp_kh = tmp_dir / khach_hang_xlsx.name
            shutil.copy2(khach_hang_xlsx, temp_kh)

            wb_pdf = excel.Workbooks.Open(str(temp_kh.resolve()))
            try:
                if split_mode:
                    for summary_sheet in ("Invoice", "Packing list", "SALES CONTRACT"):
                        for i in range(wb_pdf.Sheets.Count, 0, -1):
                            if str(wb_pdf.Sheets(i).Name) == summary_sheet:
                                wb_pdf.Sheets(i).Delete()
                                break

                for i in range(1, wb_pdf.Sheets.Count + 1):
                    sh = wb_pdf.Sheets(i)
                    try:
                        _place_stamp_on_sheet(sh, stamp_png)
                    finally:
                        del sh

                tmp_pdf = tmp_dir / "stamped_export.pdf"
                # 0 = xlTypePDF
                wb_pdf.ExportAsFixedFormat(0, str(tmp_pdf.resolve()))
                pdf_out.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(tmp_pdf, pdf_out)
            finally:
                wb_pdf.Close(False)
                del wb_pdf

    return pdf_out
