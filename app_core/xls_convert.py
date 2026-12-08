"""Old Excel (.xls) -> .xlsx, inside the app, so every reader after the upload only has to deal with .xlsx.

No Streamlit in here. Tries, in this order, until one works:
  1. xlrd            (in requirements.txt)           values are copied into a new .xlsx
  2. python-calamine (optional: pip install python-calamine)   same, if you prefer it
  3. LibreOffice     (only if `soffice` is installed on the machine)   keeps the formatting too
  4. built-in reader (app_core/xls_reader.py, pure Python, nothing to install)   text, numbers, dates, formula results
If none works, ConvertError says what was tried, so the person sees why instead of a bare 'failed'."""
import datetime as dt
import os
import shutil
import subprocess
import tempfile
from io import BytesIO

import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


class ConvertError(ValueError):
    """The message is safe to show to the person."""


def _put(ws, r, c, v):
    """One value into the new sheet. Text that starts with '=' stays text (it must never become a formula)."""
    if isinstance(v, str):
        v = ILLEGAL_CHARACTERS_RE.sub("", v)
        cell = ws.cell(r, c, value=v)
        if v.startswith("="):
            cell.data_type = "s"
    elif v is not None and v != "":
        ws.cell(r, c, value=v)


def _save(wb):
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _via_xlrd(path):
    import xlrd
    book = xlrd.open_workbook(path)
    out = openpyxl.Workbook()
    out.remove(out.active)
    for sh in book.sheets():
        ws = out.create_sheet(sh.name[:31] or "Sheet")
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                t, v = cell.ctype, cell.value
                if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                    continue
                if t == xlrd.XL_CELL_DATE:
                    try:
                        v = xlrd.xldate.xldate_as_datetime(v, book.datemode)
                    except Exception:
                        pass
                elif t == xlrd.XL_CELL_BOOLEAN:
                    v = bool(v)
                _put(ws, r + 1, c + 1, v)
        if getattr(sh, "visibility", 0):
            ws.sheet_state = "hidden"
    if not out.worksheets:
        raise ConvertError("the workbook has no sheets")
    out.active = next((i for i, w in enumerate(out.worksheets) if w.sheet_state == "visible"), 0)
    return _save(out)


def _via_calamine(path):
    from python_calamine import CalamineWorkbook
    book = CalamineWorkbook.from_path(path)
    out = openpyxl.Workbook()
    out.remove(out.active)
    for name in book.sheet_names:
        ws = out.create_sheet(name[:31] or "Sheet")
        for r, row in enumerate(book.get_sheet_by_name(name).to_python(), start=1):
            for c, v in enumerate(row, start=1):
                if isinstance(v, (dt.datetime, dt.date, dt.time, int, float, bool, str)):
                    _put(ws, r, c, v)
    if not out.worksheets:
        raise ConvertError("the workbook has no sheets")
    return _save(out)


def _via_soffice(path):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise ConvertError("LibreOffice (soffice) is not installed")
    with tempfile.TemporaryDirectory() as tmp:
        profile = os.path.join(tmp, "profile")
        outdir = os.path.join(tmp, "out")
        os.makedirs(outdir)
        try:
            subprocess.run([exe, f"-env:UserInstallation=file://{profile}", "--headless", "--convert-to", "xlsx",
                            "--outdir", outdir, path], check=True, capture_output=True, timeout=120)
        except subprocess.TimeoutExpired:
            raise ConvertError("LibreOffice took too long") from None
        except subprocess.CalledProcessError as e:
            raise ConvertError(f"LibreOffice failed ({(e.stderr or b'').decode(errors='replace').strip()[:120]})") from None
        res = os.path.join(outdir, os.path.splitext(os.path.basename(path))[0] + ".xlsx")
        if not os.path.exists(res):
            raise ConvertError("LibreOffice produced no file")
        with open(res, "rb") as f:
            return f.read()


def _via_builtin(path):
    from .xls_reader import XlsError, read_xls
    with open(path, "rb") as f:
        data = f.read()
    try:
        sheets = read_xls(data)
    except XlsError as e:
        raise ConvertError(str(e)) from None
    except Exception:                                    # damaged or unusual file
        raise ConvertError("not a readable Excel 97-2003 file") from None
    out = openpyxl.Workbook()
    out.remove(out.active)
    for name, visible, cells in sheets:
        ws = out.create_sheet(name[:31] or "Sheet")
        for (r, c), v in cells.items():
            _put(ws, r, c, v)
        if not visible:
            ws.sheet_state = "hidden"
    out.active = next((i for i, w in enumerate(out.worksheets) if w.sheet_state == "visible"), 0)
    return _save(out)


ROUTES = (("xlrd", _via_xlrd), ("python-calamine", _via_calamine), ("LibreOffice", _via_soffice), ("built-in reader", _via_builtin))


def xls_to_xlsx(data, label="file"):
    """.xls bytes -> .xlsx bytes. Raises ConvertError with the reason of every route that was tried."""
    why = []
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "in.xls")
        with open(path, "wb") as f:
            f.write(data)
        for name, fn in ROUTES:
            try:
                out = fn(path)
                if out:
                    return out
            except ImportError:
                why.append(f"{name}: not installed")
            except ConvertError as e:
                why.append(f"{name}: {e}")
            except Exception as e:                      # a file this reader cannot open
                why.append(f"{name}: {str(e)[:100] or e.__class__.__name__}")
    raise ConvertError(f"{label}: cannot read this .xls file ({'; '.join(why)}). "
                       "Save it as .xlsx in Excel and upload that, or install xlrd (pip install xlrd).")
