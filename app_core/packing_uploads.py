"""Packing plan -> master invoice: many Excel files at once, or one or more .zip files of them.

Same upload rules as the Shipping Instruction uploader (app_core/uploads.py): every file is checked by its content,
a .zip is opened, and one failing file does not stop the others. The good files are read one by one with
invoicing.extract.extract (which already converts a Packing Plan Pre-sell sheet) and their PO lines go into ONE master.
An invoice number that appears in two files is refused in the second file, so no invoice is counted twice."""
import os
import re
import tempfile
from pathlib import PurePosixPath

from .uploads import iter_si_uploads


def _safe_name(i, name):
    base = re.sub(r"[^A-Za-z0-9._-]+", "_", PurePosixPath(str(name).replace("\\", "/")).name) or "plan.xlsx"
    return f"{i:03d}_{base}"


def _names(v):
    """"SC260458, SC260460" (or a list) -> {"SC260458", "SC260460"} or None. extract.py tests `inv in only / skip`, so it needs a set."""
    if not v:
        return None
    items = re.split(r"[,;\s]+", v) if isinstance(v, str) else v
    return {str(x).strip() for x in items if str(x).strip()} or None


def read_packing_uploads(files, *, sheet=None, only=None, skip=None):
    """files: iterable of (name, bytes) -> (rows, results)
    rows    = master rows (dicts) of every file that could be read, in upload order
    results = one dict per file: file, status ("ok" | "failed"), lines, invoices, notes, error
    sheet / only / skip are passed to extract.extract for every file ("Sheet name" and "Invoice skip" on the page)."""
    from invoicing import extract as ptm
    kw = {k: v for k, v in dict(sheet=(sheet or "").strip() or None, only=_names(only), skip=_names(skip)).items() if v}
    rows, results, seen = [], [], {}
    with tempfile.TemporaryDirectory() as tmp:
        for i, (display, fname, data, err) in enumerate(iter_si_uploads(files)):
            res = dict(file=display, status="failed", lines=0, invoices=0, notes=[], error=err or "")
            if not err:
                path = os.path.join(tmp, _safe_name(i, fname))
                with open(path, "wb") as f:
                    f.write(data)
                try:
                    got, notes = ptm.extract(path, **kw)
                except Exception as e:                       # PackingError (missing columns, sheet not found), bad workbook ...
                    res["error"] = str(e) or e.__class__.__name__
                else:
                    invs = {r["inv"] for r in got}
                    base = lambda n: n.split("-")[0]                 # SC260458-1 is a carton split of SC260458
                    dup = sorted(n for n in invs if base(n) in seen)
                    if not got:
                        res["error"] = "No invoice was built from this file (check the notes: skipped or too-small invoices)."
                        res["notes"] = list(notes or [])
                    elif dup:
                        res["error"] = (f"Invoice {', '.join(dup[:5])}{' ...' if len(dup) > 5 else ''} is already in "
                                        f"'{seen[base(dup[0])]}'. File not added.")
                    else:
                        for n in invs:
                            seen[base(n)] = display
                        rows.extend(got)
                        res.update(status="ok", lines=len(got), invoices=len(invs), notes=list(notes or []))
            results.append(res)
    return rows, results


def build_master_from_uploads(files, out_path, *, sheet=None, only=None, skip=None):
    """-> dict(path, rows, invoices, results, ok, failed). path is None when no file could be read."""
    rows, results = read_packing_uploads(files, sheet=sheet, only=only, skip=skip)
    path = None
    if rows:
        from invoicing import extract as ptm
        path = ptm.write_master(rows, out_path)
    ok = sum(1 for r in results if r["status"] == "ok")
    return dict(path=path, rows=len(rows), invoices=len({r["inv"] for r in rows}),
                results=results, ok=ok, failed=len(results) - ok)
