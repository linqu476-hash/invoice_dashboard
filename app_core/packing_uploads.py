"""Packing plan -> master invoice: many Excel files at once, or one or more .zip files of them.

Same upload rules as the Shipping Instruction uploader (app_core/uploads.py): every file is checked by its content,
a .zip is opened, and one failing file does not stop the others. The good files are read one by one with
invoicing.extract.extract (which already converts a Packing Plan Pre-sell sheet) and their PO lines go into ONE master.
An invoice number that appears in two files is refused in the second file, so no invoice is counted twice."""
import io
import os
import re
import tempfile
import zipfile
from pathlib import PurePosixPath

from .uploads import iter_si_uploads

PRESELL_NOTE = "Pre-sell packing plan detected"


def _safe_name(i, name):
    base = re.sub(r"[^A-Za-z0-9._-]+", "_", PurePosixPath(str(name).replace("\\", "/")).name) or "plan.xlsx"
    return f"{i:03d}_{base}"


def _names(v):
    """"SC260458, SC260460" (or a list) -> {"SC260458", "SC260460"} or None. extract.py tests `inv in only / skip`, so it needs a set."""
    if not v:
        return None
    items = re.split(r"[,;\s]+", v) if isinstance(v, str) else v
    return {str(x).strip() for x in items if str(x).strip()} or None


FABRICS = ("WOVEN", "KNITTED")


def mixed_fabric(rows):
    """Master invoices (one per carton) that have BOTH woven and knitted lines: {invoice: [rows]}. A carton can only build ONE invoice, and woven and
    knitted never share an invoice, so the person has to choose one fabric for the whole invoice (the fabric is read like the invoice does)."""
    from invoicing import engine
    by = {}
    for r in rows:
        by.setdefault(r["inv"], []).append(r)
    return {inv: rs for inv, rs in by.items() if len({engine.fabric_type(r["desc"]) for r in rs} - {""}) > 1}


def switch_fabric(desc, fabric):
    """Description with the KNITTED / WOVEN word changed to `fabric` (only the description: the HTS code is not touched)."""
    if fabric == "WOVEN":
        return re.sub(r"KNITTED|\bKNIT\b", "WOVEN", desc, flags=re.I)
    if fabric == "KNITTED":
        return re.sub(r"M?WOVEN", "KNITTED", desc, flags=re.I)
    return desc


def read_packing_uploads(files, *, sheet=None, only=None, skip=None):
    """files: iterable of (name, bytes) -> dict(rows, results, notes, low, converted)
    rows      master rows (dicts) of every file that could be read, in upload order
    results   one dict per file: file, status ("ok" | "failed"), lines, invoices, notes, error
    notes     warnings of all files (prefixed with the file name when there is more than one file)
    low       invoices skipped as too small, merged over the files
    converted [(file name, .xlsx bytes)] of the Pre-sell files that were converted
    sheet / only / skip are passed to extract.extract for every file ("Sheet name" and "Invoice skip" on the page)."""
    from invoicing import extract as ptm, presell
    kw = {k: v for k, v in dict(sheet=(sheet or "").strip() or None, only=_names(only), skip=_names(skip)).items() if v}
    rows, results, notes_all, low, converted, seen = [], [], [], {}, [], {}
    items = list(iter_si_uploads(files))
    many = len(items) > 1
    base = lambda n: n.split("-")[0]                              # SC260458-1 is a carton split of SC260458
    with tempfile.TemporaryDirectory() as tmp:
        for i, (display, fname, data, err) in enumerate(items):
            res = dict(file=display, status="failed", lines=0, invoices=0, notes=[], error=err or "")
            if not err:
                path = os.path.join(tmp, _safe_name(i, fname))
                with open(path, "wb") as f:
                    f.write(data)
                ptm.extract.last_low = {}
                try:
                    got, notes = ptm.extract(path, **kw)
                except Exception as e:                           # PackingError (missing columns, sheet not found, nothing left) ...
                    res["error"] = str(e) or e.__class__.__name__
                    low.update(getattr(ptm.extract, "last_low", None) or {})
                else:
                    invs = {r["inv"] for r in got}
                    dup = sorted(n for n in invs if base(n) in seen)
                    if dup:
                        res["error"] = (f"Invoice {', '.join(dup[:5])}{' ...' if len(dup) > 5 else ''} is already in "
                                        f"'{seen[base(dup[0])]}'. File not added.")
                    else:
                        seen.update({base(n): display for n in invs})
                        rows.extend(got)
                        pre = any(n.startswith(PRESELL_NOTE) for n in notes)
                        keep = [n for n in notes if not n.startswith(PRESELL_NOTE)]
                        res.update(status="ok", lines=len(got), invoices=len(invs), notes=keep, converted=pre)
                        notes_all += [f"{display}: {n}" if many else n for n in keep]
                        low.update(getattr(ptm.extract, "last_low", None) or {})
                        if pre:
                            dst = os.path.join(tmp, f"conv_{i}.xlsx")
                            try:
                                if presell.convert_file(path, dst)[0]:
                                    with open(dst, "rb") as f:
                                        converted.append((PurePosixPath(str(fname)).name, f.read()))
                            except Exception:                    # the converted copy is only a convenience download
                                pass
            results.append(res)
    return dict(rows=rows, results=results, notes=notes_all, low=low, converted=converted)


def build_master_multi(files, sheet=None, skip=None, only=None, fabric=None):
    """Same dict as runner.build_master (rows, qty, amount, summary, splits, converted, skipped, master, source, notes, low)
    for ONE OR MORE files, plus `files` (one result per file) and `converted_name`.
    mixed  = invoices that have woven AND knitted lines: [dict(inv, lines=[dict(po, art, desc, fabric)], chosen)] -- chosen is the fabric the person picked
    fabric = {invoice: "WOVEN" | "KNITTED"}: the description of every line of that invoice is changed to that fabric before the master is written.
    master is None when no file could be read: show `files` to the person to see why."""
    from invoicing import extract as ptm
    r = read_packing_uploads(files, sheet=sheet, only=only, skip=skip)
    rows, res = r["rows"], r["results"]
    ok = [x["file"] for x in res if x["status"] == "ok"]
    out = dict(files=res, rows=len(rows), qty=sum(x["qty"] for x in rows), amount=round(sum(x["amount"] for x in rows), 2),
               summary=[], splits=0, converted=None, converted_name=None, skipped=sorted(_names(skip) or []),
               master=None, source=ok[0] if len(ok) == 1 else f"{len(ok)} files", notes=r["notes"], low=r["low"],
               surcharge=round(sum(x.get("surcharge") or 0.0 for x in rows), 2))
    if not rows:
        return out
    from invoicing import engine
    fabric = {k: v for k, v in (fabric or {}).items() if v in FABRICS}
    out["mixed"] = []
    for inv, rs in mixed_fabric(rows).items():
        lines = [dict(po=x["po"], art=x.get("art") or "", desc=x["desc"], fabric=engine.fabric_type(x["desc"]) or "-") for x in rs]
        out["mixed"].append(dict(inv=inv, lines=lines, chosen=fabric.get(inv)))
        if inv in fabric:                                                      # the person's choice: whole invoice = one fabric
            changed = 0
            for x in rs:
                new = switch_fabric(x["desc"], fabric[inv])
                changed += new != x["desc"]
                x["desc"] = new
            out["notes"].append(f"{inv}: the description of {changed} line(s) was changed to {fabric[inv]} (HTS code not changed), so the invoice has one fabric.")
    out["summary"] = ptm.summarize(rows)
    out["splits"] = sum(1 for s in out["summary"] if "-" in s["inv"])
    with tempfile.TemporaryDirectory() as tmp:
        path = ptm.write_master(rows, os.path.join(tmp, "MASTER_INVOICE.xlsx"))
        with open(path, "rb") as f:
            out["master"] = f.read()
    conv = r["converted"]
    if len(conv) == 1:
        out["converted"], out["converted_name"] = conv[0][1], "PACKING_PLAN_CONVERTED.xlsx"
    elif conv:
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in conv:
                z.writestr(f"CONVERTED_{name}", data)
        out["converted"], out["converted_name"] = buf.getvalue(), "PACKING_PLANS_CONVERTED.zip"
    return out
