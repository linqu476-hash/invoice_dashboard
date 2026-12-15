#!/usr/bin/env python3
"""
packing_to_master.py  --  Packing plan (.xlsx)  ->  MASTER_INVOICE.xlsx

Run this BEFORE generate_invoices.py.

How the packing plan is read
  * columns are found by their header text (row 1), not by letter, so a moved column does not break it
  * a PO line   = a row with INV.NO. and PO Number
  * a carton    = the PO lines above an orange "carton total" row (CARTON NO. = 1, 2, 3 ...)
                  or, for an invoice with a single carton, above the green "1 OF 1" row
  * WOVEN and KNITTED never share an invoice: a carton whose lines are both is split into one master invoice per fabric
    (the fabric of the first line keeps the invoice number, the other one takes the next number: SC260557 WOVEN, SC260557-1 KNITTED)
  * every carton after the first one of the same invoice is a split:
        SC260458  (carton 1),  SC260458-1  (carton 2),  SC260458-2  (carton 3) ...
  * N.W  = sum of  (Ordered Quantity x weight)  of the carton's PO lines
           (if the sheet has no "Weight" column but has "NW./KGS.", that column is already the weight of the line,
            so it is added as it is, without multiplying by the quantity)
    G.W  = N.W + CARTON WEIGHT of that carton            (both are written on the carton's first row)
  * AMOUNT = column "Total Merchandise" of the PO line only (no calculation, no "Total Document", no subtotal rows)
  * SURCHARGE = "Total Document Amount" - "Total Merchandise Amount" of the PO lines, written as ONE TOTAL PER INVOICE (all its cartons: SC260540, SC260540-1, -2 ...)
    on the FIRST PO line of that invoice (every other line stays empty). Own master column, AMOUNT is NOT changed; the "Add surcharge" option of the
    Build invoices page adds each invoice's total into the unit price of its first PO line; empty when the
    packing plan has no "Total Document Amount" column)
  * INV DATE = Customer Request Date (CRD) of the PO line

Usage
  python packing_to_master.py "Packing Plan.xlsx" -o MASTER_INVOICE.xlsx
  python packing_to_master.py "Packing Plan.xlsx" -o MASTER_INVOICE.xlsx --invoices SC260458,SC260460
  python packing_to_master.py "Packing Plan.xlsx" -o MASTER_INVOICE.xlsx --sheet "Packing Plan on 19.10. rev3"
"""
import threading
import argparse
import re
import sys
from collections import OrderedDict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Font

try:
    from . import presell, engine         # inside the Django project
except ImportError:
    import presell, engine                # run alone: python invoicing/extract.py

MASTER_HEADER = ["INV NO", "INV DATE", "PO NO", "CUSTOMER PO NO", "ART NO", "CUS NO", "COUNTRY", "DESCRIPTION", "HTS CODE",
                 "AMOUNT", "QTY", "N.W", "G.W", "MODE", "SURCHARGE"]

# An invoice whose TOTAL AMOUNT (all its cartons) is below MIN_INVOICE_AMOUNT USD is not built into the master invoice,
# except for these destination countries, which are always built.
MIN_INVOICE_AMOUNT = 50.0
ALWAYS_BUILD_COUNTRIES = {"UNITED KINGDOM", "AUSTRALIA", "SOUTH AFRICA"}
# USA: an invoice whose total G.W (gross weight, all its cartons) is below MIN_USA_GW_KG is not built either.
MIN_USA_GW_KG = 50.0
USA_COUNTRIES = {"USA", "US", "U.S.A.", "UNITED STATES", "UNITED STATES OF AMERICA"}

# MODE = column "Shipment Method" of the packing plan / pre-sell. An invoice with mode AIR-CC is ALWAYS built into the master
# (the under-$50 and the USA under-50-KG checks do not apply to it) and so it is built as an invoice as well.

# header text in the packing plan (compared lower-case, trimmed)
WANT = dict(inv="inv.no.", po="po number", cus="gps customer number", country="country", desc="description",
            hts="hts code1:", price="price per unit", adj="total adjustments", unit_w="weight",
            carton_w="carton weight", carton_no="carton no.",
            cpo="customer number", art="article number",
            crd="customer request date (crd)", mode="shipment method", podd="podd", fwd="fwd name", coo="coo", merch="total merchandise amount",
            doc="total document amount")
MERCH_ALIASES = ("total merchandise amount", "total merchandise")      # header of the AMOUNT column: "Total Merchandise Amount"
CARTON_END_TEXT = re.compile(r"^\s*\d+\s+OF\s+\d+\s*$", re.I)

# FIX: the net-weight column used when the sheet has no "Weight" column: NW./KGS., NW / KGS, N.W.(KGS), Net Weight (kg) ...
# Matching ignores case, spaces, dots, slashes, brackets and line breaks. This column holds the net weight of the whole PO line,
# so it is NOT multiplied by the quantity.
def is_nw_header(h):
    k = re.sub(r"[^a-z0-9]", "", str(h or "").lower())
    return k.startswith(("nw", "netweight")) and "kg" in k and "gw" not in k


class PackingError(ValueError):
    pass


def _num(v):
    if v is None or v == "":
        return None
    if isinstance(v, str) and v.startswith("="):
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _date(v):
    """CRD cell -> date (a real date stays one; text like 2026-10-19 or 19/10/2026 is parsed; else None)."""
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        for f in ("%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y", "%B %d, %Y"):
            try:
                return datetime.strptime(v.strip(), f).date()
            except ValueError:
                pass
    return None


def _txt(v):
    return None if v is None or str(v).strip() == "" else str(v).strip()


def _money(x):
    return float(Decimal(str(round(x, 6))).quantize(Decimal("0.01"), ROUND_HALF_UP))


def find_sheet(wb, name=None):
    """The sheet to read: the one asked for, else the first one whose row 1 has INV.NO. and PO Number."""
    if name:
        if name not in wb.sheetnames:
            raise PackingError(f"Sheet '{name}' not found. Sheets: {wb.sheetnames}")
        return wb[name]
    for ws in wb.worksheets:
        head = {presell._n(c.value) for c in ws[1] if c.value}      # "Inv No." / "INV.NO." / "INV NO" all count
        if "inv.no." in head and "po number" in head:
            return ws
    raise PackingError("No sheet with the headers 'INV.NO.' and 'PO Number' in row 1.")


def column_map(ws):
    # FIX: headers are compared without spaces, line breaks and punctuation ("Total Merchan\ndise" == "Total Merchandise")
    cz = lambda t: re.sub(r"[^a-z0-9]", "", str(t).lower())
    hdr = [cz(c.value) if c.value is not None else "" for c in ws[1]]
    optional = {"adj", "carton_w", "carton_no", "unit_w", "cpo", "art", "crd", "mode", "podd", "fwd", "coo", "doc"}
    cols, missing = {}, []
    for key, text in WANT.items():
        names = MERCH_ALIASES if key == "merch" else (text,)
        hit = next((cz(n) for n in names if cz(n) in hdr), None)
        if hit:
            cols[key] = hdr.index(hit) + 1
        elif key not in optional:
            missing.append(text)
    # FIX: no "Weight" column -> use the NW./KGS. column (net weight of the whole line)
    if "unit_w" not in cols:
        for i, h in enumerate(hdr):
            if is_nw_header(h):                      # h is already the compact form
                cols["unit_w"] = i + 1
                cols["nw_line"] = True             # this column is already the weight of the line -> do not multiply by qty
                break
    qtys = [i + 1 for i, h in enumerate(hdr) if h == "orderedquantity"]
    if qtys:
        cols["qty"] = qtys[0]                      # order level quantity
        cols["uqty"] = qtys[-1]                    # size level quantity (used for the weight)
    else:
        missing.append("ordered quantity")
    if missing:
        raise PackingError(f"Packing plan is missing columns: {missing}")
    return cols


_ctx = threading.local()


def set_force(invoices):
    """Invoices ticked "build anyway" by the UI; used by every extract() call of THIS thread until changed (empty = none)."""
    _ctx.force = set(invoices or ())


def fabric_parts(lines):
    """[(fabric, lines)] of a carton: ONE part normally, TWO when the carton has WOVEN and KNITTED lines (they never share an invoice).
    The fabric is read like the invoice does (engine.fabric_type); a line with no KNITTED / WOVEN word follows the line above it."""
    fabs = [engine.fabric_type(l["desc"]) for l in lines]
    real = []
    for f in fabs:
        if f and f not in real:
            real.append(f)
    if len(real) < 2:
        return [(real[0] if real else "", lines)]
    groups, cur = {f: [] for f in real}, real[0]
    for l, f in zip(lines, fabs):
        cur = f or cur
        groups[cur].append(l)
    return [(f, groups[f]) for f in real]


def extract(path, sheet=None, only=None, skip=None, min_amount=MIN_INVOICE_AMOUNT, min_usa_gw=MIN_USA_GW_KG, force=None):
    """Returns (rows, notes). rows are master rows; notes are warnings (text).
    only = build just these invoices; skip = leave these invoices out of the master (SC260458 skips SC260458 and its -1, -2 ... cartons).
    min_amount = invoices with a total amount below this (USD) are not built, except UK / AUSTRALIA / SOUTH AFRICA (0 = check off).
    min_usa_gw = USA invoices with a total G.W (kg) below this are not built (0 = check off).
    force = invoices ticked "build anyway": they are built even when below min_amount / min_usa_gw.
    The skipped small invoices are listed in notes and in extract.last_low."""
    force = set(force or ()) | getattr(_ctx, "force", set())
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        wb, notes = presell.convert_workbook(wb, sheet)     # "Packing Plan Pre-sell" template -> packing plan layout first
    except presell.PresellError as e:
        raise PackingError(str(e))
    ws = find_sheet(wb, sheet)
    c = column_map(ws)
    g = lambda r, k: ws.cell(r, c[k]).value if k in c else None
    try:                                              # FIX: same sheet with the SAVED results of formulas (weights are often formulas)
        wsv = openpyxl.load_workbook(path, data_only=True)[ws.title]
    except Exception:
        wsv = None

    def wv(r, k):
        """Weight cell value; a formula cell is replaced by the value Excel saved for it."""
        v = ws.cell(r, c[k]).value
        if (v is None or (isinstance(v, str) and v.startswith("="))) and wsv is not None:
            sv = wsv.cell(r, c[k]).value
            if sv is not None:
                return sv
        return v
    cartons = []
    for k, label in (("art", "Article Number"), ("podd", "PODD"), ("cpo", "Customer Number"), ("crd", "Customer Request Date (CRD)"), ("mode", "Shipment Method")):
        if k not in c:
            notes.append(f"Column '{label}' not found in the packing plan -> { {'art': 'ART NO', 'cpo': 'CUSTOMER PO NO', 'crd': 'INV DATE', 'mode': 'MODE (the AIR-CC rule is not applied)', 'podd': 'PODD (memo)'}[k] } left blank.")
    if "unit_w" not in c:                            # FIX: tell the user once instead of 322 "unit weight is empty" lines
        heads = [str(x.value).strip() for x in ws[1] if x.value is not None and str(x.value).strip()]
        notes.append("No 'Weight' or 'NW./KGS.' column found in the packing plan -> N.W counted as 0 for every line. "
                     f"Headers read from row 1 of sheet '{ws.title}': {heads}")
    elif c.get("nw_line"):
        notes.append(f"N.W is read from column {openpyxl.utils.get_column_letter(c['unit_w'])} of sheet '{ws.title}' (weight of the whole line).")
    cur = None                                      # cartons: list of dict(inv, lines, nw, cw)

    def close(r):
        nonlocal cur
        if cur and cur["lines"]:
            if cur["cw"] is None:
                notes.append(f"{cur['inv']}: no CARTON WEIGHT found above row {r} -> G.W. = N.W.")
            tn = cur.get("tot_nw")
            if tn and cur["nw"] == 0:                        # lines gave no weight -> use the carton total row
                cur["nw"] = tn
                notes.append(f"{cur['inv']}: N.W taken from the carton total row ({tn:g} KG).")
            elif tn and abs(cur["nw"] - tn) > 0.05:
                notes.append(f"{cur['inv']}: N.W of the lines {cur['nw']:.2f} KG differs from the carton total row {tn:g} KG (lines used).")
            cartons.append(cur)
        cur = None

    for r in range(2, ws.max_row + 1):
        inv, po = g(r, "inv"), g(r, "po")
        if inv and po:                                       # PO line
            inv = str(inv).strip()
            if cur and cur["inv"] != inv:
                notes.append(f"Row {r}: invoice changes to {inv} without a carton total row; "
                             f"carton of {cur['inv']} closed here.")
                close(r)
            cur = cur or dict(inv=inv, lines=[], nw=0.0, cw=None, first_row=r)
            q, uq = _num(g(r, "qty")), _num(g(r, "uqty"))
            merch = _num(wv(r, "merch"))                                  # AMOUNT = Total Merchandise of this PO line only
            if q is None or merch is None:
                notes.append(f"Row {r} PO {po}: quantity or Total Merchandise is empty -> row skipped.")
                continue
            amount = _money(merch)
            sur = None                                                    # surcharge = Total Document - Total Merchandise (None: no such column / empty cell)
            if "doc" in c:
                doc = _num(wv(r, "doc"))
                if doc is not None:
                    sur = round(_money(doc) - amount, 2)
            raw_w = wv(r, "unit_w") if "unit_w" in c else None
            uw = _num(raw_w)
            if uw is None:
                if isinstance(raw_w, str) and raw_w.startswith("="):
                    notes.append(f"Row {r} PO {po}: weight is a formula with no saved result (open the file in Excel, save it, upload again) -> counted as 0.")
                elif "unit_w" in c:                          # column exists but this cell is empty
                    notes.append(f"Row {r} PO {po}: unit weight is empty -> counted as 0.")
                uw = 0.0
            # FIX: NW./KGS. is the weight of the whole line -> add it as it is; a "Weight" column is per piece -> x quantity
            lw = uw if c.get("nw_line") else (uq if uq is not None else q) * uw
            cur["nw"] += lw
            cw = _num(g(r, "carton_w"))
            if cw:
                cur["cw"] = (cur["cw"] or 0.0) + cw
            h = g(r, "hts")
            cur["lines"].append(dict(
                po=int(po) if str(po).isdigit() else po, cus=g(r, "cus"),
                cpo=_txt(g(r, "cpo")), art=_txt(g(r, "art")), mode=_txt(g(r, "mode")), fwd=_txt(g(r, "fwd")), coo=_txt(g(r, "coo")), crd=_date(g(r, "crd")), podd=_date(g(r, "podd")), country=str(g(r, "country") or "").strip(),
                desc=str(g(r, "desc") or "").strip(),
                hts=int(h) if isinstance(h, (int, float)) else h,
                amount=amount, qty=int(q), surcharge=sur, w=lw))
            continue
        # not a PO line: carton total (orange) or invoice total (green) rows
        no = g(r, "carton_no")
        is_carton_total = isinstance(no, (int, float)) or (isinstance(no, str) and no.strip().isdigit())
        is_invoice_total = isinstance(no, str) and bool(CARTON_END_TEXT.match(no))
        if (is_carton_total or is_invoice_total) and cur and c.get("nw_line"):
            tw = _num(wv(r, "unit_w"))                       # NW./KGS. on the carton total row (green / orange)
            if tw:
                cur["tot_nw"] = tw
        if is_carton_total or is_invoice_total:
            close(r)                                         # an invoice total row after cartons has nothing open
    if cur and cur["lines"]:
        notes.append(f"Last carton of {cur['inv']} has no closing total row; it was kept.")
        close(ws.max_row)

    # condition check BEFORE the master is built: total amount of the whole invoice (all cartons) under min_amount -> not built
    totals, gws, low = {}, {}, {}
    for ct in cartons:
        totals[ct["inv"]] = round(totals.get(ct["inv"], 0.0) + sum(l["amount"] for l in ct["lines"]), 2)
        gws[ct["inv"]] = round(gws.get(ct["inv"], 0.0) + ct["nw"] + (ct["cw"] or 0.0), 3)      # G.W = N.W + carton weight
    modes = {}                                       # invoice -> mode (AIR-CC wins when any PO line of the invoice is AIR-CC)
    for ct in cartons:
        for l in ct["lines"]:
            if l["mode"] and (ct["inv"] not in modes or presell.is_air_cc(l["mode"])):
                modes[ct["inv"]] = presell.MUST_BUILD_MODE_LABEL if presell.is_air_cc(l["mode"]) else l["mode"]
    for inv, tot in totals.items():
        country = next((l["country"] for ct in cartons if ct["inv"] == inv for l in ct["lines"] if l["country"]), "")
        cu = country.strip().upper()
        if force and inv in force:                     # ticked "build anyway" in the UI
            notes.append(f"{inv}: ticked to build anyway (total ${tot:.2f}, G.W {gws[inv]:.2f} KG).")
            continue
        if presell.is_air_cc(modes.get(inv)):          # mode AIR-CC: master invoice must be created, whatever the amount / weight
            would_skip = (min_amount and tot < min_amount and cu not in ALWAYS_BUILD_COUNTRIES) or \
                         (min_usa_gw and cu in USA_COUNTRIES and gws[inv] < min_usa_gw)
            if would_skip:
                notes.append(f"{inv} ({country or 'no country'}): mode AIR-CC -> master invoice built although total is ${tot:.2f} / "
                             f"G.W {gws[inv]:.2f} KG (below the minimum).")
            continue
        if min_amount and tot < min_amount and cu not in ALWAYS_BUILD_COUNTRIES:
            low[inv] = (tot, country)
            notes.append(f"{inv} ({country or 'no country'}): total ${tot:.2f} is below ${min_amount:.0f} -> no master invoice built "
                         f"(UK, Australia and South Africa are always built).")
        elif min_usa_gw and cu in USA_COUNTRIES and gws[inv] < min_usa_gw:
            low[inv] = (tot, country)
            notes.append(f"{inv} ({country}): total G.W {gws[inv]:.2f} KG is below {min_usa_gw:g} KG -> no master invoice built (USA).")
    def inv_crd(inv):
        """Earliest CRD of the PO lines of this invoice (all cartons), or None."""
        ds = [l["crd"] for ct in cartons if ct["inv"] == inv for l in ct["lines"] if l["crd"]]
        return min(ds) if ds else None
    extract.last_low = {k: dict(total=v[0], country=v[1], crd=inv_crd(k),
                                cus=next((l["cus"] for ct in cartons if ct["inv"] == k for l in ct["lines"] if l["cus"]), None),
                                fwd=next((l["fwd"] for ct in cartons if ct["inv"] == k for l in ct["lines"] if l["fwd"]), None),
                                coo=next((l["coo"] for ct in cartons if ct["inv"] == k for l in ct["lines"] if l["coo"]), None), mode=modes.get(k) or next(
        (l["mode"] for ct in cartons if ct["inv"] == k for l in ct["lines"] if l["mode"]), None)) for k, v in low.items()}

    # splits: 2nd carton of an invoice -> -1, 3rd -> -2 ...; a carton with WOVEN and KNITTED lines is one invoice PER FABRIC
    seen, rows = {}, []
    for ct in cartons:
        parts = fabric_parts(ct["lines"])
        made = []
        for pi, (fab, lines) in enumerate(parts):
            n = seen.get(ct["inv"], 0)
            seen[ct["inv"]] = n + 1
            no = ct["inv"] if n == 0 else f"{ct['inv']}-{n}"
            made.append(f"{no} ({fab}, {len(lines)} lines)")
            if only and ct["inv"] not in only and no not in only:
                continue
            if skip and (ct["inv"] in skip or no in skip):
                continue
            if ct["inv"] in low:
                continue
            if len(parts) == 1:
                nw = round(ct["nw"], 3)
                gw = round(ct["nw"] + (ct["cw"] or 0.0), 3)
            else:                                            # one physical carton, two invoices: N.W by lines, the carton weight on the first invoice
                part_nw = sum(l.get("w", 0.0) for l in lines)
                if pi == 0 and not any(l.get("w") for l in ct["lines"]):
                    part_nw = ct["nw"]                       # the lines gave no weight (N.W came from the carton total row)
                nw = round(part_nw, 3)
                gw = round(part_nw + ((ct["cw"] or 0.0) if pi == 0 else 0.0), 3)
            for i, ln in enumerate(lines):
                rows.append(dict(inv=no, fab=fab, fwd=ln["fwd"], coo=ln["coo"], mode=modes.get(ct["inv"]) or ln["mode"], date=ln["crd"], podd=ln["podd"], po=ln["po"], cpo=ln["cpo"], art=ln["art"], cus=ln["cus"], country=ln["country"], desc=ln["desc"],
                                 hts=ln["hts"], amount=ln["amount"], qty=ln["qty"], surcharge=ln.get("surcharge"),
                                 nw=nw if i == 0 else None, gw=gw if i == 0 else None))
        if len(parts) > 1:
            notes.append(f"{ct['inv']}: the carton has WOVEN and KNITTED lines -> split into {', '.join(made)} (woven and knitted never share an invoice). "
                         f"N.W is split by lines, the carton weight is on the first one.")
    if only:
        found = {r["inv"].split("-")[0] for r in rows} | {r["inv"] for r in rows}
        for want in only:
            if want not in found:
                notes.append(f"Invoice {want} was not found in the packing plan.")
    if skip:
        present = {ct["inv"] for ct in cartons}
        for want in skip:
            if want not in present and not any(want == f"{i}-{n}" for i in present for n in range(1, 50)):
                notes.append(f"Invoice {want} to skip was not found in the packing plan.")
    if rows:
        if "doc" not in c:
            notes.append("No 'Total Document Amount' column in the packing plan -> the SURCHARGE column of the master is empty.")
        else:
            hit = [r for r in rows if r.get("surcharge") and abs(r["surcharge"]) >= 0.005]
            for r in hit:
                if r["surcharge"] < 0:
                    notes.append(f"{r['inv']} PO {r['po']}: surcharge {r['surcharge']:.2f} is NEGATIVE (Total Document Amount is lower than Total Merchandise Amount).")
            first, tot = {}, {}                                   # TOTAL surcharge of each INVOICE (all its cartons: SC260540, SC260540-1, -2 ...) -> its FIRST PO line only
            for r in rows:
                fam = (re.sub(r"-\d+$", "", r["inv"]), r.get("fab", ""))      # an invoice = its cartons of the same fabric
                first.setdefault(fam, r)
                if r.get("surcharge") is not None:
                    tot[fam] = round(tot.get(fam, 0.0) + r["surcharge"], 2)
                r["surcharge"] = None
            for fam, t in tot.items():
                first[fam]["surcharge"] = t
            if hit:
                notes.append(f"Surcharge (Total Document Amount - Total Merchandise Amount) found on {len(hit)} of {len(rows)} PO lines: "
                             f"{round(sum(tot.values()), 2):+.2f} USD in total. The total of each invoice (all its cartons) is written to the SURCHARGE column on the FIRST PO line of that invoice. "
                             f"AMOUNT is Total Merchandise; tick 'Add surcharge' on the Build invoices page to add it into that unit price.")
    for r in rows:
        r.pop("fab", None)
    if not rows:
        raise PackingError("No PO lines left to build: every invoice was skipped or is below the minimum amount / USA weight." if (skip or low)
                           else "No PO lines found in the packing plan.")
    return rows, notes


def write_master(rows, out):
    """Same layout as MASTER_INVOICE.xlsx: header, one block per invoice, a blank row between blocks."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(MASTER_HEADER)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    prev = None
    for r in rows:
        if prev is not None and r["inv"] != prev:
            ws.append([])
        prev = r["inv"]
        ws.append([r["inv"], r["date"], r["po"], r["cpo"], r["art"], r["cus"], r["country"], r["desc"], r["hts"],
                   r["amount"], r["qty"], r["nw"], r["gw"], r.get("mode"), r.get("surcharge")])
    for row in ws.iter_rows(min_row=2):
        row[11].number_format = row[12].number_format = "0.0##"
        row[9].number_format = row[14].number_format = "0.00"
        row[1].number_format = "dd-mmm-yyyy"
    for col, w in zip("ABCDEFGHIJKLMNO", (13, 13, 13, 16, 10, 11, 16, 62, 15, 10, 7, 8, 8, 13, 11)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(out)
    return out


def summarize(rows):
    inv = OrderedDict()
    for r in rows:
        d = inv.setdefault(r["inv"], dict(inv=r["inv"], country=r["country"], mode=r.get("mode"), crd=None, podd=None, cus=r.get("cus"), fwd=r.get("fwd"), coo=r.get("coo"), po=0, qty=0, amount=0.0, surcharge=0.0, nw=None, gw=None))
        if r.get("date") and (d["crd"] is None or r["date"] < d["crd"]):
            d["crd"] = r["date"]                      # earliest CRD of the invoice's PO lines
        if r.get("podd") and (d["podd"] is None or r["podd"] < d["podd"]):
            d["podd"] = r["podd"]                     # earliest PODD (memo)
        if not d["cus"] and r.get("cus"):
            d["cus"] = r["cus"]
        if not d["fwd"] and r.get("fwd"):
            d["fwd"] = r["fwd"]
        if not d["coo"] and r.get("coo"):
            d["coo"] = r["coo"]
        d["po"] += 1
        d["qty"] += r["qty"]
        d["amount"] = round(d["amount"] + r["amount"], 2)
        d["surcharge"] = round(d["surcharge"] + (r.get("surcharge") or 0.0), 2)
        if r["nw"] is not None:
            d["nw"], d["gw"] = r["nw"], r["gw"]
    return list(inv.values())


def main():
    ap = argparse.ArgumentParser(description="Packing plan -> MASTER_INVOICE.xlsx")
    ap.add_argument("packing")
    ap.add_argument("-o", "--out", default="MASTER_INVOICE.xlsx")
    ap.add_argument("--sheet", help="sheet name (default: first sheet that has INV.NO. and PO Number)")
    ap.add_argument("--invoices", help="only these invoices, comma separated, e.g. SC260458,SC260460")
    ap.add_argument("--min-amount", type=float, default=MIN_INVOICE_AMOUNT,
                    help="invoices below this total amount (USD) are not built, except UK/AUSTRALIA/SOUTH AFRICA (default 50, 0 = off)")
    ap.add_argument("--min-usa-gw", type=float, default=MIN_USA_GW_KG,
                    help="USA invoices below this total G.W in KG are not built (default 50, 0 = off)")
    ap.add_argument("--skip", help="leave these invoices out of the master, comma separated, e.g. SC260458")
    a = ap.parse_args()
    only = {x.strip() for x in a.invoices.split(",")} if a.invoices else None
    skip = {x.strip() for x in a.skip.split(",")} if a.skip else None
    try:
        rows, notes = extract(a.packing, a.sheet, only, skip, a.min_amount, a.min_usa_gw)
    except PackingError as e:
        sys.exit(f"ERROR: {e}")
    write_master(rows, a.out)
    for s in summarize(rows):
        print(f"{s['inv']:<13}{s['country']:<16}{s['po']:>4} PO  {s['qty']:>4} pcs  {s['amount']:>10.2f} USD  "
              f"N.W {s['nw']}  G.W {s['gw']}")
    print(f"-> {a.out}: {len(rows)} PO lines, {sum(r['qty'] for r in rows)} pcs")
    for n in notes:
        print("WARNING", n)


if __name__ == "__main__":
    main()
