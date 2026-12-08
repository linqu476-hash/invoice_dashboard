"""Loading Advice: packing plan + AWB label PDFs (DHL waybill / FedEx label) -> Loading_Advise_<date>.xlsx

One row per base invoice (SC260502, SC260502-1, SC260502-2 ... are the cartons of ONE shipment = one AWB).
  SO NO.    = PACKING PLAN column of the packing plan
  AWB no.   = DHL: WAYBILL 66 3454 8723 -> 6634548723 | FedEx: TRK# 8802 1118 1421 -> 880211181421   (read from the uploaded PDFs)
  TOTAL USD = sum of 'Total Document Amount' of the invoice's PO lines
  Total G.W = each carton's G.W rounded to 0.1 kg (half up), then added
  Remark    = invoice built in the master -> CLEARANCE <forwarder>;  skipped (too small) -> NO CLEARANCE
  Comment   = DHL -> DHL WARE HOUSE;  FedEx -> PICK UP
"""
import io
import os
import re
import subprocess
import tempfile
from collections import OrderedDict, defaultdict

import openpyxl

try:
    from . import extract
except ImportError:
    import extract

COMMENT = {"DHL": "DHL WARE HOUSE", "FEDEX": "PICK UP"}      # forwarder -> Comment
HEADER_ROW, FIRST_ROW = 10, 11


def base_inv(inv):
    return str(inv).split("-")[0]


def inv_key(inv):
    b, _, n = str(inv).partition("-")
    return b, int(n) if n.isdigit() else 0


def forwarder(fwd_name):
    """FWD NAME of the packing plan -> short forwarder: 'DHL EXPRESS' -> DHL, 'FedEx' -> FEDEX."""
    u = " ".join(str(fwd_name or "").split()).upper()
    if "DHL" in u:
        return "DHL"
    if "FEDEX" in u or "FED EX" in u:
        return "FEDEX"
    return u


def r1(x):
    """Round to 0.1, half up (7.985 -> 8.0, 1.84 -> 1.8)."""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(str(round(float(x), 6))).quantize(Decimal("0.1"), ROUND_HALF_UP))


# ------------------------------------------------------------------ AWB PDFs
def _pdf_text(data):
    try:
        import pypdf
        r = pypdf.PdfReader(io.BytesIO(data))
        t = "\n".join((p.extract_text() or "") for p in r.pages)
        if t.strip():
            return t
    except Exception:
        pass
    try:
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as f:
            f.write(data)
        try:
            return subprocess.run(["pdftotext", "-layout", f.name, "-"], capture_output=True, text=True, timeout=60).stdout
        finally:
            os.unlink(f.name)
    except Exception:
        return ""


def parse_awb_pdf(name, data):
    """-> dict(file, inv (base) or None, awb or None, carrier or None). Text of the PDF first, the file name as the fallback."""
    t = _pdf_text(data)
    up = (t + " " + name).upper()
    carrier = "DHL" if "DHL" in up or "WAYBILL" in up else ("FEDEX" if "FEDEX" in up or "TRK#" in up else None)
    awb = None
    m = re.search(r"WAYBILL\s+(\d{2})\s+(\d{4})\s+(\d{4})", t) or re.search(r"Code39,(\d{10})", t)
    if m:
        awb = "".join(m.groups())
    if not awb:
        m = re.search(r"(?<!\d)(\d{4}) (\d{4}) (\d{4})(?!\d)", t)           # FedEx TRK#  8802 1118 1421
        if m:
            awb = "".join(m.groups())
    if not awb:
        m = re.search(r"(?<!\d)(\d{12}|\d{10})(?!\d)", name)
        awb = m.group(1) if m else None
    m = re.search(r"INV(?:\.NO|:)\s*:?\s*(SC\d{6})", t) or re.search(r"(SC\d{6})", name.upper()) or re.search(r"(SC\d{6})", t)
    return dict(file=name, inv=m.group(1) if m else None, awb=awb, carrier=carrier)


# ------------------------------------------------------------------ packing plan
def _read_plan(path, sheet=None):
    """base invoice -> dict(so, doc, season) straight from the packing plan columns."""
    out = OrderedDict()
    wbs = [openpyxl.load_workbook(path, data_only=True), openpyxl.load_workbook(path, data_only=False)]
    ws = extract.find_sheet(wbs[0], sheet)
    wf = wbs[1][ws.title]
    head = {" ".join(str(c.value).lower().split()): c.column for c in ws[1] if c.value is not None}
    col = lambda *names: next((head[n] for n in names if n in head), None)
    c_inv, c_po = col("inv.no.", "inv no", "inv.no"), col("po number")
    c_so, c_doc, c_ses, c_ord = col("packing plan"), col("total document amount"), col("season"), col("order")
    for r in range(2, ws.max_row + 1):
        inv, po = ws.cell(r, c_inv).value, ws.cell(r, c_po).value
        if not inv or not po:
            continue
        d = out.setdefault(str(inv).strip(), dict(so=None, doc=0.0, season=None))
        if c_so and not d["so"] and ws.cell(r, c_so).value not in (None, ""):
            d["so"] = ws.cell(r, c_so).value
        if c_doc:
            v = ws.cell(r, c_doc).value
            if v is None:
                v = wf.cell(r, c_doc).value
            try:
                d["doc"] += float(v)
            except (TypeError, ValueError):
                pass
        if c_ses and not d["season"]:
            s, o = ws.cell(r, c_ses).value, (ws.cell(r, c_ord).value if c_ord else None)
            d["season"] = f"{s} -{o}" if s and o else (s or None)
    return out


def build_rows(path, awb_pdfs=(), sheet=None):
    """-> (rows, notes). rows are sorted by invoice; awb_pdfs = [(file name, bytes)]."""
    notes = []
    plan = _read_plan(path, sheet)
    all_rows, _ = extract.extract(path, sheet, min_amount=0, min_usa_gw=0)          # every invoice, nothing skipped
    carton = extract.summarize(all_rows)                                            # one entry per carton (SC.., SC..-1 ...)
    built_rows, _ = extract.extract(path, sheet)                                    # the normal build: which invoices get a master invoice
    built = {base_inv(r["inv"]) for r in built_rows}

    awbs = {}
    for name, data in awb_pdfs:
        a = parse_awb_pdf(name, data)
        if not a["inv"] or not a["awb"]:
            notes.append(f"{name}: could not read the {'invoice' if not a['inv'] else 'AWB'} number from this PDF.")
            continue
        if a["inv"] in awbs and awbs[a["inv"]]["awb"] != a["awb"]:
            notes.append(f"{a['inv']}: two different AWB numbers ({awbs[a['inv']]['awb']} and {a['awb']}) - the last file was used.")
        awbs[a["inv"]] = a

    groups = OrderedDict()
    for s in sorted(carton, key=lambda s: inv_key(s["inv"])):
        groups.setdefault(base_inv(s["inv"]), []).append(s)
    rows = []
    for n, (b, cs) in enumerate(groups.items(), 1):
        first = cs[0]
        fw = forwarder(first.get("fwd"))
        amount = round(plan.get(b, {}).get("doc") or sum(c["amount"] for c in cs), 2)
        is_built = b in built
        a = awbs.get(b)
        rows.append(dict(item=n, date=min((c["crd"] for c in cs if c.get("crd")), default=None), inv=",".join(c["inv"] for c in cs),
                         base=b, so=plan.get(b, {}).get("so"), awb=a["awb"] if a else None, ctn=len(cs), qty=sum(c["qty"] for c in cs),
                         usd=amount, gw=round(sum(r1(c["gw"] or 0) for c in cs), 1), cus=first.get("cus"), country=first["country"],
                         fwd=fw, ship=fw, comment=COMMENT.get(fw, ""), remark=(f"CLEARANCE {fw}" if is_built else "NO CLEARANCE").strip(),
                         season=plan.get(b, {}).get("season")))
        if not a:
            notes.append(f"{b}: no AWB PDF uploaded - AWB no. left blank.")
        elif a["carrier"] and fw and a["carrier"] != fw:
            notes.append(f"{b}: the PDF is a {a['carrier']} label but the packing plan forwarder is {fw}.")
        if not first.get("fwd"):
            notes.append(f"{b}: no FWD NAME in the packing plan - Forwarder / Shipping / Comment left blank.")
    for inv in awbs:
        if inv not in groups:
            notes.append(f"{inv}: AWB PDF uploaded but this invoice is not in the packing plan.")
    return rows, notes


# ------------------------------------------------------------------ workbook
def _cus(v):
    s = str(v).strip() if v is not None else ""
    return int(s) if s.isdigit() and not s.startswith("0") else (s or None)


def write_workbook(rows, template=None, season=None):
    """Loading Advice workbook (bytes). `template` = a previous Loading_Advise_*.xlsx: its title block, styles and column widths are reused."""
    from copy import copy
    if template:
        wb = openpyxl.load_workbook(io.BytesIO(template))
        ws = wb.active
        style = {c: ws.cell(FIRST_ROW, c) for c in range(1, 18)}
        sty = {c: (copy(x.font), copy(x.border), copy(x.fill), copy(x.alignment), x.number_format) for c, x in style.items()}
        for r in range(FIRST_ROW, ws.max_row + 1):                     # clear the old rows + total row
            for c in range(1, 18):
                ws.cell(r, c).value = None
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        sty = {}
        ws["C2"], ws["F7"] = "TRAX APPAREL (CAMBODIA)CO.,LTD.", "Loading Advice"
        for i, h in enumerate(["ITEM", "Date of Loading", "Inv.no.", "SO NO.", "AWB no.", "CTN", "QTY", None, None, "TOTAL USD.", "Total G.W.",
                               "Cust.no.", "Country", "Forwarder", "Shipping", "Comment", "Remark"], 1):
            ws.cell(HEADER_ROW, i).value = h
        for c, w in zip("ABCDEFGJKLMNOPQ", [8, 17, 28, 16, 16, 8, 8, 12, 12, 12, 20, 12, 12, 20, 20]):
            ws.column_dimensions[c].width = w
    if season:
        ws["A9"] = season
    ws.title = (rows[0]["date"].strftime("%d-%b-%Y").upper() if rows and rows[0]["date"] else ws.title)[:31]
    for i, r in enumerate(rows):
        x = FIRST_ROW + i
        vals = [r["item"], r["date"], r["inv"], r["so"], int(r["awb"]) if r["awb"] else None, r["ctn"], r["qty"], None, None, r["usd"], r["gw"],
                _cus(r["cus"]), r["country"], r["fwd"], r["ship"], r["comment"], r["remark"]]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(x, c)
            cell.value = v
            if c in sty:
                f, b, fl, al, nf = sty[c]
                cell.font, cell.border, cell.fill, cell.alignment, cell.number_format = copy(f), copy(b), copy(fl), copy(al), nf
        ws.cell(x, 2).number_format = "dd\\-mmm\\-yyyy"
        ws.cell(x, 3).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="center")
    last = FIRST_ROW + len(rows) - 1
    tot = last + 2
    for c, letter in ((6, "F"), (7, "G"), (10, "J"), (11, "K")):
        ws.cell(tot, c).value = f"=SUM({letter}{FIRST_ROW}:{letter}{last})"
        ws.cell(tot, c).font = openpyxl.styles.Font(bold=True)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
