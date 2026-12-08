"""Loading advice: packing plan + AWB label PDFs (DHL / FedEx) -> Loading_Advise_<date>.xlsx"""
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

from app_core import theme
from invoicing import loading_advice as la

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
LOADING_TEMPLATE = "assets/LOADING_ADVICE_TEMPLATE.xlsx"   # optional: a previous Loading_Advise_*.xlsx (title block, styles, widths); without it a plain sheet is built

theme.page_header("Loading advice", "🚚")
st.caption("Upload the packing plan and the AWB label PDFs (DHL waybill / FedEx label). One row per invoice (its -1, -2 cartons are in the same row): "
           "SO no. from the packing plan, AWB no. from the PDF.")
plan = st.file_uploader("Packing plan (.xlsx)", type=["xlsx"], key="la_plan")
pdfs = st.file_uploader("AWB label PDFs (DHL / FedEx)", type=["pdf"], accept_multiple_files=True, key="la_pdfs",
                        help="The invoice number is read from the PDF (INV.NO / INV:), the AWB from WAYBILL (DHL) or TRK# (FedEx). The file name is the fallback.")
sheet = st.text_input("Sheet name (optional)", help="Default: the first sheet that has the INV.NO. and PO Number headers.")
with st.expander("Rules applied"):
    st.markdown("- **Invoice built** in the master -> Remark **CLEARANCE <forwarder>**; **skipped** (too small) -> **NO CLEARANCE**. "
                "Same limits as the master page.\n"
                "- Forwarder / Shipping: DHL EXPRESS -> **DHL**, FedEx -> **FEDEX**.\n"
                "- Comment: **DHL** -> DHL WARE HOUSE, **FEDEX** -> PICK UP.\n"
                "- Total USD = Total Document Amount; Total G.W = each carton's G.W rounded to 0.1 kg, then added.")

if st.button("Build loading advice", type="primary", disabled=not plan):
    import os
    import tempfile
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f:
        f.write(plan.getvalue())
    try:
        with st.spinner("Reading the packing plan and the PDFs ..."):
            rows, notes = la.build_rows(f.name, [(p.name, p.getvalue()) for p in pdfs or []], sheet.strip() or None)
        st.session_state["la_run"] = dict(rows=rows, notes=notes)
    except Exception as e:
        st.session_state.pop("la_run", None)
        st.error(f"Could not build the loading advice: {e}")
    finally:
        os.unlink(f.name)

run = st.session_state.get("la_run")
if run:
    st.divider()
    rows, notes = run["rows"], run["notes"]
    if notes:
        with st.expander(f"To check ({len(notes)})", expanded=True):
            for n in notes:
                st.write(f"- {n}")
    fdate = lambda d: d.strftime("%Y-%m-%d") if hasattr(d, "strftime") else (d or "")
    df = pd.DataFrame([{"Item": r["item"], "Date": fdate(r["date"]), "Inv.no.": r["inv"], "SO NO.": str(r["so"] or ""), "AWB no.": str(r["awb"] or ""),
                        "CTN": r["ctn"], "QTY": r["qty"], "Total USD": r["usd"], "Total G.W.": r["gw"], "Cust.no.": str(r["cus"] or ""),
                        "Country": r["country"], "Forwarder": r["fwd"], "Shipping": r["ship"], "Comment": r["comment"], "Remark": r["remark"]} for r in rows])
    st.caption("Fix a missing **AWB no.**, **Comment** or **Remark** here if needed - the download uses what is in the table.")
    ed = st.data_editor(df, hide_index=True, key="la_edit", disabled=[c for c in df.columns if c not in ("AWB no.", "Comment", "Remark")],
                        column_config={"Total USD": st.column_config.NumberColumn(format="%.2f")})
    for r, (_, e) in zip(rows, ed.iterrows()):
        r["awb"] = str(e["AWB no."]).strip().replace(" ", "") or None
        r["comment"], r["remark"] = e["Comment"] or "", e["Remark"] or ""
    cols = st.columns(4)
    for col, (label, value) in zip(cols, [("Invoices", len(rows)), ("Cartons", sum(r["ctn"] for r in rows)), ("Pieces", sum(r["qty"] for r in rows)),
                                          ("Total USD", f"{sum(r['usd'] for r in rows):,.2f}")]):
        col.metric(label, value)
    tpl_path = Path(__file__).resolve().parent.parent / LOADING_TEMPLATE
    tpl = tpl_path.read_bytes() if tpl_path.exists() else None
    if tpl is None:
        up = st.file_uploader(f"Loading advice template ({LOADING_TEMPLATE} not found, optional) - upload a previous Loading_Advise_*.xlsx to keep its layout",
                              type=["xlsx"], key="la_tpl")
        tpl = up.getvalue() if up else None
    date = rows[0]["date"] if rows and rows[0]["date"] else datetime.now()
    st.download_button(f"⬇ Loading_Advise_{date:%d-%b-%Y}.xlsx".upper().replace(".XLSX", ".xlsx"),
                       la.write_workbook(rows, tpl, rows[0].get("season") if rows else None),
                       file_name=f"Loading_Advise_{date:%d-%b-%Y}.xlsx".upper().replace(".XLSX", ".xlsx"), mime=XLSX, key="la_dl", type="primary")
