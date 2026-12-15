"""Step 1: packing plan (or Pre-sell file) -> MASTER_INVOICE.xlsx, and the Pre-sell column-name transform."""
import re
from datetime import datetime

import pandas as pd
import streamlit as st

from app_core import packing_uploads, runner, theme
from pathlib import Path

from invoicing import extract
from invoicing import loading_advice as la

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

LOADING_TEMPLATE = "assets/LOADING_ADVICE_TEMPLATE.xlsx"   # optional: a previous Loading_Advise_*.xlsx (title block, styles, widths); without it a plain sheet is built
MEMO_TEMPLATE = "assets/EXP_MEMO_TEMPLATE.xlsx"          # clean copy of EXP_MEMO_SC......xlsx (put it in the assets folder of the project)
MEMO_MODE_SIZE = 16                                      # font size of the MODE value (Courier / AIR-CC ...) on every memo card
MEMO_SLOTS = 80                                          # 10 memo cards x 8 bands per MEMO-PRINT OUT page = master rows 4..83
MEMO_FWD = {"COURIER": "DHL-EX", "AIR-CC": "DGF"}        # FWD typed on the memo card by Mode (as in EXP_MEMO_SC260501-SC260525); other modes stay blank


FWD_SHORT = {"DHL EXPRESS": "DHL EX"}                     # FWD NAME of the packing plan -> short word shown in the UI / on the memo


def _fwd(name):
    name = " ".join(str(name or "").split())
    return FWD_SHORT.get(name.upper(), name)


MEMO_COUNTRY = {"UNITED KINGDOM": "UK", "UNITED STATES": "USA"}   # country as written on the memo


def _memo_country(country):
    c = " ".join(str(country or "").split())
    return MEMO_COUNTRY.get(c.upper(), c)


def _memo_mode(mode):
    """Mode as written on the memo: the packing plan's 'Air Express' is called 'Courier' on the memo."""
    mode = str(mode or "").strip()
    return "Courier" if mode.upper() == "AIR EXPRESS" else mode


def _inv_key(inv):
    base, _, n = inv.partition("-")
    return base, int(n) if n.isdigit() else 0


def memo_files(template, summary, unchecked):
    """EXP MEMO workbooks built from the ticked invoices of the check list.
    Fills 'MASTER SHEET ' (NO, INVOICE NO, CUSTOMER NO., COUNTRY, CRD, MODE, WAREHOSUE = FWD Name, COO -> APPLY C/O; Air Express is written as Courier) - the MEMO-PRINT OUT cards read it by formula.
    80 invoices per workbook; more than that -> several workbooks. -> [(file name, bytes)]"""
    import io
    import openpyxl
    items = sorted((s for s in summary if s["inv"] not in unchecked), key=lambda s: _inv_key(s["inv"]))
    out = []
    for start in range(0, len(items), MEMO_SLOTS):
        chunk = items[start:start + MEMO_SLOTS]
        wb = openpyxl.load_workbook(io.BytesIO(template))
        ms, pr = wb["MASTER SHEET "], wb["MEMO-PRINT OUT"]
        for i, s in enumerate(chunk):
            r = 4 + i
            cus = s.get("cus")
            cus = str(cus).strip() if cus is not None else None
            if cus and cus.isdigit() and not cus.startswith("0"):
                cus = int(cus)                                   # 117 stays a number; 000035 stays text so the zeros are kept
            ms.cell(r, 1).value = start + i + 1
            ms.cell(r, 2).value = s["inv"]
            ms.cell(r, 3).value = cus
            ms.cell(r, 4).value = _memo_country(s["country"])
            ms.cell(r, 5).value = s.get("crd") or s.get("podd")        # memo date = CRD (PODD only if the invoice has no CRD)
            ms.cell(r, 6).value = _memo_mode(s.get("mode"))
            ms.cell(r, 7).value = _fwd(s.get("fwd")) or None           # WAREHOUSE = FWD NAME (DHL EXPRESS -> DHL EX)
            ms.cell(r, 5).number_format = "dd\\-mmm\\-yyyy"
        fwd = {}                                                  # master row -> card cell of FWD
        for row in pr.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("=IF('MASTER SHEET '!B") and pr.cell(c.row, c.column - 1).value == "INV: ":
                    fwd[int(v.split("!B")[1].split("=")[0])] = (c.row + 5, c.column + 1)
        from copy import copy
        for fr, fc in fwd.values():                               # INV number cell of every card: shrink to fit, so SC260540-1 is not cut off by the country cell
            c = pr.cell(fr - 5, fc - 1)
            al = copy(c.alignment)
            al.shrink_to_fit = True
            c.alignment = al
        for i, s in enumerate(chunk):                             # long invoice numbers (SC260540-12): smaller font too, whatever viewer opens the memo
            pos = fwd.get(4 + i)
            if pos and len(s["inv"]) > 9:
                c = pr.cell(pos[0] - 5, pos[1] - 1)
                ft = copy(c.font)
                ft.sz = max(9, round(18 * 9 / len(s["inv"]), 1))
                c.font = ft
        for row in pr.iter_rows():                                # MODE value of every card (formula reading MASTER SHEET column F): bigger font, shrink to fit so long modes stay inside the box
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and "'MASTER SHEET '!F" in c.value:
                    ft = copy(c.font)
                    ft.sz = MEMO_MODE_SIZE
                    c.font = ft
                    al = copy(c.alignment)
                    al.shrink_to_fit = True
                    c.alignment = al
        for i, s in enumerate(chunk):                             # APPLY C/O: = the row under FWD: on the card; value cell = same column as the FWD value
            pos = fwd.get(4 + i)
            if pos and s.get("coo") and "C/O" in str(pr.cell(pos[0] + 1, pos[1] - 2).value or "").upper():
                pr.cell(pos[0] + 1, pos[1]).value = s["coo"]        # COO of the packing plan (e.g. REX)
        for i, s in enumerate(chunk):
            f = MEMO_FWD.get(_memo_mode(s.get("mode")).upper())
            if f and 4 + i in fwd:
                pr.cell(*fwd[4 + i]).value = f
        wb.calculation.fullCalcOnLoad = True
        bases = [x["inv"].split("-")[0] for x in chunk]
        buf = io.BytesIO(); wb.save(buf)
        out.append((f"EXP_MEMO_{min(bases)}-{max(bases)}.xlsx", buf.getvalue()))
    return out


def checklist_xlsx(source, summary, low, force, unchecked):
    """Check list workbook: sheet 'Master' (every invoice, Include tick, CRD, Mode ...) + sheet 'Skipped small' (below the minimum)."""
    import io
    from datetime import datetime
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    fd = lambda d: d.strftime("%Y-%m-%d") if hasattr(d, "strftime") else (d or "")
    wb = openpyxl.Workbook()

    def sheet(ws, title, head, rows, widths, numfmt=None):
        ws.append([title]); ws["A1"].font = Font(bold=True, size=13)
        ws.append([f"Source: {source}    Created: {datetime.now():%Y-%m-%d %H:%M}"])
        ws.append([])
        ws.append(head)
        for c in ws[4]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="305496")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
            row[0].alignment = Alignment(horizontal="center")
            for i, c in (numfmt or {}).items():
                row[i].number_format = c
        ws.freeze_panes = "A5"
        ws.auto_filter.ref = f"A4:{openpyxl.utils.get_column_letter(len(head))}{max(ws.max_row, 5)}"

    inc = sum(1 for s in summary if s["inv"] not in unchecked)
    rows = [["Yes" if s["inv"] not in unchecked else "No", s["inv"], s["country"], str(s.get("cus") or ""), _fwd(s.get("fwd")), s.get("coo") or "", fd(s.get("crd")), s.get("mode") or "", s["po"], s["qty"],
             s["amount"], s["nw"], s["gw"], "", ""] for s in summary]
    sheet(wb.active, f"Master check list - {inc} of {len(summary)} invoices included", ["Include", "Invoice", "Country", "Customer No", "FWD Name", "COO", "CRD", "Mode", "PO lines",
          "Pieces", "Amount (USD)", "N.W", "G.W", "Checked", "Remark"], rows, [9, 14, 16, 13, 16, 8, 12, 14, 9, 9, 14, 9, 9, 10, 28], {10: "#,##0.00"})
    wb.active.title = "Master"
    rows = [["Yes" if k in force else "No", k, fd(v.get("crd")), v.get("mode") or "", v.get("total"), v.get("country"), str(v.get("cus") or ""), _fwd(v.get("fwd")), v.get("coo") or "", ""] for k, v in low.items()]
    sheet(wb.create_sheet("Skipped small"), f"Skipped as too small - {len(low)} invoices", ["Build anyway", "Invoice", "CRD", "Mode",
          "Total (USD)", "Country", "Customer No", "FWD Name", "COO", "Remark"], rows, [13, 14, 12, 14, 14, 18, 13, 16, 8, 28], {4: "#,##0.00"})
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue()

theme.page_header("Packing plan to master", "📦")
tab_master, tab_transform, tab_loading = st.tabs(["Build master invoice", "Transform column names", "Loading advice"])

# ------------------------------------------------------------------ build the master
with tab_master:
    st.caption("Upload one or more packing plans (or a .zip of them) and they are built into ONE master. "
               "A **Packing Plan Pre-sell** file is converted to the packing plan layout automatically before the master is built.")
    packing = st.file_uploader("Packing plan (.xlsx or .zip)", type=["xlsx", "zip"], accept_multiple_files=True, key="master_packing_multi")
    c1, c2 = st.columns(2)
    sheet = c1.text_input("Sheet name (optional)", help="Default: the first sheet that has the INV.NO. and PO Number headers.")
    skip = c2.text_input("Invoice skip build master invoice (optional)", placeholder="SC260458",
                         help="Also skips its -1, -2 cartons. SC260458-1 skips just that carton. Separate several with commas.")
    with st.expander("Rules applied"):
        st.markdown(f"- An invoice with a total amount below **${extract.MIN_INVOICE_AMOUNT:,.0f}** is not built, except "
                    f"{', '.join(sorted(extract.ALWAYS_BUILD_COUNTRIES))}.\n"
                    f"- A USA invoice with a total G.W below **{extract.MIN_USA_GW_KG:,.0f} KG** is not built.\n"
                    "- Mode **AIR-CC** is always built (the two checks above do not apply).\n"
                    "- Change the limits at the top of `invoicing/extract.py`.")
    if st.button("Build master invoice", type="primary", disabled=not packing):
        st.session_state.pop("master_run", None)
        for k in ("master_full", "master_force", "master_unchecked", "master_fabric"):
            st.session_state.pop(k, None)
        st.session_state["master_build_id"] = st.session_state.get("master_build_id", 0) + 1       # new radio keys: no old choice is shown
        try:
            with st.spinner(f"Reading {len(packing)} file(s) ..."):
                st.session_state["master_run"] = packing_uploads.build_master_multi(
                    [(f.name, f.getvalue()) for f in packing], sheet.strip() or None, skip)
            r = st.session_state["master_run"]
            st.session_state["master_full"] = dict(summary=list(r.get("summary", [])), low=dict(r.get("low", {})))   # before any tick
        except Exception as e:
            st.error(f"Could not build the master invoice: {e}")

    m = st.session_state.get("master_run")
    if m:
        st.divider()
        files = m.get("files", [])
        failed = [x for x in files if x["status"] != "ok"]
        if len(files) > 1 or failed:
            st.markdown("##### Files")
            st.dataframe(pd.DataFrame([{"File": x["file"], "Status": "OK" if x["status"] == "ok" else "Not added", "Invoices": x["invoices"],
                                        "PO lines": x["lines"], "Reason": x["error"]} for x in files]), hide_index=True)
            if failed and m["master"]:
                st.warning(f"{len(failed)} of {len(files)} file(s) were not added. The master below has the other {len(files) - len(failed)}.")
        if not m["master"]:
            st.error("No master invoice was built. See the reason for each file above.")
    if m and m["master"]:
        cols = st.columns(4)
        for col, (label, value) in zip(cols, [("PO lines", f"{m['rows']:,}"), ("Pieces", f"{m['qty']:,}"),
                                              ("Amount (USD)", f"{m['amount']:,.2f}"), ("Invoices / cartons", f"{len(m['summary'])} ({m['splits']} split)")]):
            col.metric(label, value)
        if m.get("surcharge"):
            st.info(f"The master has a SURCHARGE column: **{m['surcharge']:+,.2f} USD** (Total Document Amount − Total Merchandise Amount). "
                    "It is written as one total per invoice (all its cartons together) on the first PO line of that invoice. The Amount above does not include it. "
                    "Tick **Add surcharge** in the Options of the Build invoices page to add it into that unit price.")
        if m["converted"]:
            st.info("Pre-sell packing plan detected: converted to the packing plan layout before the master was built.")
        if m["skipped"]:
            st.caption("Skipped on request: " + ", ".join(m["skipped"]))
        # ---------------- woven + knitted in one carton: ask which fabric the invoice has
        mixed = m.get("mixed") or []
        pending = [x for x in mixed if not x.get("chosen")]
        if mixed:
            st.markdown("##### Woven and knitted in the same invoice")
            st.caption("A carton can build only **one** invoice, and woven and knitted never share an invoice. Choose the fabric of each invoice below: "
                       "the description of its other lines is changed to it. Only the description changes, the HTS code does not (woven 62xx / knitted 61xx): check it.")
            bid = st.session_state.get("master_build_id", 0)
            with st.form("master_fabric_form"):
                picks = {}
                for x in mixed:
                    n_w = sum(1 for l in x["lines"] if l["fabric"] == "WOVEN")
                    n_k = sum(1 for l in x["lines"] if l["fabric"] == "KNITTED")
                    st.markdown(f"**{x['inv']}**  ·  {n_w} WOVEN line(s), {n_k} KNITTED line(s)")
                    st.dataframe(pd.DataFrame([{"PO": l["po"], "Article": l["art"], "Fabric": l["fabric"], "Description": l["desc"]} for l in x["lines"]]), hide_index=True)
                    picks[x["inv"]] = st.radio(f"Fabric of {x['inv']}", packing_uploads.FABRICS, horizontal=True, key=f"fab_{bid}_{x['inv']}",
                                               index=packing_uploads.FABRICS.index(x["chosen"]) if x.get("chosen") else None)
                if st.form_submit_button("Apply fabric choice", type="primary", disabled=not packing):
                    chosen_now = {**st.session_state.get("master_fabric", {}), **{k: v for k, v in picks.items() if v}}
                    skip_all = ",".join(x for x in [skip.strip(), *sorted(st.session_state.get("master_unchecked", ()))] if x)
                    extract.set_force(set(st.session_state.get("master_force", ())))
                    try:
                        with st.spinner("Changing the description and rebuilding the master ..."):
                            st.session_state["master_run"] = packing_uploads.build_master_multi(
                                [(f.name, f.getvalue()) for f in packing], sheet.strip() or None, skip_all, fabric=chosen_now)
                        st.session_state["master_fabric"] = chosen_now
                    except Exception as e:
                        st.error(f"Could not rebuild the master invoice: {e}")
                    finally:
                        extract.set_force(())
                    st.rerun()
            if pending:
                st.warning(f"Choose the fabric for {len(pending)} invoice(s) ({', '.join(x['inv'] for x in pending)}) before you build the invoices.")
            else:
                st.success("Every invoice has one fabric now.")
        d1, d2, d3 = st.columns(3)
        d1.download_button("⬇ MASTER_INVOICE.xlsx", m["master"], file_name="MASTER_INVOICE.xlsx", mime=XLSX, type="primary", key="dl_master")
        if m["converted"]:
            d2.download_button("⬇ Converted packing plan" + ("s" if m["converted_name"].endswith(".zip") else ""), m["converted"],
                               file_name=m["converted_name"], mime="application/zip" if m["converted_name"].endswith(".zip") else XLSX, key="dl_converted")
        if d3.button("Build the invoices from this master →", disabled=bool(pending),
                     help="Choose the fabric of the invoices listed above first." if pending else None):
            st.session_state["master_handoff"] = dict(data=m["master"], source=f"MASTER_INVOICE ({m['source']})")
            st.session_state.pop("run", None)
            st.switch_page("views/build.py")
        notes = [n for n in m["notes"] if not n.startswith("Pre-sell packing plan detected")]
        if notes:
            with st.expander(f"To check ({len(notes)})", expanded=True):
                for n in notes:
                    st.write(f"- {n}")
        # ---------------- check list: table 1 (Build anyway) + table 2 (Include) in one form
        full = st.session_state.get("master_full") or dict(summary=m["summary"], low=m["low"])
        force = set(st.session_state.get("master_force", ()))
        unchecked = set(st.session_state.get("master_unchecked", ()))
        low_all = {**full["low"], **m["low"]}
        by_inv = {s["inv"]: s for s in full["summary"]}
        by_inv.update({s["inv"]: s for s in m["summary"]})
        summary_all = sorted(by_inv.values(), key=lambda s: (s["inv"].split("-")[0], int(s["inv"].split("-")[1]) if "-" in s["inv"] else 0))
        fdate = lambda d: d.strftime("%Y-%m-%d") if hasattr(d, "strftime") else (d or "")

        still_low = sorted(force & set(m["low"]))
        if still_low:
            st.warning("Could not build anyway: " + ", ".join(still_low) + ". The build ignored the tick "
                       "(packing_uploads.py may rebuild in another thread) - send packing_uploads.py and it is fixed there.")
        with st.form("master_checklist"):
            e1 = None
            if low_all:
                with st.expander(f"Skipped as too small ({len(set(low_all) - force)})", expanded=True):
                    st.caption("Tick **Build anyway** for an invoice that must be built although it is below the minimum.")
                    d1 = pd.DataFrame([{"Build anyway": k in force, "Invoice": k, "CRD": fdate(v.get("crd")), "Mode": v.get("mode") or "",
                                        "Total (USD)": v.get("total"), "Country": v.get("country"),
                                        "Customer No": str(v.get("cus") or ""), "FWD Name": _fwd(v.get("fwd")), "COO": v.get("coo") or ""} for k, v in low_all.items()])
                    e1 = st.data_editor(d1, hide_index=True, key="chk_low", disabled=[c for c in d1.columns if c != "Build anyway"],
                                        column_config={"Build anyway": st.column_config.CheckboxColumn(),
                                                       "Total (USD)": st.column_config.NumberColumn(format="%.2f")})
            st.markdown("##### Invoices in the master")
            st.caption("Untick **Include** to leave an invoice (or just one carton, e.g. SC260544-1) out of the master.")
            d2 = pd.DataFrame([{"Include": s["inv"] not in unchecked, "Invoice": s["inv"], "Country": s["country"], "Customer No": str(s.get("cus") or ""), "FWD Name": _fwd(s.get("fwd")), "COO": s.get("coo") or "", "CRD": fdate(s.get("crd")),
                                "Mode": s.get("mode") or "", "PO lines": s["po"], "Pieces": s["qty"], "Amount (USD)": s["amount"],
                                "N.W": s["nw"], "G.W": s["gw"]} for s in summary_all])
            e2 = st.data_editor(d2, hide_index=True, key="chk_master", disabled=[c for c in d2.columns if c != "Include"],
                                column_config={"Include": st.column_config.CheckboxColumn(),
                                               "Amount (USD)": st.column_config.NumberColumn(format="%.2f")})
            n_off = int((~e2["Include"]).sum())
            n_on = int(e1["Build anyway"].sum()) if e1 is not None else 0
            st.caption(f"{len(e2) - n_off} of {len(e2)} included - {n_off} left out - {n_on} small invoice(s) to build anyway")
            if st.form_submit_button("Apply check list", type="primary", disabled=not packing):
                new_force = set(e1.loc[e1["Build anyway"], "Invoice"]) if e1 is not None else set()
                new_off = set(e2.loc[~e2["Include"], "Invoice"])
                skip_all = ",".join(x for x in [skip.strip(), *sorted(new_off)] if x)
                extract.set_force(new_force)
                try:
                    with st.spinner("Rebuilding the master ..."):
                        st.session_state["master_run"] = packing_uploads.build_master_multi(
                            [(f.name, f.getvalue()) for f in packing], sheet.strip() or None, skip_all, fabric=st.session_state.get("master_fabric"))
                    st.session_state["master_force"], st.session_state["master_unchecked"] = new_force, new_off
                except Exception as e:
                    st.error(f"Could not rebuild the master invoice: {e}")
                finally:
                    extract.set_force(())
                st.rerun()
        if not packing:
            st.caption("Upload the packing plan again to use the check list (it rebuilds from the uploaded file).")
        st.download_button("⬇ Check list (.xlsx)", checklist_xlsx(m["source"], summary_all, low_all, force, unchecked),
                           file_name=f"CHECKLIST_{datetime.now():%Y%m%d_%H%M}.xlsx", mime=XLSX, key="dl_checklist",
                           help="All invoices of the master + the skipped small ones, with CRD, Mode and the ticks as applied.")
        # ---------------- memo built from the check list
        st.markdown("##### EXP memo")
        from pathlib import Path
        tpl_path = Path(__file__).resolve().parent.parent / MEMO_TEMPLATE
        tpl = tpl_path.read_bytes() if tpl_path.exists() else None
        if tpl is None:
            up = st.file_uploader(f"Memo template ({MEMO_TEMPLATE} not found) - upload EXP_MEMO_TEMPLATE.xlsx", type=["xlsx"], key="memo_tpl")
            tpl = up.getvalue() if up else None
        memo_items = list(summary_all)
        small = {k: v for k, v in low_all.items() if k not in by_inv}      # skipped as too small and not built: no master line, but they still ship
        if small and st.checkbox(f"Add the {len(small)} skipped small invoice(s) to the memo", value=True, key="memo_small",
                                 help="They are not in the master invoice, but they get a memo card (customer no, country, CRD, mode, FWD, COO)."):
            memo_items += [dict(inv=k, country=v.get("country"), cus=v.get("cus"), fwd=v.get("fwd"), coo=v.get("coo"),
                                mode=v.get("mode"), crd=v.get("crd"), podd=None) for k, v in small.items()]
        n_memo = len([s for s in memo_items if s["inv"] not in unchecked])
        if tpl is None:
            st.caption("Memo needs the template first.")
        elif not n_memo:
            st.caption("No invoice is ticked, so there is nothing for the memo.")
        else:
            files = memo_files(tpl, memo_items, unchecked)
            if any(not (s.get("crd") or s.get("podd")) for s in memo_items if s["inv"] not in unchecked):
                st.caption("Some invoices have no CRD (no CRD column or empty cell in the packing plan): fill the date on MASTER SHEET.")
            if len(files) == 1:
                st.download_button(f"⬇ {files[0][0]}", files[0][1], file_name=files[0][0], mime=XLSX, key="dl_memo",
                                   help=f"{n_memo} invoices from the ticked check list, one memo card each.")
            else:
                import io, zipfile
                zb = io.BytesIO()
                with zipfile.ZipFile(zb, "w", zipfile.ZIP_DEFLATED) as z:
                    for name, data in files:
                        z.writestr(name, data)
                st.download_button(f"⬇ EXP memos ({len(files)} files, {n_memo} invoices).zip", zb.getvalue(), file_name="EXP_MEMOS.zip",
                                   mime="application/zip", key="dl_memo", help="80 memo cards per workbook.")

# ------------------------------------------------------------------ transform column names only
with tab_transform:
    st.caption("Only rename the columns of a **Pre-sell** file to the packing plan names (CUSTNOCD → Gps Customer Number, HTS CODE: → HTS CODE1:, "
               "an empty Order Type column added). No master is built.")
    pre = st.file_uploader("Pre-sell packing plan (.xlsx)", type=["xlsx"], key="transform_file")
    tsheet = st.text_input("Sheet name (optional)", key="transform_sheet")
    if st.button("Transform column names", disabled=pre is None):
        st.session_state.pop("transform_run", None)
        try:
            with st.spinner("Converting ..."):
                st.session_state["transform_run"] = dict(source=pre.name, **runner.transform_presell(pre.getvalue(), pre.name, tsheet.strip() or None))
        except Exception as e:
            st.error(f"Could not transform the column names: {e}")
    tr = st.session_state.get("transform_run")
    if tr:
        if not tr["report"]:
            st.info("This file already has the packing plan column names. Nothing to transform.")
        else:
            st.success(f"{tr['source']}: {len(tr['report'])} columns checked.")
            st.download_button("⬇ PACKING_PLAN_CONVERTED.xlsx", tr["converted"], file_name="PACKING_PLAN_CONVERTED.xlsx", mime=XLSX, type="primary", key="dl_tr")
            air = next((x for x in tr["modes"] if x["must_build"]), None)
            if air:
                st.info(f"Mode AIR-CC found: {air['invoices']} invoice(s), {air['lines']} lines. These are always built into the master.")
            for n in tr["notes"]:
                st.write(f"- {n}")
            if tr["modes"]:
                st.markdown("##### Shipment methods found")
                st.dataframe(pd.DataFrame(tr["modes"]).rename(columns={"mode": "Mode", "invoices": "Invoices", "lines": "Lines", "must_build": "Always built"}), hide_index=True)
            st.markdown("##### Column report")
            st.dataframe(pd.DataFrame(tr["report"]), hide_index=True)

# ------------------------------------------------------------------ loading advice (packing plan + AWB PDFs)
with tab_loading:
    st.caption("Upload the packing plan and the AWB label PDFs (DHL waybill / FedEx label). One row per invoice (its -1, -2 cartons are in the same row): "
               "SO no. from the packing plan, AWB no. from the PDF.")
    plan = st.file_uploader("Packing plan (.xlsx)", type=["xlsx"], key="la_plan")
    pdfs = st.file_uploader("AWB label PDFs (DHL / FedEx)", type=["pdf"], accept_multiple_files=True, key="la_pdfs",
                            help="The invoice number is read from the PDF (INV.NO / INV:), the AWB from WAYBILL (DHL) or TRK# (FedEx). The file name is the fallback.")
    la_sheet = st.text_input("Sheet name (optional)", help="Default: the first sheet that has the INV.NO. and PO Number headers.", key="la_sheet")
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
                rows, notes = la.build_rows(f.name, [(p.name, p.getvalue()) for p in pdfs or []], la_sheet.strip() or None)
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
