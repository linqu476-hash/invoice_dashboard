"""Step 1: packing plan (or Pre-sell file) -> MASTER_INVOICE.xlsx, and the Pre-sell column-name transform."""
import pandas as pd
import streamlit as st

from app_core import packing_uploads, runner, theme
from invoicing import extract

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

theme.page_header("Packing plan to master", "📦")
tab_master, tab_transform = st.tabs(["Build master invoice", "Transform column names"])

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
        for k in ("master_full", "master_force", "master_unchecked"):
            st.session_state.pop(k, None)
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
        if m["converted"]:
            st.info("Pre-sell packing plan detected: converted to the packing plan layout before the master was built.")
        if m["skipped"]:
            st.caption("Skipped on request: " + ", ".join(m["skipped"]))
        d1, d2, d3 = st.columns(3)
        d1.download_button("⬇ MASTER_INVOICE.xlsx", m["master"], file_name="MASTER_INVOICE.xlsx", mime=XLSX, type="primary", key="dl_master")
        if m["converted"]:
            d2.download_button("⬇ Converted packing plan" + ("s" if m["converted_name"].endswith(".zip") else ""), m["converted"],
                               file_name=m["converted_name"], mime="application/zip" if m["converted_name"].endswith(".zip") else XLSX, key="dl_converted")
        if d3.button("Build the invoices from this master →"):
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
                                        "Total (USD)": v.get("total"), "Country": v.get("country")} for k, v in low_all.items()])
                    e1 = st.data_editor(d1, hide_index=True, key="chk_low", disabled=[c for c in d1.columns if c != "Build anyway"],
                                        column_config={"Build anyway": st.column_config.CheckboxColumn(),
                                                       "Total (USD)": st.column_config.NumberColumn(format="%.2f")})
            st.markdown("##### Invoices in the master")
            st.caption("Untick **Include** to leave an invoice (or just one carton, e.g. SC260544-1) out of the master.")
            d2 = pd.DataFrame([{"Include": s["inv"] not in unchecked, "Invoice": s["inv"], "Country": s["country"], "CRD": fdate(s.get("crd")),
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
                            [(f.name, f.getvalue()) for f in packing], sheet.strip() or None, skip_all)
                    st.session_state["master_force"], st.session_state["master_unchecked"] = new_force, new_off
                except Exception as e:
                    st.error(f"Could not rebuild the master invoice: {e}")
                finally:
                    extract.set_force(())
                st.rerun()
        if not packing:
            st.caption("Upload the packing plan again to use the check list (it rebuilds from the uploaded file).")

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
