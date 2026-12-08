"""
checklist.py  --  tick-box check list for the two tables of the dashboard

  1. "Skipped as too small"      -> column "Build anyway"  (tick = build it although it is below the minimum)
  2. "Invoices in the master"    -> column "Include"       (untick = leave it out of the master)

Both tables sit in ONE form, so ticking does not re-run the app; press "Apply check list" once.

How to use in the Streamlit app (replace the code that draws the two tables):

    import checklist
    force, skip = checklist.state()                                   # what was ticked last time
    rows, notes = extract.extract(path, sheet, only, None, min_amount, min_usa_gw, force=force)
    low = extract.last_low                                            # still below the minimum
    summary = extract.summarize(rows)                                 # every invoice, ticked or not
    checklist.render(low, summary)                                    # draws both tables + Apply button
    rows = checklist.apply_skip(rows, skip)                           # drop the unticked ones
    # ... write_master(rows, out) as before
"""
import pandas as pd

FORCE_KEY, SKIP_KEY = "chk_force", "chk_skip"


def _d(x):
    return x.strftime("%Y-%m-%d") if x else ""


def frames(low, summary, force=(), skip=()):
    """Pure part (no Streamlit): the two DataFrames with their tick columns."""
    d1 = pd.DataFrame([{"Build anyway": False, "Invoice": k, "CRD": _d(v.get("crd")), "Mode": v.get("mode") or "",
                        "Total (USD)": v["total"], "Country": v["country"]} for k, v in low.items()])
    d2 = pd.DataFrame([{"Include": s["inv"] not in skip, "Invoice": s["inv"], "Country": s["country"],
                        "CRD": _d(s.get("crd")), "Mode": s.get("mode") or "", "PO lines": s["po"], "Pieces": s["qty"],
                        "Amount (USD)": s["amount"], "N.W": s["nw"], "G.W": s["gw"]} for s in summary])
    return d1, d2


def state():
    """-> (force, skip) as ticked and applied last time."""
    import streamlit as st
    return set(st.session_state.get(FORCE_KEY, ())), set(st.session_state.get(SKIP_KEY, ()))


def apply_skip(rows, skip):
    """Master rows without the unticked invoices (SC260458 also removes SC260458-1, -2 ...)."""
    skip = set(skip)
    return [r for r in rows if r["inv"] not in skip and r["inv"].split("-")[0] not in skip]


def render(low, summary):
    import streamlit as st
    force, skip = state()
    d1, d2 = frames(low, summary, force, skip)
    with st.form("checklist"):
        edited1 = None
        if len(d1):
            with st.expander(f"Skipped as too small ({len(d1)})", expanded=True):
                st.caption("Tick **Build anyway** for an invoice that must be built although it is below the minimum.")
                edited1 = st.data_editor(d1, hide_index=True, key="chk_low", use_container_width=True,
                                         disabled=[c for c in d1.columns if c != "Build anyway"],
                                         column_config={"Build anyway": st.column_config.CheckboxColumn()})
        st.subheader("Invoices in the master")
        st.caption("Untick **Include** to leave an invoice out of the master.")
        edited2 = st.data_editor(d2, hide_index=True, key="chk_master", use_container_width=True,
                                 disabled=[c for c in d2.columns if c != "Include"],
                                 column_config={"Include": st.column_config.CheckboxColumn()})
        n_off = int((~edited2["Include"]).sum())
        n_on = int(edited1["Build anyway"].sum()) if edited1 is not None else 0
        st.caption(f"{len(edited2) - n_off} of {len(edited2)} included - {n_off} left out - {n_on} small invoice(s) to build anyway")
        if st.form_submit_button("Apply check list", type="primary"):
            st.session_state[FORCE_KEY] = force | (set(edited1.loc[edited1["Build anyway"], "Invoice"]) if edited1 is not None else set())
            st.session_state[SKIP_KEY] = set(edited2.loc[~edited2["Include"], "Invoice"])
            st.rerun()
