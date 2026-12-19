"""EWG Return Tracker - Daily Update (Omron SG). Run: streamlit run app.py"""
import datetime as dt
import os
import shutil
import tempfile

import pandas as pd
import streamlit as st

from update_tracker import run_update

st.set_page_config(page_title="EWG Return Tracker", page_icon="📦", layout="wide")

# ---- optional password gate (set APP_PASSWORD in .streamlit/secrets.toml) -------------------
try:
    _pw = st.secrets.get("APP_PASSWORD")
except Exception:
    _pw = None
if _pw:
    if st.session_state.get("auth") != True:
        entered = st.text_input("Password", type="password")
        if entered and entered == _pw:
            st.session_state["auth"] = True
            st.rerun()
        elif entered:
            st.error("Wrong password.")
        st.stop()

st.title("📦 EWG Return Tracker – Daily Update")
st.caption("Omron SG · merges the daily marketplace return export into the master tracker")

# ---- sidebar options -------------------------------------------------------------------------
with st.sidebar:
    st.header("Options")
    age_days = st.number_input("Ageing threshold (days)", min_value=1, value=7,
                               help="Returns open this long with no MGL confirmation are listed as overdue.")
    lookback = st.number_input("Look-back window (days)", min_value=7, value=90,
                               help="Pending lists only look at returns requested within this window, so old history does not flood the lists.")
    normalize = st.checkbox("Standardise marketplace names on existing rows", value=False,
                            help="Rewrites spellings like 'shopee-Omron-SG' / 'Shopee SG' to one name on OLD rows. Off = old rows are left exactly as they are.")
    dry_run = st.checkbox("Preview only (dry run)", value=True,
                          help="Shows what would change without producing files. Untick to generate downloads.")

with st.expander("How this works"):
    st.markdown(
        "- **Graas columns (B–L)** are filled/refreshed. **MGL / OMRON columns (M–V) are never written.**\n"
        "- For returns already in the tracker, only **TRACKING STATUS** is refreshed; other fields are filled **only if blank**.\n"
        "- Matching: **Order Number + SKU**, then return tracking number. Re-uploading the same export is safe (no duplicates).\n"
        "- **Qty** is not in the export, so new rows default to **1** and are flagged for checking.\n"
        "- **Shopify** rows are skipped (they belong on the Shopify tab).\n"
        "- Formulas recalculate when the workbook is opened in Excel."
    )

# ---- inputs ----------------------------------------------------------------------------------
c1, c2 = st.columns(2)
tracker_up = c1.file_uploader("Tracker workbook (.xlsx)", type=["xlsx"], key="tracker")
export_up = c2.file_uploader("Daily return export (.xlsx / .csv) – one or more", type=["xlsx", "csv"],
                             accept_multiple_files=True, key="exports")
c3, c4 = st.columns(2)
export_sheet = c3.text_input("Export sheet name (optional)", help="Only needed if the export workbook has several tabs.")
as_of = c4.date_input("As-of date", value=dt.date.today())

run = st.button("Run update", type="primary", disabled=not (tracker_up and export_up))
if not (tracker_up and export_up):
    st.info("Upload the tracker workbook and at least one daily export to begin.")

# ---- run -------------------------------------------------------------------------------------
if run:
    tmp = tempfile.mkdtemp(prefix="ewg_")
    try:
        tpath = os.path.join(tmp, tracker_up.name)
        with open(tpath, "wb") as f:
            f.write(tracker_up.getbuffer())
        epaths = []
        for i, up in enumerate(export_up):
            p = os.path.join(tmp, f"export{i}_{up.name}")
            with open(p, "wb") as f:
                f.write(up.getbuffer())
            epaths.append(p)
        with st.spinner("Updating tracker..."):
            res = run_update(tpath, epaths, os.path.join(tmp, "out"), as_of, export_sheet=export_sheet or None,
                             age_days=int(age_days), lookback_days=int(lookback), normalize_existing=normalize,
                             dry_run=dry_run)
        files = {}
        for key in ("out_tracker", "out_summary"):
            if res.get(key):
                with open(res[key], "rb") as f:
                    files[key] = (os.path.basename(res[key]), f.read())
        res["files"] = files
        st.session_state["result"] = res
    except ValueError as e:
        st.session_state.pop("result", None)
        st.error(f"Could not process the files: {e}")
    except Exception as e:  # unexpected
        st.session_state.pop("result", None)
        st.error(f"Unexpected error: {type(e).__name__}: {e}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

# ---- results ---------------------------------------------------------------------------------
res = st.session_state.get("result")
if res:
    s = res["stats"]
    n = res["age_days"]
    st.subheader("Result")
    cols = st.columns(7)
    cols[0].metric("Export rows read", s["export_rows"])
    cols[1].metric("Matched", s["matched"])
    cols[2].metric("NEW returns", s["new"])
    cols[3].metric("Status changed", s["status_changed"])
    cols[4].metric("Needs review", len(res["review"]) + len(res["skipped"]))
    cols[5].metric(f"Open ≥ {n}d, no MGL", len(res["pending"]))
    cols[6].metric("Received, no action", len(res["noaction"]))

    if any(m.startswith("SKU") and "not found" in m for _, m in res["review"]):
        st.warning("Add these SKUs to Sheet15 so the JDE model fills in: " +
                   ", ".join(sorted({m.split()[1] for _, m in res["review"] if m.startswith("SKU") and "not found" in m})))

    if res["dry_run"]:
        st.info("Preview only – nothing was saved. Untick 'Preview only' in the sidebar and run again to generate files.")
    else:
        d1, d2 = st.columns(2)
        for col, key, label in ((d1, "out_tracker", "⬇️ Download updated tracker"),
                                (d2, "out_summary", "⬇️ Download daily summary")):
            if key in res["files"]:
                name, data = res["files"][key]
                col.download_button(label, data=data, file_name=name,
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key=f"dl_{key}", width="stretch")

    base = ["Tracker row", "Marketplace", "Return request date", "Order number", "SKU", "JDE model", "Tracking no.", "Tracking status"]
    t = st.tabs(["New returns", "Status changes", "Needs review", f"Open ≥ {n}d (no MGL)", "Received – no action"])
    with t[0]:
        st.dataframe(pd.DataFrame(res["new_rows"], columns=["Tracker row", "Marketplace", "Return request date",
                     "Order number", "SKU", "Tracking no.", "Tracking status", "Reason", "JDE model"]),
                     width="stretch", hide_index=True)
    with t[1]:
        st.dataframe(pd.DataFrame(res["changes"], columns=["Tracker row", "Order", "SKU", "Field", "Old", "New"]),
                     width="stretch", hide_index=True)
    with t[2]:
        st.dataframe(pd.DataFrame(res["review"] + res["skipped"], columns=["Order", "Issue"]),
                     width="stretch", hide_index=True)
    with t[3]:
        st.dataframe(pd.DataFrame(res["pending"], columns=base + ["Days open"]), width="stretch", hide_index=True)
    with t[4]:
        st.dataframe(pd.DataFrame(res["noaction"], columns=base + ["Days since received"]), width="stretch", hide_index=True)
