"""Administrator page: usage log, report verification, site controls and pick-list editing.
Protected by the admin password stored in Streamlit's Secrets (see admin_store.py)."""
import io
import sys
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import admin_store as adm
import ui_theme

ui_theme.setup("Helio Admin", "Administrator", "Usage log, report verification and site controls.", admin=True)

if not adm.login_gate():
    st.stop()

store = adm.get_store()
top_l, top_r = st.columns([4, 1])
top_r.button("Sign out", on_click=lambda: st.session_state.update({"is_admin": False}), width="stretch")
if store is None:
    st.warning("The Google Sheet is not connected, so nothing is being logged and the controls below cannot be saved. "
               "See the setup steps in README_ADMIN.md, then add the secrets in Manage app → Settings → Secrets.")

tab_log, tab_verify, tab_controls, tab_lists = st.tabs(["Usage log", "Verify a report", "Site controls", "Pick-lists"])

# ---------------------------------------------------------------- usage log
with tab_log:
    rows = adm.read_usage() if store else []
    if not rows:
        st.info("No reports have been logged yet.")
    else:
        df = pd.DataFrame(rows)
        c1, c2, c3 = st.columns(3)
        c1.metric("Reports generated", len(df))
        c2.metric("Different testers", df["Tester"].replace("", pd.NA).nunique())
        c3.metric("Last report (UTC)", str(df["Time (UTC)"].iloc[-1]))
        text = st.text_input("Search (tester, device, file, report ID)")
        view = df[df.apply(lambda r: text.lower() in " ".join(map(str, r)).lower(), axis=1)] if text else df
        st.dataframe(view.iloc[::-1], width="stretch", hide_index=True)
        st.download_button("Download log (CSV)", view.to_csv(index=False).encode("utf-8-sig"), "usage_log.csv", "text/csv")
        st.caption("Tester and device names are typed by the person using the site, so they are self-reported. "
                   "Times are UTC.")

# ---------------------------------------------------------------- verify
with tab_verify:
    st.write("Check that a report was really produced by this site. The Report ID is printed at the bottom of the "
             "Dashboard and in every page footer.")
    rid = st.text_input("Report ID", placeholder="HLO-20261201-155901-F456C7")
    up = st.file_uploader("...or upload the Excel report and read its ID automatically", type=["xlsx"], key="verify_up")
    if up is not None and not rid:
        try:
            rid = (load_workbook(io.BytesIO(up.getvalue()), read_only=True).properties.keywords or "").strip()
            st.caption(f"Report ID found in the file: {rid or 'none'}")
        except Exception:
            st.error("That file could not be read as an Excel report.")
    if rid:
        if store is None:
            st.warning("The usage log is not connected, so reports cannot be verified.")
        else:
            hits = adm.find_report(rid)
            if hits:
                st.success("Genuine: this Report ID is in the server's usage log.")
                st.dataframe(pd.DataFrame(hits), width="stretch", hide_index=True)
            else:
                st.error("Not found. This ID is not in the usage log, so the report was not made by this site "
                         "(or was made before logging was switched on).")

# ---------------------------------------------------------------- controls
with tab_controls:
    cur = adm.settings()
    paused = st.toggle("Pause the website for everyone", value=adm.is_paused(), disabled=store is None,
                       help="Users see a 'temporarily paused' message. This admin page keeps working.")
    msg = st.text_area("Notice shown at the top of every page (leave empty for none)", value=adm.notice(),
                       disabled=store is None, max_chars=300)
    if st.button("Save controls", type="primary", disabled=store is None):
        try:
            adm.set_setting("paused", "1" if paused else "0")
            adm.set_setting("notice", msg.strip())
            st.success("Saved. Changes reach users within about 30 seconds.")
        except Exception as e:
            st.error(f"Could not save: {e}")
    st.info("To stop one specific person, remove their email in the app's Share settings on share.streamlit.io. "
            "The app only knows the name typed in the form, so it cannot block individuals itself.")

# ---------------------------------------------------------------- pick-lists
with tab_lists:
    from app_options import DEFAULT_OPTIONS
    st.write("One choice per line. Users always keep the extra 'Other (type manually)' option. "
             "Clear a box and save to go back to the built-in list.")
    edited = {}
    for field, default in DEFAULT_OPTIONS.items():
        current = adm.pick_list(field, default)
        edited[field] = st.text_area(field, value="\n".join(current), height=110, key=f"opt_{field}", disabled=store is None)
    if st.button("Save pick-lists", type="primary", disabled=store is None):
        import json
        try:
            for field, text in edited.items():
                values = [v.strip() for v in text.splitlines() if v.strip()]
                adm.set_setting(f"options::{field}", json.dumps(values) if values and values != DEFAULT_OPTIONS[field] else "")
            st.success("Saved. New choices appear for users within about 30 seconds.")
        except Exception as e:
            st.error(f"Could not save: {e}")
