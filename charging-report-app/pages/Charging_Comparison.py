"""Charging comparison page: compare the charging tests of 2-3 devices."""
import datetime as dt
import io
import sys
from pathlib import Path

import streamlit as st

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import comparison_engine as ce
import admin_store
import pdf_report
import smart_loader
import ui_theme
from app_options import DEFAULT_OPTIONS
import report_engine as eng

ui_theme.setup("Helio Charging Comparison", "Charging Comparison",
               "Upload the charging data of 2 or 3 devices (a raw test log, or a manual summary table in Excel) "
               "and download one comparison report.")

OTHER, NOT_SET = "Other (type manually)", "(not specified)"
OPTIONS = {"Sample Type": "Sample / build type", "Charger Sample Type": "Charger sample type", "SW": "SW version",
           "Charger Adapter": "Charger adapter", "Battery": "Battery", "Device Info": "Device info",
           "Connector": "Connector"}        # form label -> key in app_options (the admin page can edit the lists)


def pick(container, label, detected, key):
    """Pick-list with a manual option. A value found in the file is offered as a choice and preselected."""
    options = admin_store.pick_list(OPTIONS[label], DEFAULT_OPTIONS[OPTIONS[label]])
    if not options:
        return container.text_input(label, value=detected or "", key=key).strip()
    choices = [NOT_SET] + options + ([detected] if detected and detected not in options else []) + [OTHER]
    choice = container.selectbox(label, choices, index=choices.index(detected) if detected in choices else 0, key=key)
    if choice == OTHER:
        return container.text_input(f"{label} - type manually", key=key + "_m").strip()
    return "" if choice == NOT_SET else choice


def date_field(container, label, key):
    """Shows today's date; the button beside it switches to a calendar for manual entry."""
    manual = st.session_state.get(key + "_manual", False)
    c_val, c_btn = container.columns([3, 1], vertical_alignment="bottom")
    if manual:
        value = c_val.date_input(label, value=dt.date.today(), format="DD/MM/YYYY", key=key + "_pick")
    else:
        value = dt.date.today()
        c_val.text_input(label, value=value.strftime("%d/%m/%Y"), disabled=True, key=key + "_today")
    c_btn.button("Use today" if manual else "✏️ Change", key=key + "_btn", width="stretch",
                 on_click=lambda: st.session_state.update({key + "_manual": not manual}))
    return value.strftime("%d/%m/%Y")


n = st.radio("Number of devices to compare", [2, 3], horizontal=True)
series, problems = [], []
cols = st.columns(n)
for k, col in enumerate(cols):
    with col:
        st.subheader(f"Device {k + 1}")
        up = st.file_uploader("Charging data (CSV or Excel)", type=["csv", "xlsx", "xlsm"], key=f"up{k}")
        if up is None:
            problems.append(f"Device {k + 1}: no file yet.")
            continue
        raw = up.getvalue()
        sheet, header_row = None, None
        try:
            if Path(up.name).suffix.lower() in (".xlsx", ".xlsm"):
                sheets = eng.list_sheets(io.BytesIO(raw), up.name)
                charging_sheets = smart_loader.qualifying_sheets(io.BytesIO(raw))
                if len(sheets) == 1:
                    sheet = sheets[0]
                elif len(charging_sheets) > 1:                    # never guess: a wrong sheet looks like wrong data
                    sheet = st.selectbox("Worksheet", sheets, index=None, key=f"sh{k}",
                                         placeholder="Choose the test sheet to use")
                    if sheet is None:
                        st.warning(f"This workbook has {len(charging_sheets)} charging sheets "
                                   f"({', '.join(charging_sheets)}). Choose one.")
                        problems.append(f"Device {k + 1}: choose a worksheet.")
                        continue
                else:
                    sheet = st.selectbox("Worksheet", sheets, index=smart_loader.best_sheet(io.BytesIO(raw)), key=f"sh{k}")
            kind = ce.detect_kind(io.BytesIO(raw), up.name, sheet)
            if kind == "log":
                st.caption("Detected: raw test log")
                header_row = None
                if not st.checkbox("Detect the header row automatically", True, key=f"auto{k}"):
                    header_row = int(st.number_input("Row containing the column headers", 1, 100, 1, key=f"hr{k}"))
            else:
                st.caption("Detected: manual summary table")
            tag = f"{up.name}|{sheet}|{header_row}"
            s = ce.load_series(io.BytesIO(raw), up.name, sheet, header_row)
        except Exception as e:
            st.error(str(e))
            problems.append(f"Device {k + 1}: {e}")
            continue
        s["name"] = st.text_input("Device name", value=s["info"].get("name") or Path(up.name).stem,
                                  key=f"nm{k}|{tag}").strip() or f"Device {k + 1}"
        with st.expander("Test details (optional)"):
            s["info"] = {lab: pick(st, lab, s["info"].get(lab), f"{lab}{k}|{tag}") for lab in OPTIONS}
        for note in s.get("load_notes", []):
            st.caption("ℹ️ " + note)
        st.success(f"{len(s['min'])} readings, {s['min'][-1]:.0f} min, {s['level'][0]:g}% to {s['level'].max():g}%")
        series.append(s)

st.divider()
c1, c2, c3 = st.columns(3)
tester = c1.text_input("Tester")
date = date_field(c2, "Testing date", "cmp_date")
extra = c3.text_input("Additional information")

if st.button("Generate comparison report", type="primary", disabled=len(series) < n):
    try:
        stamp = eng.make_stamp(repr([(x["name"], x["min"].tolist(), x["level"].tolist()) for x in series]),
                               tz_name=ui_theme.browser_timezone())
        data, cmp_ = ce.build_comparison_report(
            series, {"Tester": tester, "Testing Date": date, "Additional Information": extra}, stamp)
        admin_store.log_usage(stamp["id"], "Comparison", " vs ".join(cmp_["names"]), tester,
                              readings=sum(len(x["min"]) for x in series), tz_name=ui_theme.browser_timezone())
        try:                                                       # a PDF problem must never block the Excel report
            pdf = pdf_report.build_comparison_pdf(cmp_, series, {"Tester": tester, "Testing Date": date}, stamp)
        except Exception:
            pdf = None
        st.session_state["cmp"] = (data, cmp_, pdf)
    except Exception as e:
        st.session_state.pop("cmp", None)
        st.error(str(e))
elif len(series) < n:
    st.info("Upload a file for every device to enable the report.")

if "cmp" in st.session_state and len(series) == n:
    data, cmp_, pdf = st.session_state["cmp"]
    dl_xlsx, dl_pdf, _ = st.columns([1, 1, 2])
    dl_xlsx.download_button("⬇️ Download Excel report", data, ce.comparison_filename(cmp_["names"]),
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary",
                            width="stretch")
    if pdf:
        dl_pdf.download_button("⬇️ Download PDF report", pdf, ce.comparison_filename(cmp_["names"])[:-5] + ".pdf",
                               "application/pdf", width="stretch")
    st.subheader("Results")
    st.dataframe(cmp_["preview"], width="stretch", hide_index=True)
    st.subheader("Key findings")
    for f in cmp_["findings"]:
        st.write("• " + f)
    if cmp_["warnings"]:
        with st.expander(f"Checks ({len(cmp_['warnings'])})", expanded=True):
            for w in cmp_["warnings"]:
                st.warning(w)
