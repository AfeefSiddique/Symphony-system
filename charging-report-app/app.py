"""Charging & Discharging Report Generator - simple web version.

Run locally:   streamlit run app.py
All report logic lives in report_engine.py; this file is only the web page.
"""
import datetime as dt
import hashlib

import streamlit as st

import report_engine as eng
import admin_store
import pdf_report
import smart_loader
import ui_theme
from app_options import DEFAULT_OPTIONS

ui_theme.setup("Helio Battery Report Generator", "Charging & Discharging Report Generator",
               "Upload a test log, enter the test details, and download the formatted Excel report. "
               "Files are processed in memory and are not stored.")

# ------------------------------------------------------------------ 1. test log
st.subheader("1. Test log")
uploaded = st.file_uploader("Original test log (.csv, .xlsx or .xlsm)", type=["csv", "xlsx", "xlsm"])

df = None
if uploaded is not None:
    is_excel = not uploaded.name.lower().endswith(".csv")
    col_a, col_b = st.columns(2)
    sheet_name = None
    if is_excel:
        try:
            sheets = eng.list_sheets(uploaded)
            charging_sheets = smart_loader.qualifying_sheets(uploaded)
            if len(charging_sheets) > 1:                           # never guess: a wrong sheet looks like wrong data
                sheet_name = col_a.selectbox("Worksheet", sheets, index=None,
                                             placeholder="Choose the test sheet to report on")
                if sheet_name is None:
                    st.warning(f"This workbook has {len(charging_sheets)} charging sheets "
                               f"({', '.join(charging_sheets)}). Choose the one you want the report for.")
                    st.stop()
            else:
                sheet_name = col_a.selectbox("Worksheet", sheets, index=smart_loader.best_sheet(uploaded))
        except Exception as exc:                                   # unreadable workbook
            st.error(f"Could not read this Excel file: {exc}")
            st.stop()
    auto_header = col_b.checkbox("Detect the header row automatically", value=True)
    header_row = None if auto_header else int(col_b.number_input("Row containing the column headers",
                                                                 min_value=1, value=1, step=1))
    try:
        loaded = smart_loader.auto_load(uploaded, uploaded.name, sheet_name, header_row)
        df, loaded_map = loaded["df"], loaded["column_map"]
    except ValueError as exc:
        st.error(str(exc))
        st.stop()
    except Exception as exc:
        st.error(f"Could not read the file: {exc}")
        st.stop()
    for note in loaded["notes"]:
        st.caption("ℹ️ " + note)
    st.caption(f"Loaded {len(df)} records and {len(df.columns)} columns.")
    st.dataframe(df.head(8), width="stretch")

# ------------------------------------------------------------------ pick-list settings
# Add or remove choices here. A field with an empty list is a plain text box.
# Every pick-list also offers "Other (type manually)".
OTHER = "Other (type manually)"
NOT_SET = "(not specified)"
FIELD_OPTIONS = DEFAULT_OPTIONS            # the admin page can override these lists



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


def pick(container, label, default=None, placeholder=""):
    """Pick-list with a manual option; a plain text box when the field has no preset choices."""
    options = admin_store.pick_list(label, FIELD_OPTIONS.get(label, []))
    key = "f_" + label
    if not options:
        return container.text_input(label, placeholder=placeholder, key=key).strip()
    choices = [NOT_SET] + options + [OTHER]
    index = choices.index(default) if default in choices else 0
    choice = container.selectbox(label, choices, index=index, key=key)
    if choice == OTHER:
        return container.text_input(f"{label} - type manually", key=key + "_manual").strip()
    return "" if choice == NOT_SET else choice


# ------------------------------------------------------------------ 2. test details
st.subheader("2. Test details")
col1, col2 = st.columns(2)
model_name = col1.text_input("Model name")
sample_type = pick(col2, "Sample / build type")
testing_date = date_field(col1, "Testing date", "main_date")
tester = col2.text_input("Tester name")
report_type = pick(col1, "Report type", default="Charging & Discharging")
additional = col2.text_input("Additional information (optional)")

with st.expander("Device details (optional, shown on the Charging Summary sheet)"):
    d1, d2 = st.columns(2)
    extra_info = {
        "SW": pick(d1, "SW version"),
        "Charger Adapter": pick(d2, "Charger adapter"),
        "Charger Sample Type": pick(d1, "Charger sample type"),
        "Battery": pick(d2, "Battery", placeholder="6000mAh"),
        "Device Info": pick(d1, "Device info", placeholder="4+64GB"),
        "Connector": pick(d2, "Connector", placeholder="Type USB-C"),
    }

# ------------------------------------------------------------------ column mapping
column_map = None
if df is not None:
    column_map = dict(loaded_map)                      # from the file loader (keeps the file's own headers)
    with st.expander("Column mapping (auto-detected - change only if a column was matched wrongly)"):
        options = ["(none)"] + list(df.columns)
        for key, label in [("datetime", "Date / time"), ("level", "Battery level"), ("temperature", "Temperature"),
                           ("voltage", "Voltage"), ("status", "Status")]:
            current = column_map.get(key)
            index = options.index(current) if current in options else 0
            choice = st.selectbox(label, options, index=index, key=f"map_{key}")
            column_map[key] = None if choice == "(none)" else choice

# ------------------------------------------------------------------ 3. generate
st.subheader("3. Report")
if st.button("Generate report", type="primary", disabled=df is None):
    metadata = {"Model Name": model_name, "Sample Type": sample_type, "Testing Date": testing_date,
                "Tester": tester, "Report Type": report_type, "Additional Information": additional}
    try:
        with st.spinner("Building the report..."):
            raw_bytes = uploaded.getvalue()
            stamp = eng.make_stamp(eng.fingerprint_of(df), tz_name=ui_theme.browser_timezone(),
                                   source_name=uploaded.name + (f" [sheet {sheet_name}]" if sheet_name else ""), source_sha256=hashlib.sha256(raw_bytes).hexdigest())
            data, analysis = eng.build_report(df, metadata, extra_info, column_map, stamp)
            admin_store.log_usage(stamp["id"], "Single report", model_name, tester, uploaded.name,
                                  hashlib.sha256(raw_bytes).hexdigest(), len(df), ui_theme.browser_timezone())
        try:                                                       # a PDF problem must never block the Excel report
            pdf = pdf_report.build_summary_pdf(metadata, extra_info, analysis, stamp)
        except Exception:
            pdf = None
        st.session_state["result"] = {"data": data, "analysis": analysis, "pdf": pdf,
                                      "filename": eng.report_filename(metadata)}
    except ValueError as exc:
        st.session_state.pop("result", None)
        st.error(str(exc))
    except Exception as exc:                                       # unexpected problem: show it, do not crash
        st.session_state.pop("result", None)
        st.error(f"Something went wrong while building the report: {exc}")

if df is None:
    st.info("Upload a test log to begin.")

result = st.session_state.get("result")
if result and df is not None:
    analysis = result["analysis"]
    st.success("Report ready.")
    dl_xlsx, dl_pdf, _ = st.columns([1, 1, 2])
    dl_xlsx.download_button("Download Excel report", data=result["data"], file_name=result["filename"],
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
    if result.get("pdf"):
        dl_pdf.download_button("Download PDF report", data=result["pdf"],
                               file_name=result["filename"].rsplit(".", 1)[0] + ".pdf",
                               mime="application/pdf", width="stretch")
    st.markdown("**Charging milestones**")
    st.table({"Milestone": [r[0] for r in analysis["rows"]],
              "Time reached": [r[1] for r in analysis["rows"]],
              "Elapsed time": [r[2] for r in analysis["rows"]]})
    st.caption(analysis["note"])
    with st.expander("Data checks"):
        for line in analysis["checks"]:
            st.write("- " + line)
