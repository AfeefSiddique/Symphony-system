"""Charging & Discharging Report Generator - simple web version.

Run locally:   streamlit run app.py
All report logic lives in report_engine.py; this file is only the web page.
"""
import datetime as dt

import streamlit as st

import report_engine as eng

st.set_page_config(page_title="Charging Test Report Generator", page_icon="🔋", layout="centered")

st.title("Charging & Discharging Report Generator")
st.caption("Upload a test log, enter the test details, and download the formatted Excel report. "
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
            sheet_name = col_a.selectbox("Worksheet", eng.list_sheets(uploaded))
        except Exception as exc:                                   # unreadable workbook
            st.error(f"Could not read this Excel file: {exc}")
            st.stop()
    header_row = col_b.number_input("Row containing the column headers", min_value=1, value=1, step=1)
    try:
        df = eng.load_log(uploaded, uploaded.name, sheet_name=sheet_name, header_row=int(header_row))
    except ValueError as exc:
        st.error(str(exc))
        st.stop()
    except Exception as exc:
        st.error(f"Could not read the file: {exc}")
        st.stop()
    st.caption(f"Loaded {len(df)} records and {len(df.columns)} columns.")
    st.dataframe(df.head(8), width="stretch")

# ------------------------------------------------------------------ 2. test details
st.subheader("2. Test details")
col1, col2 = st.columns(2)
model_name = col1.text_input("Model name")
sample_type = col2.text_input("Sample / build type", placeholder="DVT, EVT, PVT ...")
testing_date = col1.text_input("Testing date", value=dt.date.today().strftime("%d/%m/%Y"))
tester = col2.text_input("Tester name")
report_type = col1.text_input("Report type", value="Charging & Discharging")
additional = col2.text_input("Additional information (optional)")

with st.expander("Device details (optional, shown on the Charging Summary sheet)"):
    d1, d2 = st.columns(2)
    extra_info = {
        "SW": d1.text_input("SW version"),
        "Charger Adapter": d2.text_input("Charger adapter", placeholder="18W"),
        "Charger Sample Type": d1.text_input("Charger sample type"),
        "Battery": d2.text_input("Battery", placeholder="6000mAh"),
        "Device Info": d1.text_input("Device info", placeholder="4+64GB"),
        "Connector": d2.text_input("Connector", placeholder="Type B-C"),
    }

# ------------------------------------------------------------------ column mapping
column_map = None
if df is not None:
    column_map = eng.detect_columns(df)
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
            data, analysis = eng.build_report(df, metadata, extra_info, column_map)
        st.session_state["result"] = {"data": data, "analysis": analysis,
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
    st.download_button("Download Excel report", data=result["data"], file_name=result["filename"],
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.markdown("**Charging milestones**")
    st.table({"Milestone": [r[0] for r in analysis["rows"]],
              "Time reached": [r[1] for r in analysis["rows"]],
              "Elapsed time": [r[2] for r in analysis["rows"]]})
    st.caption(analysis["note"])
    with st.expander("Data checks"):
        for line in analysis["checks"]:
            st.write("- " + line)
