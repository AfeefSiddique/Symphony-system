"""Tests for report_engine, run with:  python -m pytest
The fixture is a real helio 26 charging log (101 records, last status 'FULL')."""
import io
import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import report_engine as eng  # noqa: E402

FIXTURE = Path(__file__).parent / "fixtures" / "helio_26_sample_log.csv"
META = {"Model Name": "helio 26", "Sample Type": "DVT", "Testing Date": "25/11/2026",
        "Tester": "Test User", "Report Type": "Charging", "Additional Information": ""}


def load_fixture():
    with open(FIXTURE, "rb") as f:
        return eng.load_log(io.BytesIO(f.read()), "log.csv")


@pytest.fixture()
def df():
    if not FIXTURE.exists():
        pytest.skip("real test log not present (it is excluded from git); copy it to tests/fixtures/ to run this test")
    return load_fixture()


def test_load_keeps_all_rows_and_text_values(df):
    assert len(df) == 101 and list(df.columns) == ["datetime", "level", "temperature", "voltage", "status"]
    assert df.loc[0, "level"] == "1"                       # readings are not altered


def test_detect_columns(df):
    m = eng.detect_columns(df)
    assert (m["datetime"], m["level"], m["temperature"], m["voltage"], m["status"]) == \
           ("datetime", "level", "temperature", "voltage", "status")


def test_milestones_on_real_log(df):
    a = eng.analyse_charging(df, eng.detect_columns(df))
    rows = {r[0]: r for r in a["rows"]}
    assert rows["50% charged"][1:] == ("25/11/2026 11:03", "47 min")
    assert rows["100% (Full Charge)"][1:] == ("25/11/2026 12:33", "2 h 17 min")
    assert rows["Charging Stop"][1:] == ("25/11/2026 12:58", "2 h 42 min")
    assert a["full_text"] == "2 hours 17 mins" and a["stop_text"] == "2 hours 42 mins"


def test_interval_table_shape(df):
    t = eng.analyse_charging(df, eng.detect_columns(df))["table"]
    assert t["level"].iloc[0] == 1 and t["level"].iloc[-1] == 100
    assert t["status"].iloc[-1] == "FULL"
    assert t["key"].sum() == 2                              # 100% row and stop row
    assert t["min"].is_monotonic_increasing


def test_stop_falls_back_to_last_record_when_no_status_change(df):
    df.loc[df.index[-1], "status"] = "Charge"
    a = eng.analyse_charging(df, eng.detect_columns(df))
    assert a["rows"][-1][1] == "25/11/2026 12:58"
    assert "last record of the log" in a["note"]


def test_data_checks_report_duplicates_and_gaps(df):
    checks = " ".join(eng.analyse_charging(df, eng.detect_columns(df))["checks"])
    assert "Duplicate timestamps: 3" in checks and "Charge x100" in checks and "FULL x1" in checks


def test_unsorted_input_is_handled(df):
    shuffled = df.sample(frac=1, random_state=3).reset_index(drop=True)
    a = eng.analyse_charging(shuffled, eng.detect_columns(shuffled))
    assert a["rows"][2][2] == "2 h 17 min"


def test_previously_generated_report_is_rejected(df):
    """Loading the Dashboard sheet of an old report (instead of the raw log) must give a clear error."""
    data, _ = eng.build_report(df, META)
    bad = eng.load_log(io.BytesIO(data), "old_report.xlsx", sheet_name="Dashboard", header_row=1)
    with pytest.raises(ValueError, match="previously generated report"):
        eng.analyse_charging(bad, eng.detect_columns(bad))


def test_new_report_can_be_reused_as_input(df):
    """The Test Data sheet of a new report is a clean table, so it still works as a log."""
    data, _ = eng.build_report(df, META)
    again = eng.load_log(io.BytesIO(data), "report.xlsx", sheet_name="Test Data", header_row=7)
    assert eng.analyse_charging(again, eng.detect_columns(again))["rows"][2][2] == "2 h 17 min"


def test_missing_time_column_gives_clear_error(df):
    with pytest.raises(ValueError, match="date/time"):
        eng.build_report(df.drop(columns=["datetime"]), META)


def test_unsupported_extension():
    with pytest.raises(ValueError, match="Supported input formats"):
        eng.load_log(io.BytesIO(b"x"), "log.txt")


def test_excel_input_with_header_on_row_3():
    wb = Workbook(); ws = wb.active; ws.title = "Log"
    ws.append(["title"]); ws.append([]); ws.append(["datetime", "level", "temperature", "voltage", "status"])
    ws.append(["11/25/2026 10:16", 1, 33, 3516, "Charge"]); ws.append(["11/25/2026 10:17", 2, 35, 3589, "Charge"])
    buf = io.BytesIO(); wb.save(buf)
    assert eng.list_sheets(io.BytesIO(buf.getvalue())) == ["Log"]
    out = eng.load_log(io.BytesIO(buf.getvalue()), "log.xlsx", sheet_name="Log", header_row=3)
    assert len(out) == 2 and out.columns[0] == "datetime"


def test_report_workbook_content(df):
    data, _ = eng.build_report(df, META, {"Battery": "6000mAh", "Charger Adapter": "18W", "Connector": ""})
    wb = load_workbook(io.BytesIO(data))
    assert wb.sheetnames == ["Dashboard", "Charging Summary", "Test Data"]
    td = wb["Test Data"]
    assert td.max_column == 5 and td.max_row == 8 + 100        # only the source table: no helper columns
    assert isinstance(td["B8"].value, int) and isinstance(td["D8"].value, int)   # numbers, not text
    assert len(wb["Dashboard"]._charts) == 3
    texts = [c.value for row in wb["Charging Summary"].iter_rows() for c in row if c.value is not None]
    assert "2 hours 17 mins" in texts and "2 hours 42 mins" in texts
    assert "6000mAh" in texts and "Connector" not in texts      # blank optional fields are skipped


def test_blank_details_use_defaults(df):
    data, _ = eng.build_report(df, {"Model Name": "", "Report Type": ""})
    wb = load_workbook(io.BytesIO(data))
    assert wb["Test Data"]["B3"].value == "Not specified"


def test_report_filename():
    assert eng.report_filename({"Model Name": "helio 26"}) == "helio_26_Professional_Report.xlsx"
    assert eng.report_filename({}) == "Charging_Test_Professional_Report.xlsx"
