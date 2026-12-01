import io

import pytest
from openpyxl import load_workbook

import report_engine as eng
import smart_loader as sl

META = {"Model Name": "X", "Sample Type": "DVT", "Testing Date": "01/12/2026", "Tester": "T",
        "Report Type": "Charging", "Additional Information": ""}


def _report(csv_text):
    loaded = sl.auto_load(io.BytesIO(csv_text.encode()), "t.csv")
    data, _ = eng.build_report(loaded["df"], META, {}, loaded["column_map"])
    return load_workbook(io.BytesIO(data))


def _headers(ws):
    return [c.value for row in ws.iter_rows(min_row=1, max_row=15) for c in row
            if isinstance(c.value, str)]


def _log(header, row_fn, n=130):
    return header + "\n" + "\n".join(row_fn(i) for i in range(n))


def test_minimal_file_has_no_temperature_voltage_or_status():
    wb = _report(_log("Time (min),Battery %", lambda i: f"{i},{min(100, i)}"))
    assert len(wb["Dashboard"]._charts) == 1
    summary = _headers(wb["Charging Summary"])
    assert not any(w in summary for w in ("Temperature (°C)", "Voltage (mV)", "Status"))
    assert wb["Test Data"].max_column == 2
    assert "TEST DURATION" in _headers(wb["Dashboard"])


def test_extra_columns_appear_everywhere():
    wb = _report(_log("Datetime,Level,Power (W),Charger Mode,Note",
                      lambda i: f"2026-12-01 10:{i // 60:02d}:{i % 60:02d},{min(100, i)},{18 - i * 0.05:.1f},"
                                f"{'Fast' if i < 60 else 'Slow'},{'x' if i % 9 == 0 else ''}"))
    data_headers = _headers(wb["Test Data"])
    assert {"Power (W)", "Charger Mode", "Note"} <= set(data_headers)
    assert {"Power (W)", "Charger Mode", "Note"} <= set(_headers(wb["Charging Summary"]))
    assert len(wb["Dashboard"]._charts) == 2            # level + Power (W); text columns are not charted


def test_full_file_keeps_all_standard_charts():
    wb = _report(_log("datetime,level,temperature,voltage,status,current",
                      lambda i: f"2026-12-01 10:{i // 60:02d}:{i % 60:02d},{min(100, i)},{30 + i % 9},{3600 + i * 8},"
                                f"{'Charge' if i < 95 else 'Full'},{2 - i * 0.01:.2f}"))
    assert len(wb["Dashboard"]._charts) == 4
    assert {"Temperature (°C)", "Voltage (mV)", "Status"} <= set(_headers(wb["Charging Summary"]))


def test_chart_count_is_capped():
    cols = ",".join(f"m{k}" for k in range(10))
    wb = _report(_log(f"datetime,level,{cols}",
                      lambda i: f"2026-12-01 10:{i // 60:02d}:{i % 60:02d},{min(100, i)}," +
                                ",".join(str(i * (k + 1) % 17) for k in range(10))))
    assert len(wb["Dashboard"]._charts) == eng.MAX_DASH_CHARTS
    assert {f"m{k}" for k in range(10)} <= set(_headers(wb["Test Data"]))   # nothing is lost from the data sheet
