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


def test_report_carries_authentication_stamp():
    import datetime as dt
    csv_text = _log("datetime,level", lambda i: f"2026-12-01 10:{i // 60:02d}:{i % 60:02d},{min(100, i)}")
    loaded = sl.auto_load(io.BytesIO(csv_text.encode()), "t.csv")
    stamp = eng.make_stamp("x", dt.datetime(2026, 12, 1, 9, 57, 8, tzinfo=dt.timezone.utc), "Asia/Dhaka", "log.csv", "ab" * 32)
    assert stamp["id"].startswith("HLO-20261201-155708-")
    data, _ = eng.build_report(loaded["df"], META, {}, loaded["column_map"], stamp)
    wb = load_workbook(io.BytesIO(data))
    texts = [c.value for ws in (wb["Dashboard"], wb["Charging Summary"]) for row in ws.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith("Report ID")]
    assert len(texts) == 2
    alltext = " ".join(c.value for c in wb["Charging Summary"]["A"] if isinstance(c.value, str))
    assert "Asia/Dhaka, UTC+06:00" in alltext and "log.csv" in alltext
    assert wb["Dashboard"].oddFooter.left.text == stamp["id"] and wb.properties.keywords == stamp["id"]
    assert len(wb["Dashboard"]._images) == 1


def test_formulas_from_uploaded_text_are_neutralised():
    csv_text = "Datetime,Level,Notes\n" + "\n".join(
        f'2026-12-01 10:{i // 60:02d}:{i % 60:02d},{min(100, i)},{"=HYPERLINK(""http://x.example"",""c"")" if i == 3 else "ok"}'
        for i in range(40))
    loaded = sl.auto_load(io.BytesIO(csv_text.encode()), "t.csv")
    meta = dict(META, **{"Model Name": "=1+1", "Tester": "=cmd|' /C calc'!A0"})
    data, _ = eng.build_report(loaded["df"], meta, {}, loaded["column_map"])
    wb = load_workbook(io.BytesIO(data))
    formulas = [c.value for ws in wb for row in ws.iter_rows() for c in row if c.data_type == "f"]
    assert not any("HYPERLINK" in f or "cmd" in f or f.startswith("=1+1") for f in formulas)
    assert "=1+1" in [c.value for row in wb["Test Data"].iter_rows() for c in row]      # kept as visible text


def test_oversized_file_is_refused(monkeypatch):
    monkeypatch.setattr(sl, "MAX_ROWS", 10)
    with pytest.raises(ValueError, match="more than"):
        sl.auto_load(io.BytesIO(_log("Time,Level", lambda i: f"{i},{i}", 50).encode()), "big.csv")


def test_files_own_charging_stop_and_full_charge_columns_are_not_repeated():
    csv_text = _log("Datetime,Level,Charging Stop,Full Charge time,SN",
                    lambda i: f"2026-12-01 10:{i // 60:02d}:{i % 60:02d},{min(100, i)},{'17:40' if i == 0 else ''},"
                              f"{'3 Hour 10 mins' if i == 0 else ''},{i + 1}")
    wb = _report(csv_text)
    for sheet in ("Test Data", "Charging Summary"):
        heads = _headers(wb[sheet])
        assert "Full Charge time" not in heads and "17:40" not in [c.value for r in wb[sheet].iter_rows() for c in r]
    summary = _headers(wb["Charging Summary"])
    assert summary.count("Full Charge Time") == 1 and summary.count("Charging Stop") == 1
