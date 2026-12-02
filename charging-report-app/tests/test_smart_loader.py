import io
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

import report_engine as eng
import smart_loader as sl

FIX = Path(__file__).parent / "fixtures" / "helio_26_sample_log.csv"


def _analyse(data, name, sheet=None):
    r = sl.auto_load(io.BytesIO(data), name, sheet)
    return r, eng.analyse_charging(r["df"], r["column_map"])


def _rows(a):
    return {r[0]: r[2] for r in a["rows"]}


@pytest.mark.skipif(not FIX.exists(), reason="fixture missing")
def test_original_log_unchanged():
    _, a = _analyse(FIX.read_bytes(), FIX.name)
    rows = _rows(a)
    assert rows["50% charged"] == "47 min" and rows["100% (Full Charge)"] == "2 h 17 min"


def test_semicolon_separate_date_time_percent_and_notes_above():
    n = 130
    t = pd.date_range("2026-03-04 23:00", periods=n, freq="1min")
    lv = np.minimum(100, np.arange(n) * 0.9 + 5).round()
    lines = ["Export", "Device: X", "", "Date;Time;Battery Level (%);Temp (C);Voltage (mV);Charging State"]
    lines += [f"{x:%d/%m/%Y};{x:%H:%M:%S};{l:.0f}%;30;3800;Charging" for x, l in zip(t, lv)]
    r, a = _analyse(("﻿" + "\n".join(lines)).encode(), "x.csv")
    assert r["header_row"] == 4 and a["ok"]
    assert _rows(a)["50% charged"] == "50 min"            # also across midnight


def test_elapsed_minutes_and_fractions():
    lines = ["Elapsed (min),SOC"] + [f"{i * 10},{min(1, 0.05 + i * 0.07):.2f}" for i in range(16)]
    r, a = _analyse("\n".join(lines).encode(), "e.csv")
    assert a["ok"] and _rows(a)["50% charged"] == "1 h 10 min"
    assert any("fraction" in n for n in r["notes"])


def test_clock_only_rolls_over_midnight():
    lines = ["Time,Level"] + [f"{(23 * 60 + i * 10) // 60 % 24:02d}:{(23 * 60 + i * 10) % 60:02d},{i * 8}" for i in range(14)]
    _, a = _analyse("\n".join(lines).encode(), "c.csv")
    assert a["ok"] and _rows(a)["50% charged"] == "1 h 10 min"


def test_no_charging_table_gives_clear_error():
    with pytest.raises(ValueError, match="No charging table"):
        sl.auto_load(io.BytesIO(b"name,city\nA,B\nC,D\n"), "bad.csv")


def test_qualifying_sheets_finds_every_charging_sheet(tmp_path):
    from openpyxl import Workbook
    wb = Workbook()
    for name in ("V2", "V3"):
        ws = wb.active if name == "V2" else wb.create_sheet(name)
        ws.title = name
        ws.append(["Time (min)", "Battery %"])
        for i in range(5):
            ws.append([i * 10, i * 20])
    wb.create_sheet("Notes").append(["just text"])
    path = tmp_path / "two.xlsx"
    wb.save(path)
    with open(path, "rb") as f:
        assert sl.qualifying_sheets(f) == ["V2", "V3"]
