import io
from pathlib import Path

import pytest

import comparison_engine as ce

FIX = Path(__file__).parent / "fixtures" / "helio_26_sample_log.csv"


def _synthetic(name, minutes_to_full, step):
    ts = list(range(0, minutes_to_full + 1, step))
    lv = [100 * t / minutes_to_full for t in ts]
    return ce._series(name, "log", ts, lv, [30] * len(ts), [4000] * len(ts), float(ts[-1]), "last")


def test_crossing_interpolates():
    import numpy as np
    assert ce.crossing_minute(np.array([0, 10.]), np.array([0, 100.]), 50) == pytest.approx(5)
    assert ce.crossing_minute(np.array([0, 10.]), np.array([0, 40.]), 50) is None


def test_compare_faster_device():
    c = ce.compare([_synthetic("A", 100, 10), _synthetic("B", 120, 1)])
    a, b = c["metrics"]
    assert a["t50"] == pytest.approx(50) and b["t100"] == pytest.approx(120)
    assert any("A reached 50% first" in f for f in c["findings"])


def test_needs_two_distinct_names():
    with pytest.raises(ValueError):
        ce.compare([_synthetic("A", 100, 10)])
    with pytest.raises(ValueError):
        ce.compare([_synthetic("A", 100, 10), _synthetic("a", 90, 10)])


def test_report_builds_and_has_sheets():
    from openpyxl import load_workbook
    data, _ = ce.build_comparison_report([_synthetic("A", 100, 10), _synthetic("B", 120, 5),
                                          _synthetic("C", 90, 3)], {"Tester": "T"})
    assert load_workbook(io.BytesIO(data)).sheetnames == ["Dashboard", "Comparison Summary", "Results", "Comparison Data"]


@pytest.mark.skipif(not FIX.exists(), reason="fixture missing")
def test_real_log_milestones():
    s = ce.load_series(io.BytesIO(FIX.read_bytes()), FIX.name, name="Helio 26")
    m = ce.compute_metrics(s)
    assert round(m["t50"]) == 47 and round(m["t100"]) == 137
