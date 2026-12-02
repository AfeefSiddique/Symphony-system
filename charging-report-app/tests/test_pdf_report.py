import io
import subprocess
import shutil

import pytest

import comparison_engine as ce
import pdf_report as pr
import report_engine as eng
import smart_loader as sl

META = {"Model Name": "helio 63", "Sample Type": "DVT", "Testing Date": "02/12/2026", "Tester": "T",
        "Report Type": "Charging", "Additional Information": ""}


def _csv(n=60, extra=""):
    return "datetime,level,temperature,voltage,status" + extra + "\n" + "\n".join(
        f"2026-12-01 10:{i // 60:02d}:{i % 60:02d},{min(100, i)},30,{3600 + i},Charge" for i in range(n))


def _analysis(csv_text, meta=META, extra=None):
    loaded = sl.auto_load(io.BytesIO(csv_text.encode()), "t.csv")
    stamp = eng.make_stamp(eng.fingerprint_of(loaded["df"]), tz_name="Asia/Dhaka", source_name="t.csv")
    _, a = eng.build_report(loaded["df"], meta, extra or {}, loaded["column_map"], stamp)
    return a, stamp


def _text(pdf):
    if not shutil.which("pdftotext"):
        pytest.skip("pdftotext not available")
    return subprocess.run(["pdftotext", "-layout", "-", "-"], input=pdf, capture_output=True).stdout.decode()


def test_summary_pdf_has_content_and_stamp_on_every_page():
    a, stamp = _analysis(_csv(1500))                          # long enough for several pages
    pdf = pr.build_summary_pdf(META, {"Battery": "6000mAh"}, a, stamp)
    assert pdf.startswith(b"%PDF")
    text = _text(pdf)
    assert "CHARGING TEST SUMMARY" in text and "FULL CHARGE TIME" in text and "helio 63" in text
    pages = text.count("\f") or 1
    assert text.count(stamp["id"]) >= pages and "Page 1 of" in text


def test_user_text_cannot_inject_pdf_markup():
    meta = dict(META, **{"Model Name": '<img src="/etc/hostname"/><b>x</b>', "Additional Information": "<font size=40>A&B</font>"})
    a, stamp = _analysis(_csv(), meta)
    base_a, base_stamp = _analysis(_csv())
    evil = pr.build_summary_pdf(meta, {}, a, stamp)
    plain = pr.build_summary_pdf(META, {}, base_a, base_stamp)
    assert evil.count(b"/Subtype /Image") == plain.count(b"/Subtype /Image")        # no extra image was loaded
    assert "<img src" in _text(evil)                                                  # shown as plain text


def test_comparison_pdf_builds():
    def series(name, mins):
        ts = list(range(0, mins + 1, 5))
        return ce._series(name, "log", ts, [100 * t / mins for t in ts], [30] * len(ts), [4000] * len(ts), float(mins), "last")
    s = [series("A", 100), series("B", 120)]
    stamp = eng.make_stamp("c", tz_name="Asia/Dhaka")
    data, cmp_ = ce.build_comparison_report(s, {"Tester": "T"}, stamp)
    pdf = pr.build_comparison_pdf(cmp_, s, {"Tester": "T"}, stamp)
    assert pdf.startswith(b"%PDF") and "CHARGING COMPARISON SUMMARY" in _text(pdf)
