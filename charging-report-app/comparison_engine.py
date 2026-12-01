"""Charging comparison engine: compares the charging tests of 2-3 devices.

Each device is loaded as a "series" (elapsed minutes, battery level, temperature, voltage) from either
  * a raw log (datetime / level / temperature / voltage / status), or
  * a manual summary table (Iteration Time, Taken Time/Minutes, Battery Percentage ...).

Milestone times are found by linear interpolation between readings, so devices logged at different intervals
(1 minute against 10 minutes) are compared fairly.

Public functions
    detect_kind(file, filename, sheet)            -> "table" | "log"
    load_series(file, filename, sheet, header_row, name) -> series dict
    compute_metrics(series) / compare(series_list)
    build_comparison_report(series_list, meta)    -> (xlsx bytes, comparison)
"""
from __future__ import annotations

import datetime as dt
import io
import re
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart import BarChart, Reference, ScatterChart, Series
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties, RichTextProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import report_engine as eng
import smart_loader
from report_engine import BLUE, INK, LIGHT_BLUE, LINE, MUTED, NAVY, PALE, WHITE

MILESTONES = (50, 80, 100)          # battery levels whose times are compared (%)
INTERVAL_MIN = 10                   # row spacing of the "battery level at elapsed time" table
MAX_DEVICES = 3
DEVICE_COLORS = ["0B6B5F", "D28B45", "3E5C76"]
BEST_FILL = "E2F0D9"
INFO_KEYS = ["Sample Type", "Charger Sample Type", "SW", "Charger Adapter", "Battery", "Device Info", "Connector"]


# ----------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------
def _blank(v):
    return v is None or (isinstance(v, float) and np.isnan(v)) or (isinstance(v, str) and not v.strip())


def _is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and not (isinstance(v, float) and np.isnan(v))


def _clock_minutes(v):
    if isinstance(v, (dt.datetime, dt.time)):
        return v.hour * 60 + v.minute + v.second / 60
    return None


def _minutes_from_text(v):
    if _is_num(v):
        return float(v)
    if isinstance(v, str):
        parts = re.findall(r"(\d+(?:\.\d+)?)\s*(hours?|hrs?|h|minutes?|mins?|m)(?![a-z])", v.lower())
        if parts:
            return sum(float(n) * (60 if u.startswith("h") else 1) for n, u in parts)
        try:
            return float(v)
        except ValueError:
            return None
    return None


def fmt_min(m):
    if m is None or (isinstance(m, float) and np.isnan(m)):
        return "-"
    m = int(round(m)); h, mm = divmod(m, 60)
    return f"{h} h {mm:02d} min" if h else f"{mm} min"


def crossing_minute(t, level, target):
    """First time the level reaches `target`, interpolated linearly between the two surrounding readings."""
    hit = np.where(level >= target)[0]
    if len(hit) == 0:
        return None
    i = hit[0]
    if i == 0:
        return float(t[0])
    l0, l1, t0, t1 = level[i - 1], level[i], t[i - 1], t[i]
    return float(t0 + (target - l0) * (t1 - t0) / (l1 - l0))


def _time_weighted_mean(t, y):
    ok = np.isfinite(y)
    t, y = t[ok], y[ok]
    if len(t) == 0:
        return None
    if len(t) == 1 or t[-1] == t[0]:
        return float(y.mean())
    return float(np.sum((y[:-1] + y[1:]) / 2 * np.diff(t)) / (t[-1] - t[0]))


def _normalise_voltage(v):
    """Voltages below 10 are assumed to be volts and are converted to millivolts."""
    v = np.asarray(v, dtype=float)
    if np.isfinite(v).any() and np.nanmax(v) < 10:
        return v * 1000, True
    return v, False


def _series(name, kind, t, level, temp, volt, stop_min, stop_basis, info=None, checks=None):
    t = np.asarray(t, dtype=float)
    order = np.argsort(t, kind="stable")
    volt, converted = _normalise_voltage(volt)
    checks = list(checks or [])
    if converted:
        checks.append("Voltage was given in volts and was converted to millivolts.")
    steps = np.diff(t[order])
    return {"name": name, "kind": kind, "min": t[order], "level": np.asarray(level, float)[order],
            "temp": np.asarray(temp, float)[order], "volt": volt[order], "stop_min": stop_min,
            "stop_basis": stop_basis, "info": dict(info or {}), "checks": checks,
            "interval_min": float(np.median(steps[steps > 0])) if (steps > 0).any() else 0.0}


# ----------------------------------------------------------------------------
# Loading: raw log
# ----------------------------------------------------------------------------
def series_from_log(df, name, column_map=None):
    cm = column_map or eng.detect_columns(df)
    a = eng.analyse_charging(df, cm)
    if not a["ok"]:
        raise ValueError(a["note"])
    w, stop = a["work"], a["idx"]["stop"]
    return _series(name, "log", w["min"], w["level"], w["temp"], w["volt"],
                   None if stop is None else float(w.loc[stop, "min"]), a["stop_basis"] or "last record")


# ----------------------------------------------------------------------------
# Loading: manual summary table
# ----------------------------------------------------------------------------
_HDR_LEVEL = re.compile(r"battery\s*(percentage|level|%)|^level$|^soc$", re.I)
_HDR_TIME = re.compile(r"taken\s*time|elapsed|iteration\s*time", re.I)
_INFO_MAP = {"model": "name", "hs sample type": "Sample Type", "sample type": "Sample Type",
             "charger sample type": "Charger Sample Type", "sw": "SW", "charger adapter": "Charger Adapter",
             "battery": "Battery", "device info": "Device Info", "connector": "Connector", "date": "Date"}


def _find_table_header(ws, max_rows=40):
    for row in ws.iter_rows(min_row=1, max_row=max_rows):
        texts = {c.column: str(c.value).strip() for c in row if isinstance(c.value, str)}
        if any(_HDR_LEVEL.search(v) for v in texts.values()) and any(_HDR_TIME.search(v) for v in texts.values()):
            return row[0].row, texts
    return None


def detect_kind(file, filename, sheet_name=None):
    """'table' for a manual summary table (Excel only), otherwise 'log'."""
    if Path(filename).suffix.lower() not in (".xlsx", ".xlsm"):
        return "log"
    file.seek(0)
    wb = load_workbook(file, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.worksheets[0]
    return "table" if _find_table_header(ws) else "log"


def _read_info(ws, header_row):
    info = {}
    for row in ws.iter_rows(min_row=1, max_row=header_row - 1):
        cells = [c for c in row if c.value is not None]
        for idx, c in enumerate(cells):
            if not isinstance(c.value, str):
                continue
            text = c.value.strip()
            if ":" in text:
                label, value = (p.strip() for p in text.split(":", 1))
            else:
                label, value = text, ""
            key = _INFO_MAP.get(label.lower())
            if not key:
                continue
            if not value and idx + 1 < len(cells):
                nxt = cells[idx + 1].value
                if not (isinstance(nxt, str) and _INFO_MAP.get(nxt.strip().rstrip(":").lower())):
                    value = nxt
            if isinstance(value, dt.datetime):
                value = value.strftime("%d/%m/%Y")
            if not _blank(value):
                info.setdefault(key, str(value).strip())
    return info


def series_from_summary_table(file, sheet_name=None, name=None):
    file.seek(0)
    wb = load_workbook(file, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.worksheets[0]
    found = _find_table_header(ws)
    if not found:
        raise ValueError("No charging table was found (looking for 'Battery Percentage' with 'Taken Time' or "
                         "'Iteration Time' headers).")
    hr, texts = found
    col = lambda pat: next((c for c, v in texts.items() if re.search(pat, v, re.I)), None)
    c_level = next(c for c, v in texts.items() if _HDR_LEVEL.search(v))
    c_taken, c_iter = col(r"taken\s*time|elapsed"), col(r"iteration\s*time")
    c_temp, c_volt = col(r"temp"), col(r"voltage")
    c_stop, c_full = col(r"charging\s*stop"), col(r"full\s*charge")

    rows, started = [], False
    for r in range(hr + 1, ws.max_row + 1):
        if _is_num(ws.cell(r, c_level).value):
            started = True
            rows.append(r)
        elif started:
            break
    if len(rows) < 2:
        raise ValueError("The charging table has fewer than two readings.")

    checks = []
    level = np.array([float(ws.cell(r, c_level).value) for r in rows])
    if level.max() <= 1.0:
        level = level * 100                                  # stored as fractions (0.55)
    clocks = [_clock_minutes(ws.cell(r, c_iter).value) if c_iter else None for r in rows]
    taken = [_minutes_from_text(ws.cell(r, c_taken).value) if c_taken else None for r in rows]
    iter_t = None
    if all(c is not None for c in clocks):
        iter_t, offset, prev = [], 0.0, clocks[0]
        for c in clocks:
            if c < prev - 1:                                 # passed midnight
                offset += 1440
            iter_t.append(c + offset - clocks[0]); prev = c
    if all(x is not None for x in taken):
        t = np.array(taken, float)
        if iter_t is not None and np.max(np.abs(np.array(iter_t) - t)) > 1.5:
            checks.append("The 'Taken Time' column and the clock times in the sheet disagree by more than 1.5 minutes.")
    elif iter_t is not None:
        t = np.array(iter_t, float)
    else:
        raise ValueError("The charging table has no usable time column (Taken Time / Iteration Time).")

    def numeric_col(c):
        if not c:
            return np.full(len(rows), np.nan)
        return np.array([float(ws.cell(r, c).value) if _is_num(ws.cell(r, c).value) else np.nan for r in rows])
    temp, volt = numeric_col(c_temp), numeric_col(c_volt)

    stop_min, basis = None, "last reading in the table"
    if c_stop:
        for r in range(hr + 1, rows[-1] + 1):
            v = ws.cell(r, c_stop).value
            if _blank(v):
                continue
            clock = _clock_minutes(v)
            if clock is not None and clocks[0] is not None:
                stop_min, basis = float((clock - clocks[0]) % 1440), "'Charging Stop' time typed in the sheet"
            elif _minutes_from_text(v) is not None:
                stop_min, basis = _minutes_from_text(v), "'Charging Stop' value typed in the sheet"
            break
    if c_full:
        typed = next((_minutes_from_text(ws.cell(r, c_full).value) for r in range(hr + 1, rows[-1] + 1)
                      if not _blank(ws.cell(r, c_full).value)), None)
        t100 = crossing_minute(t, level, 100)
        if typed is not None and t100 is not None and abs(typed - t100) > 3:
            checks.append(f"The typed 'Full Charge time' ({fmt_min(typed)}) differs from the table "
                          f"({fmt_min(t100)}).")
    info = _read_info(ws, hr)
    return _series(name or info.get("name") or ws.title, "table", t, level, temp, volt, stop_min, basis,
                   {k: v for k, v in info.items() if k != "name"} | ({"name": info["name"]} if "name" in info else {}),
                   checks)


def load_series(file, filename, sheet_name=None, header_row=None, name=None):
    """Load one device from a raw log or a manual summary table (detected automatically)."""
    if detect_kind(file, filename, sheet_name) == "table":
        return series_from_summary_table(file, sheet_name, name)
    loaded = smart_loader.auto_load(file, filename, sheet_name, header_row)
    s = series_from_log(loaded["df"], name or Path(filename).stem, loaded["column_map"])
    s["load_notes"] = loaded["notes"]
    return s


# ----------------------------------------------------------------------------
# Metrics and comparison
# ----------------------------------------------------------------------------
def compute_metrics(s):
    t, L = s["min"], s["level"]
    m = {"name": s["name"], "start_level": float(L[0])}
    for target in MILESTONES:
        m[f"t{target}"] = crossing_minute(t, L, target)
    m["t_stop"] = s["stop_min"] if s["stop_min"] is not None else float(t[-1])
    m["rate_all"] = (100 - L[0]) / m["t100"] if m["t100"] else None
    m["rate_0_50"] = (50 - L[0]) / m["t50"] if m["t50"] and L[0] < 50 else None
    m["rate_50_100"] = 50 / (m["t100"] - m["t50"]) if m["t50"] is not None and m["t100"] and m["t100"] > m["t50"] else None
    temp = s["temp"]
    if np.isfinite(temp).any():
        ip = int(np.nanargmax(temp))
        first = float(temp[np.isfinite(temp)][0])
        m.update(temp_peak=float(temp[ip]), temp_peak_min=float(t[ip]), temp_peak_level=float(L[ip]),
                 temp_mean=_time_weighted_mean(t, temp), temp_rise=float(temp[ip]) - first)
    volt = s["volt"]
    if np.isfinite(volt).any():
        m.update(volt_peak=float(np.nanmax(volt)), volt_end=float(volt[np.isfinite(volt)][-1]))
    return m


# (label, key, number format, better: "low" | "high" | None, difference format)
RESULT_ROWS = [
    ("Start battery level (%)", "start_level", "0", None, "+0;-0;0"),
    ("Time to 50% (min)", "t50", "0", "low", "+0;-0;0"),
    ("Time to 80% (min)", "t80", "0", "low", "+0;-0;0"),
    ("Time to 100% - Full Charge Time (min)", "t100", "0", "low", "+0;-0;0"),
    ("Charging stop (min)", "t_stop", "0", "low", "+0;-0;0"),
    ("Average charge rate, start to 100% (%/min)", "rate_all", "0.00", "high", "+0.00;-0.00;0.00"),
    ("Average charge rate 0-50% (%/min)", "rate_0_50", "0.00", "high", "+0.00;-0.00;0.00"),
    ("Average charge rate 50-100% (%/min)", "rate_50_100", "0.00", "high", "+0.00;-0.00;0.00"),
    ("Peak temperature (°C)", "temp_peak", "0.0", "low", "+0.0;-0.0;0.0"),
    ("Minutes into the charge at peak temperature", "temp_peak_min", "0", None, "+0;-0;0"),
    ("Battery level at peak temperature (%)", "temp_peak_level", "0", None, "+0;-0;0"),
    ("Average temperature (°C, time-weighted)", "temp_mean", "0.0", "low", "+0.0;-0.0;0.0"),
    ("Temperature rise from start (°C)", "temp_rise", "0.0", "low", "+0.0;-0.0;0.0"),
    ("Peak voltage (mV)", "volt_peak", "0", None, "+0;-0;0"),
    ("Final voltage (mV)", "volt_end", "0", None, "+0;-0;0"),
]


def _findings(ms):
    names = [m["name"] for m in ms]
    out = []
    phrases = {"t50": ("reached 50% first", "reached 50%"), "t100": ("reached 100% first", "reached 100%"),
               "t_stop": ("finished charging first", "finished charging")}
    for key, (first_txt, same_txt) in phrases.items():
        vals = sorted((m[key], m["name"]) for m in ms if m.get(key) is not None)
        if len(vals) < 2:
            continue
        gap = vals[-1][0] - vals[0][0]
        if gap < 1:
            out.append(f"All devices {same_txt} at about the same time ({fmt_min(vals[0][0])}).")
        else:
            out.append(f"{vals[0][1]} {first_txt}, at {fmt_min(vals[0][0])}: {fmt_min(gap)} ahead of "
                       f"{vals[-1][1]} ({fmt_min(vals[-1][0])}).")
    for m in ms:
        if m.get("t100") is None:
            out.append(f"{m['name']} did not reach 100% in the data.")
    temps = sorted((m["temp_peak"], m["name"]) for m in ms if m.get("temp_peak") is not None)
    if len(temps) >= 2:
        if temps[-1][0] - temps[0][0] < 0.5:
            out.append(f"Peak temperatures were similar ({temps[0][0]:.1f} to {temps[-1][0]:.1f} °C).")
        else:
            out.append(f"{temps[0][1]} had the lowest peak temperature ({temps[0][0]:.1f} °C); "
                       f"{temps[-1][1]} peaked at {temps[-1][0]:.1f} °C.")
    return out


def compare(series_list):
    if not 2 <= len(series_list) <= MAX_DEVICES:
        raise ValueError(f"Compare between 2 and {MAX_DEVICES} devices.")
    names = [s["name"] for s in series_list]
    if len({n.strip().lower() for n in names}) < len(names):
        raise ValueError("Give each device a different name.")
    ms = [compute_metrics(s) for s in series_list]

    warnings = []
    starts = [m["start_level"] for m in ms]
    if max(starts) - min(starts) > 2:
        warnings.append("Starting battery levels differ (" + ", ".join(f"{n}: {v:g}%" for n, v in zip(names, starts)) +
                        "). Times are measured from each device's own start, so they are not directly comparable.")
    adapters = {s["info"].get("Charger Adapter") for s in series_list if s["info"].get("Charger Adapter")}
    if len(adapters) > 1:
        warnings.append("The charger adapters differ (" + ", ".join(sorted(adapters)) + "); charging speed depends "
                        "on the charger, so compare with care.")
    for s in series_list:
        if s["interval_min"] > 2:
            warnings.append(f"{s['name']}: readings are about {s['interval_min']:g} minutes apart, so its milestone "
                            "times are interpolated estimates.")
        warnings += [f"{s['name']}: {c}" for c in s["checks"]]
    for m in ms:
        if m.get("t100") is None:
            warnings.append(f"{m['name']}: 100% was not reached, so its 100% time and charge rates are missing.")

    top = max(m["t_stop"] for m in ms)
    grid = np.arange(0, top + 1e-9, INTERVAL_MIN)
    interval = pd.DataFrame({"Elapsed (min)": grid})
    for s in series_list:
        vals = np.interp(grid, s["min"], s["level"])
        vals[(grid > s["min"][-1]) | (grid < s["min"][0])] = np.nan
        interval[s["name"]] = vals

    rows = [r for r in RESULT_ROWS if any(m.get(r[1]) is not None for m in ms)]
    preview = pd.DataFrame({"Metric": [r[0] for r in rows]})
    for m in ms:
        preview[m["name"]] = [None if m.get(r[1]) is None else round(m[r[1]], 2) for r in rows]
    return {"names": names, "metrics": ms, "rows": rows, "findings": _findings(ms), "warnings": warnings,
            "interval": interval, "preview": preview}


# ----------------------------------------------------------------------------
# Excel report
# ----------------------------------------------------------------------------
_thin = Side(style="thin", color=LINE)
_BOX = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
_fill = lambda c: PatternFill("solid", fgColor=c)


def _put(ws, r, c1, c2, value, font, fill=None, align="center", border=True, wrap=False, fmt=None):
    if c2 > c1:
        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    cell = ws.cell(r, c1, value)
    cell.font, cell.alignment = font, Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if fmt:
        cell.number_format = fmt
    for cc in range(c1, c2 + 1):
        if fill:
            ws.cell(r, cc).fill = fill
        if border:
            ws.cell(r, cc).border = _BOX
    return cell


def _txt(sz):
    return RichText(bodyPr=RichTextProperties(),
                    p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=sz)), endParaRPr=CharacterProperties())])


def build_comparison_report(series_list, meta=None, stamp=None):
    """series_list: 2-3 series (see load_series). meta: Tester, Testing Date, Additional Information.
    Returns (xlsx bytes, comparison dict)."""
    cmp_ = compare(series_list)
    names, ms, rows = cmp_["names"], cmp_["metrics"], cmp_["rows"]
    nd, meta = len(series_list), meta or {}
    H = Font(name="Aptos", size=10, bold=True, color=WHITE)
    LAB = Font(name="Aptos", size=10, bold=True, color=BLUE)
    VAL = Font(name="Aptos", size=10, color=INK)

    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    summ = wb.create_sheet("Comparison Summary")
    res_ws = wb.create_sheet("Results")
    data = wb.create_sheet("Comparison Data")

    # ---------------- Comparison Data (raw series; the charts read from here) ----------------
    data.sheet_view.showGridLines = False
    blocks = []
    for k, s in enumerate(series_list):
        c0 = 1 + 5 * k
        _put(data, 1, c0, c0 + 3, names[k], H, _fill(DEVICE_COLORS[k]))
        for c, text in enumerate(["Elapsed (min)", "Battery level (%)", "Temperature (°C)", "Voltage (mV)"], start=c0):
            _put(data, 2, c, c, text, H, _fill(BLUE), wrap=True)
            data.column_dimensions[get_column_letter(c)].width = 15
        data.column_dimensions[get_column_letter(c0 + 4)].width = 3
        for i in range(len(s["min"])):
            for c, arr in enumerate([s["min"], s["level"], s["temp"], s["volt"]], start=c0):
                v = arr[i]
                data.cell(3 + i, c, None if not np.isfinite(v) else round(float(v), 3)).font = VAL
        blocks.append((c0, 3, 2 + len(s["min"])))
    data.row_dimensions[2].height = 30

    # ---------------- Layout shared by the table sheets ----------------
    ncols = 1 + nd + (nd - 1)
    dcol = lambda k: 2 + k                        # value column of device k
    diffcol = lambda k: 2 + nd + (k - 1)          # difference column of device k (k >= 1)
    sub = "   |   ".join(x for x in [" vs ".join(names),
                                    f"Tester: {meta['Tester']}" if meta.get("Tester") else "",
                                    f"Date: {meta['Testing Date']}" if meta.get("Testing Date") else "",
                                    meta.get("Additional Information") or ""] if x)

    def setup_sheet(ws, title):
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = 90
        _put(ws, 1, 1, ncols, title, Font(name="Aptos Display", size=16, bold=True, color=WHITE), _fill(NAVY), border=False)
        ws.row_dimensions[1].height = 45
        _put(ws, 2, 1, ncols, sub, Font(name="Aptos", size=10, italic=True, color=MUTED), border=False)
        ws.row_dimensions[2].height = 24
        ws.column_dimensions["A"].width = 46
        for c in range(2, ncols + 1):
            ws.column_dimensions[get_column_letter(c)].width = 20
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.page_margins.left = ws.page_margins.right = 0.35

    def header(ws, r, first_label):
        _put(ws, r, 1, 1, first_label, H, _fill(BLUE), wrap=True)
        for k in range(nd):
            _put(ws, r, dcol(k), dcol(k), names[k], H, _fill(DEVICE_COLORS[k]), wrap=True)
        for k in range(1, nd):
            _put(ws, r, diffcol(k), diffcol(k), f"Difference ({names[k]} - {names[0]})", H, _fill(BLUE), wrap=True)
        ws.row_dimensions[r].height = 40

    # ---------------- Comparison Summary: battery level at elapsed time, findings, checks ----------------
    setup_sheet(summ, "CHARGING COMPARISON SUMMARY")
    r = 4
    header(summ, r, "BATTERY LEVEL (%) AT ELAPSED TIME (min)"); r += 1
    for i, row in cmp_["interval"].iterrows():
        fill = _fill(WHITE if i % 2 == 0 else PALE)
        _put(summ, r, 1, 1, int(row["Elapsed (min)"]), LAB, _fill(LIGHT_BLUE))
        lv = [None if np.isnan(row[n]) else float(row[n]) for n in names]
        for k in range(nd):
            _put(summ, r, dcol(k), dcol(k), lv[k], VAL, fill, fmt="0.0")
        for k in range(1, nd):
            d = None if lv[k] is None or lv[0] is None else lv[k] - lv[0]
            _put(summ, r, diffcol(k), diffcol(k), d, VAL, fill, fmt="+0.0;-0.0;0.0")
        summ.row_dimensions[r].height = 20
        r += 1
    r += 1
    for title, lines in (("KEY FINDINGS", cmp_["findings"]),
                         ("CHECKS", cmp_["warnings"] or ["No inconsistencies were found between the devices."])):
        _put(summ, r, 1, ncols, title, H, _fill(BLUE)); summ.row_dimensions[r].height = 24; r += 1
        for line in lines or ["-"]:
            _put(summ, r, 1, ncols, line, VAL, _fill(WHITE), wrap=True)
            summ.row_dimensions[r].height = 36 if len(line) > 110 else 22
            r += 1
        r += 1
    _put(summ, r, 1, ncols,
         "Milestone times are found by linear interpolation between readings, measured from each device's first reading. "
         "Results depend on the charger, starting level, room temperature and software, so compare tests made under the same conditions.",
         Font(name="Aptos", size=8, italic=True, color=MUTED), border=False, wrap=True)
    summ.row_dimensions[r].height = 34
    summ.print_area = f"A1:{get_column_letter(ncols)}{r}"

    # ---------------- Results: test information and all metrics ----------------
    setup_sheet(res_ws, "CHARGING COMPARISON RESULTS")
    r = 4
    info_rows = [key for key in INFO_KEYS if any(s["info"].get(key) for s in series_list)]
    if info_rows:
        header(res_ws, r, "TEST INFORMATION"); r += 1
        for key in info_rows:
            _put(res_ws, r, 1, 1, key, LAB, _fill(LIGHT_BLUE))
            for k, s in enumerate(series_list):
                _put(res_ws, r, dcol(k), dcol(k), s["info"].get(key) or "-", VAL, _fill(WHITE), wrap=True)
            for k in range(1, nd):
                _put(res_ws, r, diffcol(k), diffcol(k), None, VAL, _fill(PALE))
            res_ws.row_dimensions[r].height = 24
            r += 1
        r += 1
    header(res_ws, r, "RESULTS"); r += 1
    milestone_rows = []
    for i, (label, key, fmt, better, dfmt) in enumerate(rows):
        vals = [m.get(key) for m in ms]
        fill = _fill(WHITE if i % 2 == 0 else PALE)
        _put(res_ws, r, 1, 1, label, LAB, _fill(LIGHT_BLUE), wrap=True)
        present = [v for v in vals if v is not None]
        best = None
        if better and len(present) >= 2 and max(present) - min(present) > 1e-9:
            best = min(present) if better == "low" else max(present)
        for k, v in enumerate(vals):
            is_best = best is not None and v is not None and abs(v - best) < 1e-9
            _put(res_ws, r, dcol(k), dcol(k), None if v is None else float(v),
                 Font(name="Aptos", size=10, bold=is_best, color=INK), _fill(BEST_FILL) if is_best else fill, fmt=fmt)
        for k in range(1, nd):
            d = None if vals[k] is None or vals[0] is None else float(vals[k] - vals[0])
            _put(res_ws, r, diffcol(k), diffcol(k), d, VAL, fill, fmt=dfmt)
        if key in ("t50", "t80", "t100", "t_stop"):
            milestone_rows.append((dict(t50="50%", t80="80%", t100="100%", t_stop="Charging stop")[key], vals))
        res_ws.row_dimensions[r].height = 24
        r += 1
    r += 1
    _put(res_ws, r, 1, ncols, "Green cells mark the best value in a row (faster, higher charge rate or cooler).",
         Font(name="Aptos", size=8, italic=True, color=MUTED), border=False)
    res_ws.print_area = f"A1:{get_column_letter(ncols)}{r}"

    # chart data for the milestone bars (short labels, kept on the data sheet)
    mc = 1 + 5 * nd
    time_rows = {}
    if milestone_rows:
        _put(data, 1, mc, mc + nd, "Time to milestone (min)", H, _fill(BLUE))
        _put(data, 2, mc, mc, "Milestone", H, _fill(BLUE))
        for k in range(nd):
            _put(data, 2, mc + 1 + k, mc + 1 + k, names[k], H, _fill(DEVICE_COLORS[k]), wrap=True)
        for i, (lab, vals) in enumerate(milestone_rows):
            data.cell(3 + i, mc, lab).font = VAL
            for k, v in enumerate(vals):
                data.cell(3 + i, mc + 1 + k, None if v is None else round(float(v), 1)).font = VAL
        time_rows = {"first": 3, "last": 2 + len(milestone_rows)}
        data.column_dimensions[get_column_letter(mc)].width = 16
        for k in range(nd):
            data.column_dimensions[get_column_letter(mc + 1 + k)].width = 16

    # ---------------- Dashboard ----------------
    dash.sheet_view.showGridLines = False
    dash.sheet_view.zoomScale = 85
    _put(dash, 1, 1, 14, "CHARGING COMPARISON | TEST DASHBOARD", Font(name="Aptos Display", size=18, bold=True, color=WHITE),
         _fill(NAVY), border=False)
    dash.row_dimensions[1].height = 45
    _put(dash, 2, 1, 14, "   |   ".join([" vs ".join(names)] + ([meta["Testing Date"]] if meta.get("Testing Date") else [])),
         Font(name="Aptos", size=10, italic=True, color=MUTED), border=False)
    dash.row_dimensions[2].height = 25

    def best_of(key, low=True):
        vals = [(m[key], m["name"]) for m in ms if m.get(key) is not None]
        return (min(vals) if low else max(vals)) if vals else None
    b50, b100, bt = best_of("t50"), best_of("t100"), best_of("temp_peak")
    cards = [("FASTEST TO 50%", f"{b50[1]}\n{fmt_min(b50[0])}" if b50 else "n/a"),
             ("FASTEST TO 100%", f"{b100[1]}\n{fmt_min(b100[0])}" if b100 else "n/a"),
             ("LOWEST PEAK TEMPERATURE", f"{bt[1]}\n{bt[0]:.1f} °C" if bt else "n/a"),
             ("DEVICES COMPARED", str(nd))]
    for (label, value), (s_, e_) in zip(cards, [(1, 3), (4, 6), (7, 9), (10, 12)]):
        dash.merge_cells(start_row=5, start_column=s_, end_row=6, end_column=e_)
        _put(dash, 4, s_, e_, label, Font(name="Aptos", size=9, bold=True, color=BLUE), _fill(LIGHT_BLUE))
        _put(dash, 5, s_, e_, value, Font(name="Aptos Display", size=12, bold=True, color=NAVY), _fill(WHITE), wrap=True)
        for rr in (5, 6):
            for cc in range(s_, e_ + 1):
                dash.cell(rr, cc).border = _BOX
    dash.row_dimensions[4].height, dash.row_dimensions[5].height, dash.row_dimensions[6].height = 20, 26, 26
    for c in range(1, 15):
        dash.column_dimensions[get_column_letter(c)].width = 12.0

    def pad_range(values, lo_floor=None):
        v = [x for x in values if x is not None and np.isfinite(x)]
        lo, hi = min(v), max(v)
        span = max(hi - lo, 1e-9)
        step = 10 ** int(np.floor(np.log10(span))) if span > 0 else 1
        step = step * (5 if span / step < 3 else 2 if span / step < 6 else 1) / (5 if span / step < 3 else 1)
        lo, hi = np.floor((lo - 0.1 * span) / step) * step, np.ceil((hi + 0.1 * span) / step) * step
        return (max(lo, lo_floor) if lo_floor is not None else lo), hi, step

    longest = max(float(s["min"][-1]) for s in series_list)
    x_step = 20 if longest <= 240 else 30 if longest <= 480 else 60

    def style_axes(ch, x_title, y_title):
        ch.x_axis.title, ch.y_axis.title = x_title, y_title
        ch.x_axis.delete = ch.y_axis.delete = False
        ch.x_axis.tickLblPos = ch.y_axis.tickLblPos = "low"
        ch.x_axis.txPr, ch.y_axis.txPr = _txt(900), _txt(900)
        ch.y_axis.majorGridlines = ChartLines()
        ch.legend.position = "b"
        ch.legend.overlay = False
        ch.varyColors = False                      # one legend entry per device, not per data point
        for t in (ch.title, ch.x_axis.title, ch.y_axis.title):
            if t is not None:
                t.overlay = False
        # fixed plot area leaves room for the title (top), axis labels (left/bottom) and legend (bottom)
        ch.layout = Layout(ManualLayout(layoutTarget="inner", xMode="edge", yMode="edge",
                                        x=0.11, y=0.14, w=0.85, h=0.56))

    def scatter(title, offset, y_title, fixed=None):
        ch = ScatterChart()
        ch.title, ch.style, ch.height, ch.width = title, 13, 10.5, 16.0
        style_axes(ch, "Elapsed time (min)", y_title)
        ch.x_axis.scaling.min, ch.x_axis.scaling.max = 0, float(np.ceil(longest / x_step) * x_step)
        ch.x_axis.majorUnit = x_step
        ch.x_axis.number_format, ch.y_axis.number_format = "0", "0"
        vals = []
        added = False
        for k, (c0, r1, r2) in enumerate(blocks):
            col = [data.cell(i, c0 + offset).value for i in range(r1, r2 + 1)]
            if not any(v is not None for v in col):
                continue
            vals += [v for v in col if v is not None]
            s = Series(Reference(data, min_col=c0 + offset, min_row=r1, max_row=r2),
                       Reference(data, min_col=c0, min_row=r1, max_row=r2), title=names[k])
            s.marker.symbol, s.smooth = "none", False
            s.graphicalProperties.line.solidFill = DEVICE_COLORS[k]
            s.graphicalProperties.line.width = 28000
            ch.series.append(s)
            added = True
        if not added:
            return None
        if fixed:
            ch.y_axis.scaling.min, ch.y_axis.scaling.max, ch.y_axis.majorUnit = fixed
        else:
            lo, hi, step = pad_range(vals)
            ch.y_axis.scaling.min, ch.y_axis.scaling.max, ch.y_axis.majorUnit = lo, hi, step
        return ch

    charts = [scatter("Battery Level vs Time", 1, "Battery level (%)", fixed=(0, 100, 10)),
              scatter("Temperature vs Time", 2, "Temperature (°C)"),
              scatter("Voltage vs Time", 3, "Voltage (mV)")]
    if time_rows.get("first"):
        bc = BarChart()
        bc.type, bc.style, bc.title, bc.height, bc.width = "col", 13, "Time to Reach Each Milestone", 10.5, 16.0
        style_axes(bc, "Milestone", "Minutes")
        bc.y_axis.number_format = "0"
        bc.gapWidth = 80
        for k in range(nd):
            s = Series(Reference(data, min_col=mc + 1 + k, min_row=time_rows["first"], max_row=time_rows["last"]), title=names[k])
            s.graphicalProperties.solidFill = DEVICE_COLORS[k]
            s.graphicalProperties.line.solidFill = DEVICE_COLORS[k]
            bc.series.append(s)
        bc.set_categories(Reference(data, min_col=mc, min_row=time_rows["first"], max_row=time_rows["last"]))
        bc.dataLabels = DataLabelList()
        bc.dataLabels.showVal = True
        bc.dataLabels.showSerName = bc.dataLabels.showCatName = bc.dataLabels.showLegendKey = False
        bc.dataLabels.numFmt = "0"
        charts.append(bc)
    for ch, anchor in zip([c for c in charts if c is not None], ["A8", "H8", "A30", "H30"]):
        dash.add_chart(ch, anchor)


    _put(dash, 52, 1, 14, "KEY FINDINGS", H, _fill(BLUE))
    dash.row_dimensions[52].height = 24
    dash.merge_cells(start_row=53, start_column=1, end_row=59, end_column=14)
    dash.cell(53, 1, "\n".join("• " + f for f in (cmp_["findings"] + cmp_["warnings"][:3]) or ["-"]))
    dash.cell(53, 1).font = Font(name="Aptos", size=10, color=INK)
    dash.cell(53, 1).fill = _fill(PALE)
    dash.cell(53, 1).alignment = Alignment(wrap_text=True, vertical="top", horizontal="left", indent=1)
    for rr in range(53, 60):
        for cc in range(1, 15):
            dash.cell(rr, cc).border = _BOX
    dash.sheet_properties.pageSetUpPr.fitToPage = True
    dash.page_setup.orientation = "landscape"
    dash.page_setup.paperSize = dash.PAPERSIZE_A4
    dash.page_setup.fitToWidth, dash.page_setup.fitToHeight = 1, 1
    dash.page_margins.left = dash.page_margins.right = 0.3
    dash.print_area = "A1:N60"

    wb.properties.title = f"{' vs '.join(names)} Charging Comparison"
    wb.properties.creator = meta.get("Tester") or ""
    fp = eng.hashlib.sha256(repr([(x["name"], x["min"].tolist(), x["level"].tolist()) for x in series_list]).encode()).hexdigest()
    stamp = stamp or eng.make_stamp(fp)
    cmp_["stamp"] = stamp
    eng.apply_stamp(wb, stamp, logo_sheets=("Dashboard", "Comparison Summary", "Results"))
    wb.active = 0
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), cmp_


def comparison_filename(names):
    safe = lambda n: "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in n).strip("_")
    return "Charging_Comparison_" + "_vs_".join(safe(n) for n in names) + ".xlsx"
