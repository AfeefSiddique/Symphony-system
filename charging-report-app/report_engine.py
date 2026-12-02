"""Report engine for the Charging & Discharging report generator.

Turns a raw test log (CSV / Excel) into the same Excel report the notebook produced:
Dashboard (KPI cards, charts, milestones), Charging Summary and Test Data sheets.

Public functions
    list_sheets(file)                      -> worksheet names of an Excel upload
    load_log(file, filename, ...)          -> pandas DataFrame (values copied as text, nothing altered)
    detect_columns(df)                     -> automatic column mapping
    analyse_charging(df, column_map)       -> milestones, interval table, statistics, data checks
    build_report(df, metadata, ...)        -> (xlsx bytes, analysis)
"""
from __future__ import annotations

import datetime as dt
import hashlib
import io
import re
from pathlib import Path
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties, RichTextProperties
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

# ----------------------------------------------------------------------------
# Settings
# ----------------------------------------------------------------------------
MILESTONE_LEVEL = 50                  # first milestone (%)
FULL_LEVEL = 100                      # "Full Charge Time" = first record at this level (%)
SUMMARY_INTERVAL_MIN = 20             # one row every N minutes in the summary table
STOP_STATUS_KEYWORDS = ["stop", "full", "complete", "finish", "done", "not charging", "discharg", "idle"]
SUPPORTED_EXTENSIONS = (".csv", ".xlsx", ".xlsm")

# Theme Colors (Classic Navy & Cool Blue Accent Palette)
NAVY = "004743"          # Helio brand green (names kept from the original blue theme)
BLUE = "0B6B5F"
TEAL = "2FA394"
LIGHT_BLUE = "E6F1EF"
PALE = "F6FAF9"
WHITE = "FFFFFF"
INK = "202020"
MUTED = "595959"
LINE = "D9D9D9"


# ----------------------------------------------------------------------------
# Loading and column detection
# ----------------------------------------------------------------------------
def find_column(columns, candidates):
    lookup = {str(c).strip().lower(): c for c in columns}
    for candidate in candidates:
        if candidate.lower() in lookup:
            return lookup[candidate.lower()]
    for c in columns:                                    # partial-match fallback
        name = str(c).strip().lower()
        if any(candidate.lower() in name for candidate in candidates):
            return c
    return None


def detect_columns(df):
    """Automatic column matching. The result can be edited before building the report."""
    return {
        "datetime": find_column(df.columns, ["datetime", "date time", "timestamp", "date/time"]),
        "date": find_column(df.columns, ["date", "testing date"]),
        "time": find_column(df.columns, ["time", "clock time"]),
        "level": find_column(df.columns, ["level", "battery level", "battery percentage", "battery %", "soc"]),
        "temperature": find_column(df.columns, ["temperature", "temp"]),
        "voltage": find_column(df.columns, ["voltage", "battery voltage"]),
        "status": find_column(df.columns, ["status", "test status", "mode"]),
        "current": find_column(df.columns, ["charging current", "current (a)", "current"]),
    }


# Columns the report already shows in its own, standard form. A file column with one of these names is not repeated.
_REDUNDANT = {"sn", "no", "takentimeminutes", "takentime", "taken", "elapsed", "elapsedmin", "elapsedminutes",
              "charged", "chargedpercent", "chargingstop", "fullchargetime", "fullcharge", "iterationtime",
              "batterypercentage"}


COMPUTED_COLUMNS = {"chargingstop", "fullchargetime", "fullcharge"}      # calculated by the report itself


def _norm(name):
    return re.sub(r"[^a-z0-9]", "", str(name).lower())


def is_redundant(name):
    return _norm(name) in _REDUNDANT


def volt_unit(series):
    """'V' when the readings look like volts (below 100), otherwise 'mV'."""
    v = pd.to_numeric(series, errors="coerce").dropna()
    return "V" if len(v) and v.max() < 100 else "mV"


MAX_DASH_CHARTS = 6                    # dashboard charts (level + up to 5 more columns)
MAX_SUMMARY_EXTRA = 6                  # extra columns shown in the Charging Summary table
_INDEX_LIKE = re.compile(r"^(sn|s\.?n\.?|no\.?|#|index|id|serial.*|sl\.?)$", re.I)


def extra_columns(df, column_map):
    """Columns that are not time/level/temperature/voltage/current/status: [(name, is_numeric)]."""
    used = {v for v in column_map.values() if isinstance(v, str) and v in df.columns}
    cur = column_map.get("current") if column_map.get("current") in df.columns else \
        find_column(df.columns, ["charging current", "current (a)", "current"])
    if cur is not None:
        used.add(cur)
    out = []
    for name in df.columns:
        if name in used:
            continue
        s_ = df[name]
        filled = s_.notna() & s_.astype(str).str.strip().ne("")
        if not filled.any():
            continue
        numeric = bool(pd.to_numeric(s_, errors="coerce").notna().sum() == filled.sum())
        out.append((name, numeric))
    return out


def list_sheets(file):
    """Worksheet names of an uploaded Excel file."""
    file.seek(0)
    return pd.ExcelFile(file).sheet_names


def load_log(file, filename, sheet_name=None, header_row=1):
    """Read an uploaded .csv/.xlsx/.xlsm test log. Readings are kept exactly as recorded (as text)."""
    ext = Path(filename).suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        raise ValueError("Supported input formats are .xlsx, .xlsm and .csv")
    file.seek(0)
    if ext == ".csv":
        df = pd.read_csv(file, header=header_row - 1, dtype=object, keep_default_na=False)
    else:
        df = pd.read_excel(file, sheet_name=sheet_name or 0, header=header_row - 1,
                           dtype=object, keep_default_na=False)
    df = df.dropna(how="all").dropna(axis=1, how="all")     # drop completely empty rows/columns only
    if df.empty:
        raise ValueError("No test data was found below the selected header row.")
    df.columns = [str(c).strip() for c in df.columns]
    return df


# ----------------------------------------------------------------------------
# Analysis
# ----------------------------------------------------------------------------
def _fmt_short(m):
    m = int(round(m)); h, mm = divmod(m, 60)
    return f"{h} h {mm:02d} min" if h else f"{mm} min"

def _fmt_long(m):                     # "2 hours 35 mins" (wording used in the manual report)
    m = int(round(m)); h, mm = divmod(m, 60)
    if h == 0: return f"{mm} mins"
    return f"{h} hour{'s' if h != 1 else ''}" + (f" {mm} mins" if mm else "")

def _clock(ts):
    return ts.strftime("%d/%m/%Y %H:%M")

def analyse_charging(df, column_map):
    res = {"ok": False, "rows": [], "note": "", "table": None, "stats": [], "checks": [],
           "full_text": "—", "stop_text": "—", "idx": {}}

    # Guard: wrong file or wrong header row
    marker = "TEST DASHBOARD|CHARGING & DISCHARGING TEST REPORT"
    names = [str(c) for c in df.columns]
    if (any(re.search(marker, n) for n in names) or
            df.astype(str).apply(lambda s: s.str.contains(marker, regex=True)).any().any()):
        raise ValueError("The loaded file looks like a previously generated report, not the original test log. "
                         "Upload the original CSV/Excel log instead.")
    if sum(n.startswith("Unnamed") for n in names) * 2 > len(names):
        raise ValueError("Most columns have no name, so the column headers were probably not found on the selected "
                         "row. Change 'Row containing the column headers' to the row that holds names such as "
                         "datetime, level, temperature, voltage and status (and check the worksheet).")

    level_col, status_col = column_map.get("level"), column_map.get("status")
    dt_col = column_map.get("datetime")
    temp_col, volt_col = column_map.get("temperature"), column_map.get("voltage")
    cur_col = column_map.get("current") if column_map.get("current") in df.columns else \
        find_column(df.columns, ["charging current", "current (a)", "current"])
    extras = extra_columns(df, column_map)

    if dt_col in df.columns:
        raw_ts = df[dt_col].astype(str).str.strip()
    elif column_map.get("date") in df.columns and column_map.get("time") in df.columns:
        raw_ts = df[column_map["date"]].astype(str).str.strip() + " " + df[column_map["time"]].astype(str).str.strip()
    else:
        res["note"] = "No date/time column found, so milestone times could not be calculated."; return res
    if level_col not in df.columns:
        res["note"] = "No battery level column found, so milestone times could not be calculated."; return res
    try:
        ts = pd.to_datetime(raw_ts, errors="coerce", format="mixed")
    except (TypeError, ValueError):
        ts = pd.to_datetime(raw_ts, errors="coerce")

    def num(col):
        return pd.to_numeric(df[col], errors="coerce") if col in df.columns else pd.Series(np.nan, index=df.index)
    work = pd.DataFrame({"ts": ts, "level": num(level_col), "temp": num(temp_col), "volt": num(volt_col),
                         "cur": num(cur_col),
                         "status": df[status_col].astype(str).str.strip() if status_col in df.columns else ""})
    res["extras"] = []
    for k, (name, numeric) in enumerate(extras):
        work[f"x{k}"] = pd.to_numeric(df[name], errors="coerce") if numeric else df[name].astype(str).str.strip()
        res["extras"].append((f"x{k}", name, numeric))
    has_status = status_col in df.columns and bool(work["status"].astype(str).str.strip().ne("").any())
    res["has_status"] = has_status
    skipped = int(work[["ts", "level"]].isna().any(axis=1).sum())
    work = work.dropna(subset=["ts", "level"]).sort_values("ts", kind="stable").reset_index(drop=True)
    if len(work) < 2:
        res["note"] = "Not enough valid time/level records to calculate milestones."; return res
    work["min"] = (work.ts - work.ts.iloc[0]).dt.total_seconds() / 60

    # ---------------- data-quality checks ----------------
    steps = work["min"].diff().dropna()
    med = float(steps[steps > 0].median()) if (steps > 0).any() else 0
    big_gaps = steps[steps > max(3 * med, med + 2)] if med else steps.iloc[0:0]
    res["checks"] = [
        f"Records analysed: {len(work)} (skipped {skipped} without valid time/level)",
        f"Time span: {_clock(work.ts.iloc[0])} to {_clock(work.ts.iloc[-1])} ({_fmt_short(work['min'].iloc[-1])})",
        f"Typical logging interval: {med:.1f} min; gaps larger than 3x that: {len(big_gaps)}" +
        (f" (largest {big_gaps.max():.0f} min)" if len(big_gaps) else ""),
        f"Duplicate timestamps: {int(work.ts.duplicated().sum())}",
        f"Level decreases during the log: {int((work.level.diff() < 0).sum())}",
        f"Levels outside 0-100: {int(((work.level < 0) | (work.level > 100)).sum())}",
    ]
    if has_status:
        res["checks"].append("Status values: " + ", ".join(f"{k} x{v}" for k, v in work.status.value_counts().items()))

    # ---------------- milestones ----------------
    i0 = 0
    def first_at(target):
        hit = work.index[work.level >= target]
        return int(hit[0]) if len(hit) else None
    i50, i100 = first_at(MILESTONE_LEVEL), first_at(FULL_LEVEL)

    # Charging stop = first record at/after 100% whose status says charging ended (or differs from the
    # starting status); falls back to the last record of the log.
    istop, stop_basis = None, ""
    cand = work.loc[i100:] if i100 is not None else work.iloc[0:0]
    if len(cand):
        start_status = work.status.iloc[0].lower()
        is_stop = cand.status.str.lower().apply(lambda v: any(k in v for k in STOP_STATUS_KEYWORDS)) | \
                  (cand.status.str.lower() != start_status)
        if is_stop.any():
            istop, stop_basis = int(is_stop.idxmax()), "first status change/stop status at or after 100%"
        else:
            istop, stop_basis = len(work) - 1, "last record of the log (no stop status found)"
    res["idx"] = {"start": i0, "i50": i50, "i100": i100, "stop": istop}
    t = lambda i: None if i is None else float(work.loc[i, "min"])

    res["rows"].append(("Start of charging", _clock(work.ts[i0]), f"0 min (level {work.level[i0]:g}%)"))
    res["rows"].append((f"{MILESTONE_LEVEL}% charged",
                        _clock(work.ts[i50]) if i50 is not None else "Not reached",
                        _fmt_short(t(i50)) if i50 is not None else "—"))
    res["rows"].append((f"{FULL_LEVEL}% (Full Charge)",
                        _clock(work.ts[i100]) if i100 is not None else "Not reached",
                        _fmt_short(t(i100)) if i100 is not None else "—"))
    res["rows"].append(("Charging Stop",
                        _clock(work.ts[istop]) if istop is not None else "Not reached",
                        _fmt_short(t(istop)) if istop is not None else "—"))
    res["full_text"] = _fmt_long(t(i100)) if i100 is not None else "Not reached"
    res["stop_text"] = _fmt_long(t(istop)) if istop is not None else "Not reached"

    # ---------------- interval table (manual-report style) ----------------
    t_end = max([x for x in (t(i100), t(istop)) if x is not None] or [work["min"].iloc[-1]])
    chosen = []
    for tg in np.arange(0, t_end + 1e-9, SUMMARY_INTERVAL_MIN):
        i = int((work["min"] - tg).abs().idxmin())
        if i not in chosen: chosen.append(i)
    milestone_idx = [i for i in (i100, istop) if i is not None]
    chosen = [i for i in chosen if i in milestone_idx or i == 0 or
              all(abs(work.loc[i, "min"] - work.loc[m, "min"]) >= SUMMARY_INTERVAL_MIN / 4 for m in milestone_idx)]
    chosen = sorted(set(chosen) | set(milestone_idx))
    tbl = work.loc[chosen].copy()
    tbl["key"] = tbl.index.isin(milestone_idx)    # 100% and stop rows (shown in bold)
    tbl = tbl.reset_index(drop=True)
    tbl["charged"] = tbl.level.diff()           # gain since the previous row
    tbl["power"] = np.nan
    res["table"] = tbl
    res["has_current"] = bool(tbl.cur.notna().any())

    # ---------------- statistics ----------------
    S = res["stats"]
    if i50 is not None and t(i50) > 0:
        S.append((f"Avg charge rate 0-{MILESTONE_LEVEL}%", f"{(work.level[i50]-work.level[0])/t(i50):.2f} %/min"))
    if i50 is not None and i100 is not None and t(i100) > t(i50):
        S.append((f"Time {MILESTONE_LEVEL}% to {FULL_LEVEL}%", _fmt_short(t(i100) - t(i50))))
        S.append((f"Avg charge rate {MILESTONE_LEVEL}-{FULL_LEVEL}%", f"{(work.level[i100]-work.level[i50])/(t(i100)-t(i50)):.2f} %/min"))
    if i100 is not None and t(i100) > 0:
        r = (work.level[i100] - work.level[0]) / t(i100)
        S.append(("Overall avg charge rate", f"{r:.2f} %/min ({r*60:.0f} %/h)"))
    if istop is not None and i100 is not None:
        S.append(("Time from 100% to stop", _fmt_short(t(istop) - t(i100))))
    if work.temp.notna().any():
        ip = int(work.temp.idxmax())
        S.append(("Peak temperature", f"{work.temp[ip]:g} °C at {work.ts[ip]:%H:%M} ({work.level[ip]:g}%)"))
        S.append(("Average temperature", f"{work.temp.mean():.1f} °C"))
        S.append(("Temperature rise", f"{work.temp[ip]-work.temp.dropna().iloc[0]:g} °C (start {work.temp.dropna().iloc[0]:g} °C)"))
    if work.volt.notna().any():
        S.append(("Voltage start to end", f"{work.volt.dropna().iloc[0]:g} to {work.volt.dropna().iloc[-1]:g}"))
        S.append(("Peak voltage", f"{work.volt.max():g}"))
    if res["has_current"]:
        S.append(("Peak current", f"{work.cur.max():g}"))
    for key, name, numeric in res["extras"][:8]:
        if numeric and work[key].notna().any() and not _INDEX_LIKE.match(str(name).strip()) and not is_redundant(name):
            S.append((name, f"{work[key].min():g} to {work[key].max():g} (avg {work[key].mean():.2f})"))

    res["note"] = ("Elapsed time is measured from the first record. 100% = first record at 100%. "
                   f"Charging stop = {stop_basis or 'not determined'}.")
    res["work"] = work                       # cleaned time series (used by the comparison report)
    res["stop_basis"] = stop_basis
    res["ok"] = True
    return res


# ----------------------------------------------------------------------------
# Excel report
# ----------------------------------------------------------------------------
def _build_workbook(df, metadata, extra_info, column_map, charging_analysis):
    charging_milestones = charging_analysis            # used by the Dashboard card below
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    data_ws = wb.create_sheet("Test Data")

    # Determine the source data dimensions
    data_last_row = len(df) + 7
    data_last_col = len(df.columns)
    data_last_letter = get_column_letter(data_last_col)

    # =========================================================================
    # --- 1. POPULATE TEST DATA SHEET ---
    # =========================================================================
    data_ws.sheet_view.showGridLines = False
    data_ws.sheet_view.zoomScale = 90

    # Centralized Main Header
    data_ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=data_last_col)
    h_cell = data_ws.cell(1, 1, "CHARGING & DISCHARGING TEST REPORT")
    h_cell.font = Font(name="Aptos Display", size=16, bold=True, color=WHITE)
    h_cell.fill = PatternFill("solid", fgColor=NAVY)
    h_cell.alignment = Alignment(horizontal="center", vertical="center")
    data_ws.row_dimensions[1].height = 45

    # Metadata Block (Clean, Centered, Centrally Aligned Grid)
    meta_pairs = [
        ("Model Name", metadata["Model Name"], "Sample Type", metadata["Sample Type"]),
        ("Testing Date", metadata["Testing Date"], "Tester", metadata["Tester"])
    ]

    # Only append report type and additional info if additional info exists
    if metadata["Additional Information"]:
        meta_pairs.append(("Report Type", metadata["Report Type"], "Additional Info", metadata["Additional Information"]))
    else:
        # If no additional info, still write Report Type but pair it with empty space or skip additional info cell
        meta_pairs.append(("Report Type", metadata["Report Type"], "", ""))

    # Lay out metadata in rows 3 to 5
    current_row = 3
    for label1, value1, label2, value2 in meta_pairs:
        # Skip drawing the second pair if it's completely empty
        cols_to_write = [(1, label1, True), (2, value1, False)]
        if label2:
            cols_to_write.extend([(4, label2, True), (5, value2, False)])

        for c, value, is_label in cols_to_write:
            if c > data_last_col:
                continue
            cell = data_ws.cell(current_row, c, value)
            cell.font = Font(name="Aptos", size=10, bold=is_label, color=BLUE if is_label else INK)
            cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE if is_label else WHITE)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(
                left=Side(style="thin", color=LINE),
                right=Side(style="thin", color=LINE),
                top=Side(style="thin", color=LINE),
                bottom=Side(style="thin", color=LINE)
            )
        data_ws.row_dimensions[current_row].height = 24
        current_row += 1

    # Write the source table headers (Centered and Clean)
    data_header_row = current_row + 1
    for c, name in enumerate(df.columns, start=1):
        cell = data_ws.cell(data_header_row, c, name)
        cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(
            left=Side(style="thin", color=LINE),
            right=Side(style="thin", color=LINE),
            top=Side(style="thin", color=LINE),
            bottom=Side(style="medium", color=NAVY)
        )
    data_ws.row_dimensions[data_header_row].height = 28

    # Detect columns that are fully numeric so they are written as real numbers (not text).
    # Values are only converted in type; the readings themselves are not changed.
    numeric_cols = set()
    for name in df.columns:
        raw = df[name]
        non_empty = raw.astype(str).str.strip().ne("")
        conv = pd.to_numeric(raw, errors="coerce")
        if non_empty.sum() > 0 and conv.notna().sum() == non_empty.sum():
            numeric_cols.add(name)

    def to_cell(value, col_name):
        if value is None or (isinstance(value, str) and value.strip() == ""):
            return None
        if col_name in numeric_cols:
            n = pd.to_numeric(value, errors="coerce")
            if not pd.isna(n):
                return int(n) if float(n).is_integer() else float(n)
        return value

    # Write data rows with alternate zebra striping
    for r, row in enumerate(df.itertuples(index=False, name=None), start=data_header_row + 1):
        for c, value in enumerate(row, start=1):
            if hasattr(value, "to_pydatetime"):
                value = value.to_pydatetime()
            value = to_cell(value, df.columns[c - 1])
            cell = data_ws.cell(r, c, value)
            cell.font = Font(name="Aptos", size=10, color=INK)
            cell.fill = PatternFill("solid", fgColor=WHITE if (r - data_header_row) % 2 else PALE)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(
                left=Side(style="thin", color=LINE),
                right=Side(style="thin", color=LINE),
                top=Side(style="hair", color=LINE),
                bottom=Side(style="hair", color=LINE)
            )
        data_ws.row_dimensions[r].height = 22

    data_last_row = data_header_row + len(df)
    for c, col_name in enumerate(df.columns, start=1):
        max_len = max([len(str(col_name))] + [len(str(v)) for v in df.iloc[:, c-1].head(300) if not pd.isna(v)])
        data_ws.column_dimensions[get_column_letter(c)].width = min(max(max_len + 6, 16), 30)

    # Setup landscape layout for print
    data_ws.sheet_properties.pageSetUpPr.fitToPage = True
    data_ws.page_setup.orientation = "landscape"
    data_ws.page_setup.paperSize = data_ws.PAPERSIZE_A4
    data_ws.page_setup.fitToWidth = 1
    data_ws.page_setup.fitToHeight = 0
    data_ws.page_margins.left = 0.35
    data_ws.page_margins.right = 0.35
    data_ws.page_margins.top = 0.5
    data_ws.page_margins.bottom = 0.5
    data_ws.print_area = f"A1:{data_last_letter}{data_last_row}"
    data_ws.print_title_rows = f"1:{data_header_row}"

    # Subtle status highlighting on the data sheet
    status_col = column_map.get("status")
    if status_col in df.columns:
        status_idx = list(df.columns).index(status_col) + 1
        status_letter = get_column_letter(status_idx)
        data_ws.conditional_formatting.add(
            f"{status_letter}{data_header_row+1}:{status_letter}{data_last_row}",
            CellIsRule(operator="equal", formula=['"Charge"'],
                       fill=PatternFill("solid", fgColor="E6F1EF"),
                       font=Font(color="004743", bold=True))
        )
        data_ws.conditional_formatting.add(
            f"{status_letter}{data_header_row+1}:{status_letter}{data_last_row}",
            CellIsRule(operator="equal", formula=['"Discharge"'],
                       fill=PatternFill("solid", fgColor="FDF2E9"),
                       font=Font(color="7E5109", bold=True))
        )

    # =========================================================================
    # --- 2. POPULATE DASHBOARD SHEET ---
    # =========================================================================
    dash.sheet_view.showGridLines = False
    dash.sheet_view.zoomScale = 85

    # Main Title Block (Centered)
    dash.merge_cells("A1:N1")
    dash["A1"] = "CHARGING & DISCHARGING | TEST DASHBOARD"
    dash["A1"].font = Font(name="Aptos Display", size=18, bold=True, color=WHITE)
    dash["A1"].fill = PatternFill("solid", fgColor=NAVY)
    dash["A1"].alignment = Alignment(horizontal="center", vertical="center")
    dash.row_dimensions[1].height = 45

    # Subtitle (Centered)
    subtitle = f"{metadata['Model Name']}   |   {metadata['Sample Type']}   |   Testing Date: {metadata['Testing Date']}"
    dash.merge_cells("A2:N2")
    dash["A2"] = subtitle
    dash["A2"].font = Font(name="Aptos", size=10, color=MUTED, italic=True)
    dash["A2"].alignment = Alignment(horizontal="center", vertical="center")
    dash.row_dimensions[2].height = 25

    # KPI Summary Cards (Centrally Aligned)
    total_records = len(df)
    status_values = df[status_col].astype(str).str.strip().str.lower() if status_col in df.columns else pd.Series([], dtype=str)
    charge_count = int(status_values.str.startswith("charg").sum())
    discharge_count = int(status_values.str.startswith("discharg").sum())

    if charging_analysis.get("has_status"):
        kpis = [("TOTAL RECORDS", total_records), ("CHARGE RECORDS", charge_count),
                ("DISCHARGE RECORDS", discharge_count), ("COLUMNS", len(df.columns))]
    else:                                       # no status column in the file: show what can be measured instead
        w = charging_analysis["work"]
        kpis = [("TOTAL RECORDS", total_records), ("TEST DURATION", _fmt_short(w["min"].iloc[-1])),
                ("LEVEL RANGE", f"{w.level.iloc[0]:g}% → {w.level.max():g}%"), ("COLUMNS", len(df.columns))]
    card_ranges = [(1,3), (4,6), (7,9), (10,12)]
    for (label, value), (start, end) in zip(kpis, card_ranges):
        dash.merge_cells(start_row=4, start_column=start, end_row=4, end_column=end)
        dash.merge_cells(start_row=5, start_column=start, end_row=6, end_column=end)
        lab = dash.cell(4, start, label)
        val = dash.cell(5, start, value)

        lab.font = Font(name="Aptos", size=9, bold=True, color=BLUE)
        lab.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        lab.alignment = Alignment(horizontal="center", vertical="center")

        val.font = Font(name="Aptos Display", size=20 if len(str(value)) <= 8 else 14, bold=True, color=NAVY)
        val.fill = PatternFill("solid", fgColor=WHITE)
        val.alignment = Alignment(horizontal="center", vertical="center")

        # Beautifully bounded borders for KPI blocks
        for rr in range(4, 7):
            for cc in range(start, end + 1):
                dash.cell(rr, cc).border = Border(
                    left=Side(style="thin", color=LINE),
                    right=Side(style="thin", color=LINE),
                    top=Side(style="thin", color=LINE),
                    bottom=Side(style="thin", color=LINE)
                )
    dash.row_dimensions[4].height = 20
    dash.row_dimensions[5].height = 22
    dash.row_dimensions[6].height = 16

    # Category axis = the datetime column already on the Test Data sheet
    cat_col = column_map.get("datetime")
    if cat_col not in df.columns:
        cat_col = column_map.get("date") if column_map.get("date") in df.columns else None

    first_data_row = data_header_row + 1

    # Line chart helper: plots straight from the Test Data table (no helper columns)
    def add_line_chart(title, col_name, anchor, axis_title, line_color):
        if col_name not in df.columns or col_name not in numeric_cols:
            return False
        col_idx = list(df.columns).index(col_name) + 1

        chart = LineChart()
        chart.title = title
        chart.style = 13
        chart.y_axis.title = axis_title
        chart.x_axis.title = "Test Timeline"
        chart.height = 9.2
        chart.width = 16.0
        chart.legend = None
        chart.display_blanks = "gap"
        chart.y_axis.majorGridlines = ChartLines()
        chart.x_axis.delete = False   # make sure axes show in newer Excel versions
        chart.y_axis.delete = False

        data_ref = Reference(data_ws, min_col=col_idx, min_row=first_data_row, max_row=data_last_row)
        chart.add_data(data_ref, titles_from_data=False)
        if cat_col:
            cat_idx = list(df.columns).index(cat_col) + 1
            chart.set_categories(Reference(data_ws, min_col=cat_idx, min_row=first_data_row, max_row=data_last_row))

        s = chart.series[0]
        s.graphicalProperties.line.solidFill = line_color
        s.graphicalProperties.line.width = 25000
        s.marker.symbol = "none"
        s.smooth = False
        # Keep axis text readable: thin out and rotate x labels, keep titles out of the plot area
        label_step = max(1, len(df) // 10)
        chart.x_axis.tickLblSkip = label_step
        chart.x_axis.tickMarkSkip = label_step
        chart.x_axis.txPr = RichText(
            bodyPr=RichTextProperties(rot=-2700000, vert="horz"),
            p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=800)), endParaRPr=CharacterProperties())]
        )
        chart.y_axis.txPr = RichText(
            bodyPr=RichTextProperties(),
            p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=900)), endParaRPr=CharacterProperties())]
        )
        chart.title.overlay = False
        chart.x_axis.title.overlay = False
        chart.y_axis.title.overlay = False
        chart.x_axis.number_format = "@"

        dash.add_chart(chart, anchor)
        return True

    # Charts follow the columns that exist in the file: level, then temperature / voltage / current when present,
    # then every other numeric column that changes during the test (up to MAX_DASH_CHARTS in total).
    cur_name = column_map.get("current") if column_map.get("current") in df.columns else \
        find_column(df.columns, ["charging current", "current (a)", "current"])
    chart_specs = [("Battery Level Progression", column_map.get("level"), "Level (%)", TEAL)]
    for title_, name_, axis_, color_ in (("Temperature Trend", column_map.get("temperature"), "Temperature (°C)", "D28B45"),
                                         ("Voltage Trend", column_map.get("voltage"), f"Voltage ({volt_unit(df[column_map['voltage']]) if column_map.get('voltage') in df.columns else 'mV'})", "4F81BD"),
                                         ("Current Trend", cur_name, "Current (A)", "8064A2")):
        if name_ in df.columns and name_ in numeric_cols and pd.to_numeric(df[name_], errors="coerce").notna().any():
            chart_specs.append((title_, name_, axis_, color_))
    palette = ["9BBB59", "C0504D", "4BACC6", "F79646", "7F7F7F", "5B7083"]
    for name_, numeric_ in extra_columns(df, column_map):
        vals = pd.to_numeric(df[name_], errors="coerce")
        if (numeric_ and name_ in numeric_cols and vals.nunique() > 1 and not _INDEX_LIKE.match(str(name_).strip())
                and not is_redundant(name_)):
            chart_specs.append((f"{name_} Trend", name_, str(name_), palette[len(chart_specs) % len(palette)]))
    chart_specs = chart_specs[:MAX_DASH_CHARTS]

    charts_added = []
    for slot, (title_, name_, axis_, color_) in enumerate(chart_specs):
        anchor = f"{'A' if slot % 2 == 0 else 'H'}{8 + 18 * (slot // 2)}"
        if add_line_chart(title_, name_, anchor, axis_, color_):
            charts_added.append(title_)
    ms_slot = len(chart_specs)                      # the milestones card takes the next free slot
    ms_c0 = 1 if ms_slot % 2 == 0 else 8
    ms_r0 = 8 + 18 * (ms_slot // 2)

    # Charging Milestones Card (under Temperature chart, aligned with Voltage chart)
    def box(r, c1, c2):
        for cc in range(c1, c2 + 1):
            dash.cell(r, cc).border = Border(left=Side(style="thin", color=LINE), right=Side(style="thin", color=LINE),
                                             top=Side(style="thin", color=LINE), bottom=Side(style="thin", color=LINE))

    dash.merge_cells(start_row=ms_r0, start_column=ms_c0, end_row=ms_r0, end_column=ms_c0 + 6)
    head_cell = dash.cell(ms_r0, ms_c0, "CHARGING MILESTONES")
    head_cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
    head_cell.fill = PatternFill("solid", fgColor=BLUE)
    head_cell.alignment = Alignment(horizontal="center", vertical="center")
    dash.row_dimensions[ms_r0].height = 24

    ms_cols = [(ms_c0, ms_c0 + 1), (ms_c0 + 2, ms_c0 + 4), (ms_c0 + 5, ms_c0 + 6)]
    for (c1, c2), text in zip(ms_cols, ["Milestone", "Time Reached", "Elapsed Time"]):
        dash.merge_cells(start_row=ms_r0 + 1, start_column=c1, end_row=ms_r0 + 1, end_column=c2)
        cell = dash.cell(ms_r0 + 1, c1, text)
        cell.font = Font(name="Aptos", size=9, bold=True, color=BLUE)
        cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        for cc in range(c1, c2 + 1):
            box(ms_r0 + 1, cc, cc)
    dash.row_dimensions[ms_r0 + 1].height = 20

    ms_rows = charging_milestones["rows"] if charging_milestones["ok"] else [("Milestones", charging_milestones["note"], "—")]
    row_no = ms_r0 + 2
    for i, (label, when, elapsed) in enumerate(ms_rows):
        fill = PatternFill("solid", fgColor=WHITE if i % 2 == 0 else PALE)
        for (c1, c2), text, bold, color in zip(ms_cols, (label, when, elapsed), (True, False, True), (INK, INK, NAVY)):
            dash.merge_cells(start_row=row_no, start_column=c1, end_row=row_no, end_column=c2)
            cell = dash.cell(row_no, c1, text)
            cell.font = Font(name="Aptos", size=10, bold=bold, color=color)
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for cc in range(c1, c2 + 1):
                dash.cell(row_no, cc).fill = fill
                box(row_no, cc, cc)
        dash.row_dimensions[row_no].height = 21
        row_no += 1

    # Basis note for the milestone values
    dash.merge_cells(start_row=row_no, start_column=ms_c0, end_row=row_no, end_column=ms_c0 + 6)
    dash.cell(row_no, ms_c0, charging_milestones["note"] if charging_milestones["ok"] else "")
    dash.cell(row_no, ms_c0).font = Font(name="Aptos", size=10, color="333333")
    dash.cell(row_no, ms_c0).alignment = Alignment(wrap_text=True, vertical="center", horizontal="left", indent=1)
    dash.row_dimensions[row_no].height = 56
    notes_top = row_no + 2

    # Professional Report Notes Card
    dash.merge_cells(start_row=notes_top, start_column=ms_c0, end_row=notes_top, end_column=ms_c0 + 6)
    dash.cell(notes_top, ms_c0, "REPORT NOTES")
    dash.cell(notes_top, ms_c0).font = Font(name="Aptos", size=10, bold=True, color=WHITE)
    dash.cell(notes_top, ms_c0).fill = PatternFill("solid", fgColor=BLUE)
    dash.cell(notes_top, ms_c0).alignment = Alignment(horizontal="center", vertical="center")
    dash.row_dimensions[notes_top].height = 22

    dash.merge_cells(start_row=notes_top + 1, start_column=ms_c0, end_row=notes_top + 3, end_column=ms_c0 + 6)
    dash.cell(notes_top + 1, ms_c0, "• Charts are plotted directly from the Test Data sheet.\n"
                                "• Milestone times are the first logged record at or above each target.\n"
                                "• Source readings are copied as recorded; numeric fields are stored as numbers.\n"
                                "• Report formatted for A4 landscape printing.")
    dash.cell(notes_top + 1, ms_c0).font = Font(name="Aptos", size=9.5, color=INK)
    dash.cell(notes_top + 1, ms_c0).fill = PatternFill("solid", fgColor=PALE)
    dash.cell(notes_top + 1, ms_c0).alignment = Alignment(wrap_text=True, vertical="center", horizontal="left", indent=1)
    for r_note in range(notes_top + 1, notes_top + 4):
        dash.row_dimensions[r_note].height = 22
        for c_note in range(ms_c0, ms_c0 + 7):
            box(r_note, c_note, c_note)

    # Uniform column sizing on the dashboard
    for c in range(1, 15):
        dash.column_dimensions[get_column_letter(c)].width = 12.0

    dash.sheet_properties.pageSetUpPr.fitToPage = True
    dash.page_setup.orientation = "landscape"
    dash.page_setup.paperSize = dash.PAPERSIZE_A4
    dash.page_setup.fitToWidth = 1
    dash.page_setup.fitToHeight = 1
    dash.page_margins.left = 0.3
    dash.page_margins.right = 0.3
    dash.page_margins.top = 0.4
    dash.page_margins.bottom = 0.4
    last_dash_row = max(45, notes_top + 4)
    dash.print_area = f"A1:N{last_dash_row}"
    if last_dash_row > 50:
        dash.page_setup.fitToHeight = 0                # taller dashboards print over more than one page

    # Save Workbook properties
    wb.properties.title = f"{metadata['Model Name']} Charging & Discharging Test Report"
    wb.properties.subject = metadata["Report Type"]
    wb.properties.creator = metadata["Tester"]
    wb.active = 0

    _add_summary_sheet(wb, metadata, extra_info, charging_analysis)
    return wb


def summary_layout(metadata, extra_info, charging_analysis):
    """What the Charging Summary shows: column specs, info pairs (shared by the Excel sheet and the PDF)."""
    tbl = charging_analysis["table"]
    has_cur = charging_analysis["has_current"]
    # Columns follow the data: temperature / voltage / status / current only when the file has them,
    # followed by the file's other columns (first MAX_SUMMARY_EXTRA of them).
    nz = lambda v: None if pd.isna(v) else v
    specs = [("SN", "sn", None, 8, lambda n, r: n + 1),
             ("Iteration Time", "time", "h:mm AM/PM", 16, lambda n, r: r.ts.to_pydatetime()),
             ("Taken Time / Minutes", "taken", None, 20, lambda n, r: f"{int(round(r['min']))} Min."),
             ("Battery Percentage", "level", '0"%"', 18, lambda n, r: r.level),
             ("Charged (%)", "charged", '0"%"', 14, lambda n, r: nz(r.charged))]
    if tbl.temp.notna().any():
        specs.append(("Temperature (°C)", "temp", "0", 16, lambda n, r: nz(r.temp)))
    if tbl.volt.notna().any():
        specs.append((f"Voltage ({volt_unit(tbl.volt)})", "volt", "0.0" if volt_unit(tbl.volt) == "V" else "0", 14, lambda n, r: nz(r.volt)))
    if charging_analysis.get("has_status"):
        specs.append(("Status", "status", None, 14, lambda n, r: r.status))
    has_power = has_cur and tbl.volt.notna().any()
    if has_cur:
        specs.append(("Current (A)", "cur", "0.000", 14, lambda n, r: nz(r.cur)))
    if has_power:
        specs.append(("Power (W)", "power", "0.00", 12, lambda n, r: None))
    shown_extras = [e for e in charging_analysis.get("extras", [])
                    if not is_redundant(e[1]) and not (has_power and _norm(e[1]) in ("power", "powerw"))]
    for key_, name_, numeric_ in shown_extras[:MAX_SUMMARY_EXTRA]:
        specs.append((str(name_), "x", None, 16,
                      (lambda k: (lambda n, r: nz(r[k]) if numeric_ else (r[k] if str(r[k]).strip() not in ("", "nan") else None)))(key_)))
    specs += [("Full Charge Time", "full", None, 20, None), ("Charging Stop", "stop", None, 20, None)]
    cols = [sp[0] for sp in specs]
    ncols = len(cols)
    col_of = {sp[1]: i + 1 for i, sp in enumerate(specs) if sp[1] not in ("x",)}
    # Device / test information grid (two label-value pairs per row)
    ordered = [("Model", metadata["Model Name"]), ("HS Sample Type", metadata["Sample Type"]),
               ("SW", extra_info.get("SW")), ("Charger Adapter", extra_info.get("Charger Adapter")),
               ("Charger Sample Type", extra_info.get("Charger Sample Type")), ("Battery", extra_info.get("Battery")),
               ("Device Info", extra_info.get("Device Info")), ("Connector", extra_info.get("Connector")),
               ("Date", metadata["Testing Date"]), ("Tester", metadata["Tester"])]
    if metadata.get("Additional Information"):
        ordered.append(("Additional Info", metadata["Additional Information"]))
    pairs = [(k, v) for k, v in ordered if v]            # skip optional fields left blank
    return specs, has_power, pairs


def _add_summary_sheet(wb, metadata, extra_info, charging_analysis):
    if "Charging Summary" in wb.sheetnames:
        del wb["Charging Summary"]
    ws = wb.create_sheet("Charging Summary", 1)          # Dashboard | Charging Summary | Test Data
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90

    specs, has_power, pairs = summary_layout(metadata, extra_info, charging_analysis)
    tbl = charging_analysis["table"]
    has_cur = charging_analysis["has_current"]
    nz = lambda v: None if pd.isna(v) else v
    cols = [sp[0] for sp in specs]
    ncols = len(cols)
    col_of = {sp[1]: i + 1 for i, sp in enumerate(specs) if sp[1] not in ("x",)}
    thin = Side(style="thin", color=LINE)
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    def put(r, c1, c2, value, font, fill=None, align="center", border=True, wrap=False):
        if c2 > c1: ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        cell = ws.cell(r, c1, value)
        cell.font, cell.alignment = font, Alignment(horizontal=align, vertical="center", wrap_text=wrap)
        for cc in range(c1, c2 + 1):
            if fill: ws.cell(r, cc).fill = fill
            if border: ws.cell(r, cc).border = box
        return cell

    # Title
    put(1, 1, ncols, "CHARGING TEST SUMMARY", Font(name="Aptos Display", size=16, bold=True, color=WHITE),
        PatternFill("solid", fgColor=NAVY), border=False)
    ws.row_dimensions[1].height = 45

    r = 3
    info_blocks = [(1, 3), (6, 8)] if ncols >= 10 else [(1, 3), (5, 7)]      # narrower tables use fewer columns
    stat_blocks = [(1, 3, 4, 5), (6, 8, 9, ncols)] if ncols >= 10 else [(1, 2, 3, 4), (5, 6, 7, ncols)]
    lab_font = Font(name="Aptos", size=10, bold=True, color=BLUE)
    val_font = Font(name="Aptos", size=10, color=INK)
    for k in range(0, len(pairs), 2):
        for (label, value), (cl, cv) in zip(pairs[k:k+2], info_blocks):
            put(r, cl, cl + 1, label, lab_font, PatternFill("solid", fgColor=LIGHT_BLUE))
            put(r, cv, min(cv + 1, ncols), value, val_font, PatternFill("solid", fgColor=WHITE), wrap=True)
        ws.row_dimensions[r].height = 24
        r += 1

    # Table header
    hdr = r + 1
    for c, name in enumerate(cols, start=1):
        cell = ws.cell(hdr, c, name)
        cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=thin, right=thin, top=thin, bottom=Side(style="medium", color=NAVY))
    ws.row_dimensions[hdr].height = 32

    # Table rows
    idx = charging_analysis["idx"]
    key_rows = {idx["i100"], idx["stop"]}
    first = hdr + 1
    body_specs = specs[:-2]
    for n, row in tbl.iterrows():
        rr = first + n
        values = [sp[4](n, row) for sp in body_specs]
        fmts = [sp[2] for sp in body_specs]
        fill = PatternFill("solid", fgColor=WHITE if n % 2 == 0 else PALE)
        for c, (v, f) in enumerate(zip(values, fmts), start=1):
            cell = ws.cell(rr, c, v)
            cell.font = Font(name="Aptos", size=10, color=INK)
            cell.fill, cell.border = fill, box
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if f: cell.number_format = f
        if has_power:                                       # Power (W) = Voltage (V) x Current (A) as a live formula, like the manual report (mV values are converted to V)
            vl, cl = get_column_letter(col_of["volt"]), get_column_letter(col_of["cur"])
            ws.cell(rr, col_of["power"]).value = (f"=IF(AND(ISNUMBER({vl}{rr}),ISNUMBER({cl}{rr})),"
                                                  f"IF({vl}{rr}>100,{vl}{rr}/1000,{vl}{rr})*{cl}{rr},\"\")")
        ws.row_dimensions[rr].height = 22
    last = first + len(tbl) - 1

    # Bold the 100% and Charging-stop rows
    for n, row in tbl.iterrows():
        if row["key"]:
            for c in range(1, ncols - 1):
                ws.cell(first + n, c).font = Font(name="Aptos", size=10, bold=True, color=NAVY)

    # Highlighted result cells (green = Full Charge Time, yellow = Charging Stop), merged down the table like the manual
    for c, text, color in ((ncols - 1, charging_analysis["full_text"], "00B050"), (ncols, charging_analysis["stop_text"], "FFFF00")):
        ws.merge_cells(start_row=first, start_column=c, end_row=last, end_column=c)
        cell = ws.cell(first, c, text)
        cell.font = Font(name="Aptos", size=12, bold=True, color="000000")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for rr in range(first, last + 1):
            ws.cell(rr, c).fill = PatternFill("solid", fgColor=color)
            ws.cell(rr, c).border = box

    # Analysis block
    r = last + 2
    put(r, 1, ncols, "CHARGING ANALYSIS", Font(name="Aptos", size=10, bold=True, color=WHITE),
        PatternFill("solid", fgColor=BLUE))
    ws.row_dimensions[r].height = 24
    r += 1
    stats = charging_analysis["stats"]
    for k in range(0, len(stats), 2):
        for (label, value), (cl, cl2, cv, cv2) in zip(stats[k:k+2], stat_blocks):
            put(r, cl, cl2, label, lab_font, PatternFill("solid", fgColor=LIGHT_BLUE), align="left")
            put(r, cv, cv2, value, val_font, PatternFill("solid", fgColor=WHITE))
        ws.row_dimensions[r].height = 22
        r += 1
    put(r + 1, 1, ncols, charging_analysis["note"] + "  Charged (%) = gain since the previous row.",
        Font(name="Aptos", size=10, color="333333"), align="left", border=False, wrap=True)
    ws.row_dimensions[r + 1].height = 44

    # Column widths
    for c, w in enumerate([sp[3] for sp in specs], start=1):
        ws.column_dimensions[get_column_letter(c)].width = w

    # Print setup (A4 landscape, one page wide)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 1
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.print_area = f"A1:{get_column_letter(ncols)}{r + 1}"



# ----------------------------------------------------------------------------
# Helio branding and report authentication stamp
# ----------------------------------------------------------------------------
LOGO_PATH = Path(__file__).resolve().parent / "assets" / "helio_logo_white.png"


def add_logo(ws, height_px=34):
    """White Helio wordmark at the left of the green title banner (row 1)."""
    if not LOGO_PATH.exists():
        return
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils.units import pixels_to_EMU
    img = XLImage(str(LOGO_PATH))
    ratio = img.width / img.height
    w, h = int(height_px * ratio), height_px
    img.width, img.height = w, h
    img.anchor = OneCellAnchor(_from=AnchorMarker(col=0, row=0, colOff=pixels_to_EMU(14), rowOff=pixels_to_EMU(12)),
                               ext=XDRPositiveSize2D(pixels_to_EMU(w), pixels_to_EMU(h)))
    ws.add_image(img)


def make_stamp(fingerprint, generated_at=None, tz_name=None, source_name="", source_sha256=""):
    """Authentication stamp: when and by what the report was generated, plus a Report ID.
    The ID is built from the generation time and a hash of the report data, so two different reports never share one."""
    now = generated_at or dt.datetime.now(dt.timezone.utc)
    tz = dt.timezone.utc
    if tz_name:
        try:
            tz = ZoneInfo(tz_name)
        except Exception:
            tz_name = None
    local = now.astimezone(tz)
    offset = local.strftime("%z")
    label = f"{tz_name + ', ' if tz_name else ''}UTC{offset[:3]}:{offset[3:]}"
    digest = hashlib.sha256((str(fingerprint) + local.isoformat()).encode("utf-8")).hexdigest()
    report_id = f"HLO-{local:%Y%m%d-%H%M%S}-{digest[:6].upper()}"
    generated = f"{local:%d %b %Y, %H:%M:%S} ({label})"
    text = f"Report ID: {report_id}   |   Generated: {generated}"
    if source_name:
        text += f"   |   Source file: {source_name}" + (f" (SHA-256 {source_sha256[:12]})" if source_sha256 else "")
    lines = [f"Report ID: {report_id}", f"Generated: {generated}"]
    if source_name:
        lines.append(f"Source file: {source_name}" + (f"  (SHA-256 {source_sha256[:12]})" if source_sha256 else ""))
    return {"id": report_id, "generated": generated, "text": text, "lines": lines, "datetime": local}


def _last_print_cell(ws):
    area = ws.print_area
    if isinstance(area, (list, tuple)):
        area = area[0]
    m = re.search(r"\$?([A-Z]+)\$?(\d+)$", str(area or ""))
    if m:
        return column_index_from_string(m.group(1)), int(m.group(2))
    return ws.max_column, ws.max_row


_OWN_FORMULA = re.compile(r"^=IF\(AND\(ISNUMBER\([A-Z]+\d+\),ISNUMBER\([A-Z]+\d+\)\),IF\([A-Z]+\d+>100,")


def neutralise_formulas(wb):
    """Security: text that came from the uploaded file or the form fields and starts with '=' would be saved as a live
    Excel formula (formula injection, e.g. =HYPERLINK(...) or =cmd|...). Keep it as plain text. Only the report's own
    Power (W) formula is left alone."""
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f" and isinstance(cell.value, str) and not _OWN_FORMULA.match(cell.value):
                    cell.data_type = "s"


def apply_stamp(wb, stamp, logo_sheets=()):
    """Adds the stamp line under each report sheet, a print footer, document properties and the logo."""
    neutralise_formulas(wb)
    for ws in wb.worksheets:
        if ws.title in logo_sheets:
            add_logo(ws)
        last_col, last_row = _last_print_cell(ws)
        if ws.title != "Test Data" and ws.title != "Comparison Data":
            row = last_row + 1
            for k, line in enumerate(stamp.get("lines") or [stamp["text"]]):
                ws.merge_cells(start_row=row + k, start_column=1, end_row=row + k, end_column=last_col)
                cell = ws.cell(row + k, 1, line)
                cell.font = Font(name="Aptos", size=10, bold=(k == 0), color="333333")
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                ws.row_dimensions[row + k].height = 20 if len(line) < 110 else 32
            row += len(stamp.get("lines") or [1]) - 1
            ws.print_area = f"A1:{get_column_letter(last_col)}{row}"
        ws.oddFooter.left.text = stamp["id"]
        ws.oddFooter.left.size = 8
        ws.oddFooter.center.text = "Generated " + stamp["generated"]
        ws.oddFooter.center.size = 8
        ws.oddFooter.right.text = "Page &P of &N"
        ws.oddFooter.right.size = 8
    wb.properties.created = stamp["datetime"].replace(tzinfo=None)
    wb.properties.keywords = stamp["id"]
    wb.properties.description = stamp["text"]
    wb.properties.creator = wb.properties.creator or "Helio Report Generator"


def fingerprint_of(df):
    return hashlib.sha256(df.to_csv(index=False).encode("utf-8", "replace")).hexdigest()


def build_report(df, metadata, extra_info=None, column_map=None, stamp=None):
    """Build the report. Returns (xlsx_bytes, analysis)."""
    extra_info = {k: v for k, v in (extra_info or {}).items() if v}
    column_map = column_map or detect_columns(df)
    # The report works out Full Charge Time and Charging Stop itself, so the file's own typed versions are left out.
    df = df.drop(columns=[c for c in df.columns if _norm(c) in COMPUTED_COLUMNS
                          and c not in {v for v in column_map.values() if isinstance(v, str)}])
    full_meta = {
        "Model Name": (metadata.get("Model Name") or "").strip() or "Not specified",
        "Sample Type": (metadata.get("Sample Type") or "").strip() or "Not specified",
        "Testing Date": (metadata.get("Testing Date") or "").strip() or "Not specified",
        "Tester": (metadata.get("Tester") or "").strip() or "Not specified",
        "Report Type": (metadata.get("Report Type") or "").strip() or "Charging & Discharging",
        "Additional Information": (metadata.get("Additional Information") or "").strip(),
    }
    analysis = analyse_charging(df, column_map)
    if not analysis["ok"]:
        raise ValueError(analysis["note"])
    wb = _build_workbook(df, full_meta, extra_info, column_map, analysis)
    stamp = stamp or make_stamp(fingerprint_of(df))
    analysis["stamp"] = stamp
    apply_stamp(wb, stamp, logo_sheets=("Dashboard", "Charging Summary", "Test Data"))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), analysis


def report_filename(metadata):
    model = (metadata.get("Model Name") or "").strip()
    safe = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in model).strip("_")
    return f"{safe or 'Charging_Test'}_Battery_Report.xlsx"
