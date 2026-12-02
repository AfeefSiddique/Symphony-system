"""Flexible reader for charging test files.

Accepts almost any CSV / Excel charging log or manual charging table and returns a clean DataFrame with the
columns the report engine expects:  datetime, level, temperature, voltage, [Charging current], status.

What it works out by itself
  * the delimiter of a CSV (comma, semicolon, tab, pipe) and its text encoding
  * the row that holds the column headers (notes or device info above the table are skipped)
  * which column is the time, level, temperature, voltage, current and status (many spellings)
  * the time source:  one date-time column  >  separate date + time columns  >  elapsed / "Taken Time" minutes
                      >  clock time only (midnight roll-over handled)
  * level written as 55, 55.5, "55%" or as a 0-1 fraction (0.55)
  * day-first or month-first dates (chosen from the data itself)
  * the best worksheet of an Excel file when none is chosen

Public function:  auto_load(file, filename, sheet_name=None, header_row=None) -> dict
    keys: df, column_map, header_row, sheet, notes (list of plain-language findings)
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import re
from pathlib import Path

import numpy as np
import pandas as pd

SUPPORTED = (".csv", ".xlsx", ".xlsm")
COMPUTED_COLUMNS = {"chargingstop", "fullchargetime", "fullcharge"}      # calculated by the report itself
MAX_ROWS = 200_000                     # refuse absurdly large files (protects the server)
SCAN_ROWS = 60                         # how far down to look for the header row
BASE_DATE = dt.datetime(2000, 1, 1)    # used when a file has no calendar date at all

# role -> regex on the lower-cased header text. First role that matches a header wins (order matters).
ROLE_PATTERNS = [
    ("datetime", r"date\s*[/&-]?\s*time|timestamp|time\s*stamp"),
    ("elapsed", r"elapsed|taken\s*time|duration|time\s*\(?\s*(min|sec)|^minutes?$|^mins?$|time\s*/\s*min"),
    ("date", r"^(test(ing)?\s*)?date$|^day$"),
    ("time", r"^(clock\s*)?time$|iteration\s*time|^time\s*of\s*day$|^hh:mm"),
    ("level", r"battery\s*(percentage|percent|level|%|capacity|soc)|^(battery\s*)?(level|soc|percentage|percent)$|"
              r"^capacity|charge\s*(level|percent)|^bat(tery)?\s*%|^%$|^level\b|\bsoc\b"),
    ("temperature", r"temp"),
    ("voltage", r"volt"),
    ("current", r"current|ampere|^amps?$|\(a\)$|\(ma\)$"),
    ("status", r"status|^mode$|^state$|stage|charging\s*state"),
]
_ROLE_RX = [(r, re.compile(p, re.I)) for r, p in ROLE_PATTERNS]
# headers that must never be taken as the battery level
_NOT_LEVEL = re.compile(r"charged|charger|connector|health|design", re.I)


# ----------------------------------------------------------------------------
# Raw reading
# ----------------------------------------------------------------------------
def _decode(raw: bytes) -> str:
    for enc in ("utf-8-sig", "utf-16", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except (UnicodeDecodeError, UnicodeError):
            continue
    return raw.decode("latin-1", errors="replace")


def _read_csv_rows(file):
    file.seek(0)
    text = _decode(file.read())
    sample = text[:20000]
    try:
        delim = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        delim = max(",;\t|", key=sample.count)
    rows = [r for r in csv.reader(io.StringIO(text), delimiter=delim)]
    width = max((len(r) for r in rows), default=0)
    grid = [[(c.strip() if c.strip() != "" else None) for c in r] + [None] * (width - len(r)) for r in rows]
    return pd.DataFrame(grid, dtype=object)


def _read_excel_raw(file, sheet):
    file.seek(0)
    return pd.read_excel(file, sheet_name=sheet, header=None, dtype=object)


def sheet_names(file):
    file.seek(0)
    return pd.ExcelFile(file).sheet_names


# ----------------------------------------------------------------------------
# Header row and column roles
# ----------------------------------------------------------------------------
def _role_of(text):
    t = re.sub(r"\s+", " ", str(text).strip().lower())
    for role, rx in _ROLE_RX:
        if rx.search(t):
            if role == "level" and _NOT_LEVEL.search(t):
                continue
            return role
    return None


def _score_row(values):
    roles = {}
    for idx, v in enumerate(values):
        if isinstance(v, str) and v.strip():
            role = _role_of(v)
            if role and role not in roles:
                roles[role] = idx
    has_time = bool(roles.keys() & {"datetime", "elapsed", "time", "date"})
    score = len(roles) + (3 if "level" in roles else 0) + (2 if has_time else 0)
    return (score if ("level" in roles and has_time) else 0), roles


def find_header_row(raw):
    """0-based index of the best header row in the first SCAN_ROWS rows (None when nothing fits)."""
    best, best_i = 0, None
    for i in range(min(SCAN_ROWS, len(raw))):
        score, _ = _score_row(list(raw.iloc[i]))
        if score > best:
            best, best_i = score, i
    return best_i


def _frame_from_header(raw, hr):
    header = []
    seen = {}
    for j, v in enumerate(raw.iloc[hr]):
        name = str(v).strip() if v is not None and not (isinstance(v, float) and np.isnan(v)) else f"Unnamed: {j}"
        seen[name] = seen.get(name, 0) + 1
        header.append(name if seen[name] == 1 else f"{name}.{seen[name] - 1}")
    body = raw.iloc[hr + 1:].reset_index(drop=True)
    body.columns = header
    return body.dropna(how="all")


# ----------------------------------------------------------------------------
# Value conversion
# ----------------------------------------------------------------------------
def _to_number(series):
    """Numbers from numbers or text such as '55%', ' 4,120 mV', '36.5 C'."""
    def conv(v):
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return np.nan
        if isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
            return float(v)
        m = re.search(r"-?\d+(?:[.,]\d+)?", str(v).replace(" ", ""))
        return float(m.group(0).replace(",", ".")) if m else np.nan
    return series.map(conv).astype(float)


def _minutes_from_value(v):
    """Elapsed minutes from 10, '10 Min.', '2 hour 25 Minutes', '1:35', '00:10:00' or a timedelta."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return np.nan
    if isinstance(v, bool):
        return np.nan
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)
    if isinstance(v, pd.Timedelta):
        return v.total_seconds() / 60
    if isinstance(v, dt.timedelta):
        return v.total_seconds() / 60
    if isinstance(v, dt.time):
        return v.hour * 60 + v.minute + v.second / 60
    s = str(v).strip().lower()
    parts = re.findall(r"(\d+(?:\.\d+)?)\s*(hours?|hrs?|h|minutes?|mins?|m|seconds?|secs?|s)(?![a-z])", s)
    if parts:
        return sum(float(n) * (60 if u.startswith("h") else 1 / 60 if u.startswith("s") else 1) for n, u in parts)
    m = re.fullmatch(r"(\d+):(\d{2})(?::(\d{2}))?", s)
    if m:
        h, mm, ss = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
        return h * 60 + mm + ss / 60
    try:
        return float(s)
    except ValueError:
        return np.nan


def _clock_minutes(v):
    if isinstance(v, (dt.datetime, pd.Timestamp)):
        return v.hour * 60 + v.minute + v.second / 60
    if isinstance(v, dt.time):
        return v.hour * 60 + v.minute + v.second / 60
    if isinstance(v, str):
        m = re.search(r"(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([ap]m)?", v.strip().lower())
        if m:
            h, mm, ss = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
            if m.group(4) == "pm" and h < 12:
                h += 12
            if m.group(4) == "am" and h == 12:
                h = 0
            return h * 60 + mm + ss / 60
    return np.nan


def _parse_datetimes(values):
    """Parse date-times written either day-first or month-first; pick the reading that fits the data."""
    s = values.astype(object).map(lambda v: v if isinstance(v, (dt.datetime, pd.Timestamp)) else
                                  (None if v is None else str(v).strip()))
    already = s.map(lambda v: isinstance(v, (dt.datetime, pd.Timestamp)))
    if already.all():
        return pd.to_datetime(s), None
    best, best_key, best_label = None, None, None
    results = []
    for dayfirst in (True, False):
        try:
            parsed = pd.to_datetime(s, errors="coerce", format="mixed", dayfirst=dayfirst)
        except (TypeError, ValueError):
            parsed = pd.to_datetime(s, errors="coerce", dayfirst=dayfirst)
        valid = int(parsed.notna().sum())
        reversals = int((parsed.dropna().diff().dt.total_seconds() < 0).sum())
        span = (parsed.max() - parsed.min()).total_seconds() if valid else 0
        key = (-valid, reversals, span)                       # more valid, fewer reversals, shorter span
        results.append(parsed)
        if best_key is None or key < best_key:
            best, best_key, best_label = parsed, key, "day-first" if dayfirst else "month-first"
    if results[0].equals(results[1]):
        best_label = None                                     # both readings agree: nothing to report
    return best, best_label


def _find_date_above(raw, hr):
    """A calendar date written above the table (e.g. 'Date: 08/06/2025')."""
    for i in range(min(hr, 15)):
        cells = [v for v in raw.iloc[i] if v is not None and not (isinstance(v, float) and np.isnan(v))]
        for j, v in enumerate(cells):
            if isinstance(v, (dt.datetime, pd.Timestamp)) and v.year > 1990:
                return v.to_pydatetime() if hasattr(v, "to_pydatetime") else v
            if isinstance(v, str) and re.match(r"\s*(test(ing)?\s*)?date\b", v.strip(), re.I):
                tail = v.split(":", 1)[1].strip() if ":" in v else ""
                if tail == "" and j + 1 < len(cells):            # "Date:" with the value in the next cell
                    tail = cells[j + 1]
                if isinstance(tail, (dt.datetime, pd.Timestamp)):
                    return tail
                p, _ = _parse_datetimes(pd.Series([str(tail)]))
                if p.notna().iloc[0]:
                    return p.iloc[0].to_pydatetime()
    return None


# ----------------------------------------------------------------------------
# Main entry
# ----------------------------------------------------------------------------
def _choose_sheet(file, sheets):
    best, best_score = sheets[0], -1
    for sh in sheets:
        try:
            raw = _read_excel_raw(file, sh)
        except Exception:
            continue
        i = find_header_row(raw)
        score = _score_row(list(raw.iloc[i]))[0] if i is not None else 0
        if score > best_score:
            best, best_score = sh, score
    return best


def qualifying_sheets(file):
    """Worksheets that contain a charging table (a level column and a time column)."""
    out = []
    for sh in sheet_names(file):
        try:
            raw = _read_excel_raw(file, sh)
        except Exception:
            continue
        if find_header_row(raw) is not None:
            out.append(sh)
    return out


def best_sheet(file):
    """Index of the worksheet that most looks like a charging table (0 when unsure)."""
    sheets = sheet_names(file)
    return sheets.index(_choose_sheet(file, sheets)) if len(sheets) > 1 else 0


def auto_load(file, filename, sheet_name=None, header_row=None):
    """Read any supported charging file. header_row is 1-based; None means detect it."""
    ext = Path(filename).suffix.lower()
    if ext not in SUPPORTED:
        raise ValueError("Supported input formats are .xlsx, .xlsm and .csv")
    notes, sheet = [], None
    if ext == ".csv":
        raw = _read_csv_rows(file)
    else:
        sheets = sheet_names(file)
        sheet = sheet_name or (sheets[0] if len(sheets) == 1 else _choose_sheet(file, sheets))
        if sheet_name is None and len(sheets) > 1:
            notes.append(f"Worksheet '{sheet}' was chosen automatically because it holds the charging table.")
        raw = _read_excel_raw(file, sheet)
    if len(raw) > MAX_ROWS:
        raise ValueError(f"The file has more than {MAX_ROWS:,} rows. Please upload a shorter log.")
    if raw.dropna(how="all").empty:
        raise ValueError("The file is empty.")

    if header_row is None:
        hr = find_header_row(raw)
        if hr is None:
            first = [str(v) for v in raw.iloc[0] if v is not None][:8]
            raise ValueError("No charging table was found. The file needs a header row with at least a battery level "
                             "column (e.g. level, battery %, percentage) and a time column (e.g. datetime, time, "
                             "elapsed, taken time). The first row contains: " + ", ".join(first))
        notes.append(f"Column headers found on row {hr + 1}.") if hr > 0 else None
    else:
        hr = int(header_row) - 1
        if hr >= len(raw):
            raise ValueError("The selected header row is below the end of the data.")
    body = _frame_from_header(raw, hr)
    _, roles_idx = _score_row(list(raw.iloc[hr]))
    cols = list(body.columns)
    role_col = {r: cols[i] for r, i in roles_idx.items() if i < len(cols)}
    if "level" not in role_col:
        raise ValueError("No battery level column was recognised. Headers found: " + ", ".join(cols[:12]))

    level = _to_number(body[role_col["level"]])
    valid_lvl = level.dropna()
    if len(valid_lvl) and valid_lvl.max() <= 1.0 and valid_lvl.min() >= 0:
        level = level * 100
        notes.append("Battery level was stored as a fraction (0-1) and was converted to %.")

    # ---- time ----
    ts, source, used = None, "", set()
    if "datetime" in role_col:
        ts, label = _parse_datetimes(body[role_col["datetime"]])
        used = {role_col["datetime"]}
        source = f"time from '{role_col['datetime']}'" + (f" ({label} dates)" if label else "")
    elif "date" in role_col and "time" in role_col:
        date_p, label = _parse_datetimes(body[role_col["date"]])
        tmin = body[role_col["time"]].map(_clock_minutes)
        ts = date_p + pd.to_timedelta(tmin, unit="m")
        used = {role_col["date"], role_col["time"]}
        source = f"time from '{role_col['date']}' + '{role_col['time']}'" + (f" ({label} dates)" if label else "")
    if ts is None or ts.notna().sum() < 2:
        used = set()
        base = _find_date_above(raw, hr)
        elapsed = body[role_col["elapsed"]].map(_minutes_from_value) if "elapsed" in role_col else None
        if elapsed is not None and elapsed.notna().sum() >= max(2, 0.8 * len(body)):
            ts = pd.Series(pd.Timestamp(base or BASE_DATE), index=body.index) + pd.to_timedelta(elapsed, unit="m")
            used = {role_col["elapsed"]}
            source = f"elapsed minutes from '{role_col['elapsed']}'"
        elif "time" in role_col:
            clock = body[role_col["time"]].map(_clock_minutes)
            if clock.notna().sum() >= 2:
                adj, offset, prev = [], 0.0, None
                for c in clock:
                    if not np.isnan(c):
                        if prev is not None and c < prev - 1:
                            offset += 1440                       # passed midnight
                        prev = c
                        adj.append(c + offset)
                    else:
                        adj.append(np.nan)
                ts = pd.Series(pd.Timestamp(base or BASE_DATE), index=body.index) + pd.to_timedelta(adj, unit="m")
                used = {role_col["time"]}
                source = f"clock times from '{role_col['time']}'"
        if ts is None or ts.notna().sum() < 2:
            raise ValueError("No usable time information was found (needs a date-time column, date + time columns, "
                             "or elapsed minutes).")
        if base is None:
            notes.append("The file has no calendar date, so dates in the report start from 01/01/2000; "
                         "elapsed times are still correct.")
    notes.append("Using " + source + ".")

    # ---- output table: the file's own headers are kept; time first, then the known columns, then every other column
    time_name = "Date & Time"
    out = pd.DataFrame({time_name: ts.dt.strftime("%Y-%m-%d %H:%M:%S")}, index=body.index)
    names = {"datetime": time_name}
    out[role_col["level"]] = level
    names["level"] = role_col["level"]
    for role in ("temperature", "voltage", "current"):
        if role in role_col:
            out[role_col[role]] = _to_number(body[role_col[role]])
            names[role] = role_col[role]
    if "status" in role_col:
        out[role_col["status"]] = body[role_col["status"]].astype(str).str.strip().replace({"None": "", "nan": ""})
        names["status"] = role_col["status"]
    used |= {role_col[r] for r in ("level", "temperature", "voltage", "current", "status") if r in role_col}
    extras, skipped_computed = [], []
    for c in cols:
        if c in used or c.startswith("Unnamed") or c in out.columns:
            continue
        if re.sub(r"[^a-z0-9]", "", c.lower()) in COMPUTED_COLUMNS:
            skipped_computed.append(c)                           # the report calculates these itself
            continue
        col = body[c]
        if col.map(lambda v: v is None or (isinstance(v, float) and np.isnan(v)) or str(v).strip() == "").all():
            continue                                             # completely empty column
        out[c] = col.map(lambda v: v.strip() if isinstance(v, str) else v)
        extras.append(c)

    keep = out[role_col["level"]].notna() & ts.notna()
    dropped = int((~keep).sum())
    out = out[keep].reset_index(drop=True)
    if dropped:
        notes.append(f"{dropped} row(s) without a valid time or level (notes, totals, blank rows) were ignored.")
    if len(out) < 2:
        raise ValueError("Fewer than two valid readings were found below the header row.")
    for role in ("temperature", "voltage", "current"):           # known column present but holding no numbers
        if role in names and out[names[role]].isna().all():
            out = out.drop(columns=names.pop(role))
    if skipped_computed:
        notes.append("Left out because the report calculates them itself: " + ", ".join(skipped_computed) + ".")
    if extras:
        notes.append("Additional columns kept in the report: " + ", ".join(extras) + ".")
    column_map = {"datetime": time_name, "date": None, "time": None, "level": names["level"],
                  "temperature": names.get("temperature"), "voltage": names.get("voltage"),
                  "current": names.get("current"), "status": names.get("status")}
    return {"df": out, "column_map": column_map, "header_row": hr + 1, "sheet": sheet, "notes": notes,
            "extra_columns": extras}
