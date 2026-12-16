"""Shared helpers used by every tool: reading files, parsing values, writing Excel."""
import csv
import os
import re
import sys
from collections import Counter
from pathlib import Path

import pandas as pd
from dateutil import parser as dateparser
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
RULES_DIR = ROOT / "rules"

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")


# --------------------------------------------------------------------------
# Small value helpers
# --------------------------------------------------------------------------

def is_blank(value):
    if value is None:
        return True
    if isinstance(value, float) and pd.isna(value):
        return True
    if value is pd.NaT or value is pd.NA:
        return True
    return isinstance(value, str) and value.strip() == ""


def norm_header(text):
    """'Amount (SGD)' -> 'amount sgd'   'Unit_Price' -> 'unit price'"""
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", str(text).lower())).strip()


def tidy_text(value):
    """Trim and collapse repeated spaces."""
    return re.sub(r"\s+", " ", str(value)).strip()


def smart_title(text):
    """'mcdonald's TAMPINES' -> "Mcdonald's Tampines" """
    return re.sub(r"[A-Za-z][A-Za-z'’]*", lambda m: m.group(0).capitalize(), text)


def unify_case(series):
    """Make 'KOPI', 'kopi' and 'Kopi' one value. Returns (new_series, number_changed).

    Only touches values that are the same text apart from capitalisation, so
    a column of genuinely different names is left alone.
    """
    values = series.dropna()
    groups = {}
    for v in values:
        groups.setdefault(str(v).lower(), Counter())[str(v)] += 1
    canonical = {}
    for key, variants in groups.items():
        if len(variants) < 2:
            continue
        best = variants.most_common(1)[0][0]
        if best == best.lower() or best == best.upper():
            best = smart_title(best)
        canonical[key] = best
    if not canonical:
        return series, 0
    changed = 0
    out = []
    for v in series:
        if isinstance(v, str) and v.lower() in canonical and canonical[v.lower()] != v:
            out.append(canonical[v.lower()])
            changed += 1
        else:
            out.append(v)
    return pd.Series(out, index=series.index, dtype=object), changed


# --------------------------------------------------------------------------
# Numbers
# --------------------------------------------------------------------------

def parse_amount(value):
    """Lenient: '$1,200.50' -> 1200.5   '(45.00)' -> -45.0   '12.30 DR' -> -12.3   '' -> None"""
    if is_blank(value):
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().upper()
    sign = 1
    if text.endswith("DR") or text.startswith("DR"):
        sign, text = -1, text.replace("DR", "")
    elif text.endswith("CR") or text.startswith("CR"):
        text = text.replace("CR", "")
    if "(" in text and ")" in text:
        sign = -sign
    if text.strip().startswith("-") or text.strip().endswith("-"):
        sign = -sign
    digits = re.sub(r"[^0-9.]", "", text)
    if digits in ("", "."):
        return None
    try:
        return sign * float(digits)
    except ValueError:
        return None


_NUM_RE = re.compile(
    r"^\(?[-+]?\s*(?:[A-Za-z]{0,3}\$|[€£¥]|rm|usd|sgd)?\s*[-+]?\d[\d,]*(?:\.\d+)?\s*\)?\s*"
    r"(?:%|cr|dr|pcs?|pieces?|units?|ea|x)?$", re.I)


def parse_number_strict(value):
    """Strict: only text that is clearly a number ('$1,200', '12 pcs', '(5.00)'). Else None."""
    if is_blank(value) or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not _NUM_RE.match(text):
        return None
    return parse_amount(text)


# --------------------------------------------------------------------------
# Dates
# --------------------------------------------------------------------------

_MONTHS = "jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec"
_DATE_PATTERNS = [
    re.compile(r"^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$"),
    re.compile(rf"^\d{{1,2}}[ \-/.]*(?:{_MONTHS})[a-z]*[ \-/.,]*\d{{2,4}}$", re.I),
    re.compile(rf"^(?:{_MONTHS})[a-z]*[ .]+\d{{1,2}},?\s+\d{{2,4}}$", re.I),
]


def looks_like_date(value):
    if isinstance(value, (pd.Timestamp,)) or hasattr(value, "year") and hasattr(value, "month"):
        return True
    if not isinstance(value, str):
        return False
    text = value.strip()
    return any(p.match(text) for p in _DATE_PATTERNS)


_date_cache = {}


def parse_date(value, day_first=True):
    """Understands 03/11/2026, 3 Nov 2026, 2026-11-03, 03-Nov-26 ..."""
    if is_blank(value):
        return pd.NaT
    if isinstance(value, pd.Timestamp):
        return value
    if hasattr(value, "year") and hasattr(value, "month") and not isinstance(value, str):
        return pd.Timestamp(value)
    text = str(value).strip()
    key = (text, day_first)
    if key in _date_cache:
        return _date_cache[key]
    # Year-first dates (2026-11-03) must NOT be read day-first.
    is_iso = bool(re.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", text))
    try:
        result = pd.Timestamp(dateparser.parse(text, dayfirst=day_first and not is_iso))
    except (ValueError, OverflowError, TypeError):
        result = pd.NaT
    _date_cache[key] = result
    return result


# --------------------------------------------------------------------------
# Reading files
# --------------------------------------------------------------------------

def read_raw(path, sheet=None):
    """Read any CSV/Excel file as a plain grid of text, with no header assumptions."""
    p = Path(path)
    if not p.exists():
        sys.exit(f"File not found: {path}")
    if p.suffix.lower() == ".pdf":
        from .pdfstatement import read_pdf_grid          # imported here: PDF support is optional
        return read_pdf_grid(p)
    if p.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
        try:
            return pd.read_excel(p, header=None, dtype=object, sheet_name=sheet if sheet else 0)
        except ValueError as err:
            if "Worksheet" in str(err) or "sheet" in str(err).lower():
                sys.exit(f"Could not find that sheet in {path}: {err}")
            sys.exit(f"Could not open {path} as an Excel file. It may be damaged, password protected, or not "
                     "really an Excel file. Try opening it in Excel and saving it again.")
        except Exception as err:
            sys.exit(f"Could not open {path} as an Excel file ({type(err).__name__}). It may be damaged, "
                     "password protected, or already open in another program.")
    last_error = None
    for encoding in ("utf-8-sig", "latin-1"):
        try:
            with open(p, newline="", encoding=encoding) as f:
                rows = list(csv.reader(f))
            break
        except UnicodeDecodeError as err:
            last_error = err
    else:
        raise last_error
    if not rows:
        sys.exit(f"The file is empty: {path}")
    width = max(len(r) for r in rows)
    first = next((r for r in rows if any(c.strip() for c in r)), [])
    if len(first) == 1 and any(first[0].count(sep) >= 2 for sep in (";", "\t")):
        sys.exit(f"{path} looks like it is separated by semicolons or tabs, not commas. Open it in Excel and "
                 "save it as 'CSV (Comma delimited)', or use the Excel version of the file.")
    return pd.DataFrame([r + [""] * (width - len(r)) for r in rows], dtype=object)


def read_table(path, sheet=None):
    """Read a file whose first real row is a header. Skips title lines above it.

    Returns (DataFrame of objects, header_row_index, first_data_row_number_in_file).
    """
    raw = read_raw(path, sheet)
    counts = [sum(not is_blank(v) for v in raw.iloc[i].tolist()) for i in range(min(40, len(raw)))]
    if not counts or max(counts) == 0:
        sys.exit(f"No data found in {path}")
    threshold = max(2, 0.6 * max(counts)) if max(counts) >= 2 else 1
    header_row = next(i for i, c in enumerate(counts) if c >= threshold)

    names, seen = [], Counter()
    for j, v in enumerate(raw.iloc[header_row].tolist()):
        name = tidy_text(v) if not is_blank(v) else f"Column {j + 1}"
        seen[name] += 1
        names.append(name if seen[name] == 1 else f"{name}_{seen[name]}")
    body = raw.iloc[header_row + 1:].reset_index(drop=True)
    body.columns = names
    return body, header_row, header_row + 2   # +2: Excel rows start at 1 and header is one row


# --------------------------------------------------------------------------
# Writing Excel
# --------------------------------------------------------------------------

def to_cell(value):
    if value is None:
        return None
    if isinstance(value, pd.Timestamp):
        return None if pd.isna(value) else value.to_pydatetime()
    if isinstance(value, pd.Period):
        return str(value)
    if not isinstance(value, str):
        try:
            if pd.isna(value):
                return None
        except (TypeError, ValueError):
            pass
    return value


def write_table(ws, df, top=1, formats=None):
    """Write a DataFrame with a styled header. `formats` maps column name -> number format.

    Returns the last row used.
    """
    formats = formats or {}
    for j, name in enumerate(df.columns, start=1):
        cell = ws.cell(row=top, column=j, value=str(name))
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for i, row in enumerate(df.itertuples(index=False), start=top + 1):
        for j, (name, value) in enumerate(zip(df.columns, row), start=1):
            cell = ws.cell(row=i, column=j, value=to_cell(value))
            if name in formats:
                cell.number_format = formats[name]
    return top + len(df)


def autosize(ws, max_width=50):
    for col in ws.columns:
        longest = max((len(str(c.value)) for c in col if c.value is not None), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(longest + 3, max_width)


def bar_chart(ws, title, data_cols, header_row, last_row, anchor, y_title, cat_col=1):
    chart = BarChart()
    chart.type = "col"
    chart.title, chart.y_axis.title = title, y_title
    for c in data_cols:
        chart.add_data(Reference(ws, min_col=c, min_row=header_row, max_row=last_row),
                       titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=cat_col, min_row=header_row + 1, max_row=last_row))
    chart.height, chart.width = 9, 18
    ws.add_chart(chart, anchor)


def add_log_sheet(wb, log, title="Cleaning Log", extra_lines=()):
    ws = wb.create_sheet(title)
    last = write_table(ws, pd.DataFrame(log, columns=["What happened", "Detail"]))
    for i, line in enumerate(extra_lines, start=last + 2):
        ws.cell(row=i, column=1, value=line).font = Font(bold=line.isupper() or line.endswith(":"))
    autosize(ws, max_width=80)
    return ws


def save_workbook(wb, path):
    """Save an Excel report safely.

    The report is written to a temporary file first and swapped in at the end, so a report is never
    seen half-written. If Windows has the old report locked (open in Excel) you get a plain-English message.
    """
    path = Path(path)
    temp = path.with_name(f".{path.name}.part")
    try:
        wb.save(temp)
        os.replace(temp, path)
    except PermissionError:
        _remove_quietly(temp)
        sys.exit(f"Could not save {path}. It is probably still open in Excel. Close that Excel window "
                 "(or save the report under another name with -o) and run the command again.")
    except OSError as err:
        _remove_quietly(temp)
        sys.exit(f"Could not save {path}: {err}")


def _remove_quietly(path):
    try:
        Path(path).unlink()
    except OSError:
        pass
