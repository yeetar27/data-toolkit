"""Clean tool: any messy spreadsheet -> clean table, review list, column profile, quick stats.

No fixed column names. It works out for itself which columns hold dates, numbers or
text, fixes each one, and writes down everything it changed.
"""
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

from .common import (
    save_workbook,
    add_log_sheet, autosize, bar_chart, is_blank, looks_like_date, parse_date,
    parse_number_strict, read_table, tidy_text, unify_case, write_table,
)

# Columns with names like these hold identifiers: never turn them into numbers.
ID_HINT = re.compile(r"\b(id|code|phone|mobile|tel|telephone|postal|zip|nric|fin|passport|account|acct|"
                     r"sku|no|num|number|ref|reference|barcode|isbn|contact)\b", re.I)
PLAIN_NUMBER = re.compile(r"^-?\d+(\.\d+)?$")
# Adding these up is meaningless (e.g. unit prices), so summaries use the average instead.
AVERAGE_HINT = re.compile(r"\b(price|rate|unit|avg|average|percent|pct|score|age|ratio|margin)\b|%", re.I)


# --------------------------------------------------------------------------
# Detecting what each column holds
# --------------------------------------------------------------------------

def infer_type(series, name):
    values = [v for v in series if not is_blank(v)]
    if not values:
        return "empty"
    n = len(values)
    if sum(looks_like_date(v) for v in values) / n >= 0.8:
        return "date"
    if not ID_HINT.search(str(name)):
        strs = [v for v in values if isinstance(v, str)]
        digit_ids = strs and all(re.fullmatch(r"\d{7,}", s) for s in strs)
        leading_zero = any(re.fullmatch(r"0\d+", s) for s in strs)
        if not digit_ids and not leading_zero:
            if sum(parse_number_strict(v) is not None for v in values) / n >= 0.8:
                return "number"
    return "text"


def number_format(values):
    nums = [v for v in values if v is not None and not pd.isna(v)]
    if not nums:
        return "General"
    if all(float(v).is_integer() for v in nums):
        return "0" if all(1900 <= v <= 2100 for v in nums) else "#,##0"
    return "#,##0.00"


# --------------------------------------------------------------------------
# The cleaning pipeline
# --------------------------------------------------------------------------

def clean_dataframe(df, first_row=2, dedupe=True, drop_missing=(), day_first=True):
    """Clean a table of raw cell values.

    Returns a dict with: clean, removed, review, profile, types, log.
    """
    df = df.copy()
    cols = list(df.columns)
    df["_row"] = range(first_row, first_row + len(df))
    log = [("Rows in original file", len(df))]
    removed, review = [], []

    # 1. Trim and collapse spaces; empty strings become real blanks.
    spaced = 0
    for c in cols:
        def fix(v):
            if is_blank(v):
                return None
            return tidy_text(v) if isinstance(v, str) else v
        new = df[c].map(fix)
        spaced += sum(1 for a, b in zip(df[c], new) if isinstance(a, str) and not is_blank(a) and a != b)
        df[c] = new
    log.append(("Cells with extra spaces tidied", spaced))

    # 2. Blank rows and columns
    blank_rows = df[cols].isna().all(axis=1)
    log.append(("Blank rows removed", int(blank_rows.sum())))
    df = df[~blank_rows].reset_index(drop=True)
    empty_cols = [c for c in cols if df[c].isna().all()]
    if empty_cols:
        df = df.drop(columns=empty_cols)
        cols = [c for c in cols if c not in empty_cols]
        log.append(("Empty columns removed", ", ".join(empty_cols)))

    # 3. Work out each column's type and convert
    types = {}
    for c in cols:
        t = infer_type(df[c], c)
        types[c] = t
        original = df[c].copy()
        if t == "number":
            parsed = [parse_number_strict(v) for v in original]    # a plain list: pandas would turn None into NaN
            fixed = sum(1 for a, b in zip(original, parsed)
                        if isinstance(a, str) and b is not None and not PLAIN_NUMBER.match(a))
            for idx, (a, b) in enumerate(zip(original, parsed)):
                if not is_blank(a) and b is None:
                    review.append((int(df.at[idx, "_row"]), c, a, "Expected a number"))
            ints = all(float(v).is_integer() for v in parsed if v is not None)
            df[c] = pd.Series([None if v is None else (int(v) if ints else float(v)) for v in parsed],
                              index=df.index, dtype=object)
            if fixed:
                log.append((f"Column '{c}': numbers cleaned (symbols, commas, units removed)", fixed))
        elif t == "date":
            parsed = original.map(lambda v: parse_date(v, day_first))
            fixed = sum(1 for a, b in zip(original, parsed)
                        if isinstance(a, str) and not pd.isna(b) and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", a))
            for idx, (a, b) in enumerate(zip(original, parsed)):
                if not is_blank(a) and pd.isna(b):
                    review.append((int(df.at[idx, "_row"]), c, a, "Expected a date"))
            df[c] = pd.Series([None if pd.isna(v) else v for v in parsed], index=df.index, dtype=object)
            if fixed:
                log.append((f"Column '{c}': dates converted to one format", fixed))
        elif t == "text":
            new, changed = unify_case(df[c])
            df[c] = new
            if changed:
                log.append((f"Column '{c}': capitalisation made consistent", changed))

    # 4. Rows missing a required value
    wanted = {str(w).strip().lower() for w in drop_missing if str(w).strip()}
    if wanted:
        by_lower = {str(c).lower(): c for c in cols}
        unknown = wanted - set(by_lower)
        if unknown:
            sys.exit(f"--drop-missing: no column called {', '.join(sorted(unknown))}. "
                     f"Columns are: {', '.join(map(str, cols))}")
        needed = [by_lower[w] for w in wanted]
        missing_mask = df[needed].isna().any(axis=1)
        if missing_mask.any():
            part = df[missing_mask].copy()
            part["Reason"] = "Missing a required value (" + ", ".join(map(str, needed)) + ")"
            removed.append(part)
        log.append((f"Rows missing {', '.join(map(str, needed))} removed", int(missing_mask.sum())))
        df = df[~missing_mask].reset_index(drop=True)

    # 5. Exact duplicates (the first copy is kept; removed copies are listed, not lost)
    if dedupe and cols:
        key = df[cols].astype(str)
        dup_mask = key.duplicated(keep="first")
        if dup_mask.any():
            part = df[dup_mask].copy()
            part["Reason"] = "Exact duplicate of an earlier row"
            removed.append(part)
        log.append(("Exact duplicate rows removed", int(dup_mask.sum())))
        df = df[~dup_mask].reset_index(drop=True)

    removed_df = pd.concat(removed, ignore_index=True) if removed else pd.DataFrame()
    if not removed_df.empty:
        removed_df = removed_df.rename(columns={"_row": "Original Row"})
        removed_df = removed_df[["Original Row", "Reason"] + cols]
    review_df = pd.DataFrame(review, columns=["Original Row", "Column", "Original Value", "Problem"])
    if not review_df.empty:
        log.append(("Values that could not be read (see Needs Review)", len(review_df)))

    clean = df.drop(columns="_row")
    log.append(("Rows in clean file", len(clean)))
    return {"clean": clean, "removed": removed_df, "review": review_df,
            "profile": profile(clean, types), "types": types, "log": log}


def profile(df, types):
    rows = []
    for c in df.columns:
        vals = [v for v in df[c] if not is_blank(v)]
        t = types.get(c, "text")
        lo = hi = None
        if vals and t in ("number", "date"):
            lo, hi = min(vals), max(vals)
            if t == "date":
                lo, hi = lo.strftime("%d/%m/%Y"), hi.strftime("%d/%m/%Y")
        example = ""
        if vals:
            example = vals[0].strftime("%d/%m/%Y") if t == "date" else str(vals[0])
        rows.append({"Column": c, "Detected Type": t, "Filled": len(vals), "Missing": len(df) - len(vals),
                     "Unique Values": len({str(v) for v in vals}), "Lowest": lo, "Highest": hi,
                     "Example": example})
    return pd.DataFrame(rows)


def add_calculated_column(result, spec):
    """spec like "Revenue=Unit Price*Qty": adds a new number column made from two existing ones."""
    if "=" not in spec:
        sys.exit('--calc should look like "Revenue=Unit Price*Qty"')
    new, rhs = (part.strip() for part in spec.split("=", 1))
    clean = result["clean"]
    by_lower = {str(c).lower(): c for c in clean.columns}
    for op in "*/+-":
        parts = rhs.split(op)
        for k in range(1, len(parts)):
            left, right = op.join(parts[:k]).strip().lower(), op.join(parts[k:]).strip().lower()
            if left in by_lower and right in by_lower:
                a, b = by_lower[left], by_lower[right]
                x, y = (pd.to_numeric(clean[c], errors="coerce") for c in (a, b))
                value = {"*": x * y, "/": x / y.where(y != 0), "+": x + y, "-": x - y}[op].round(2)
                clean[new] = pd.Series([None if pd.isna(v) else float(v) for v in value],
                                       index=clean.index, dtype=object)
                result["types"][new] = "number"
                result["profile"] = profile(clean, result["types"])
                result["log"].append((f"Added calculated column '{new}'", f"{a} {op} {b}"))
                return
    sys.exit(f"--calc: could not find two columns in '{rhs}'. Columns are: {', '.join(map(str, clean.columns))}")


# --------------------------------------------------------------------------
# Summaries
# --------------------------------------------------------------------------

def numeric_columns(df, types):
    return [c for c in df.columns if types.get(c) == "number"]


def quick_stats(df, types):
    nums = []
    for c in numeric_columns(df, types):
        s = pd.to_numeric(df[c], errors="coerce").dropna()
        if len(s):
            nums.append({"Column": c, "Count": len(s), "Total": round(s.sum(), 2),
                         "Average": round(s.mean(), 2), "Lowest": s.min(), "Highest": s.max()})
    tops = []
    for c in df.columns:
        if types.get(c) != "text":
            continue
        counts = df[c].dropna().astype(str).value_counts()
        if 1 < len(counts) <= max(25, 0.3 * len(df)) and len(tops) < 3 * 8:
            for value, n in counts.head(8).items():
                tops.append({"Column": c, "Value": value, "Count": int(n), "Share": n / counts.sum()})
    return pd.DataFrame(nums), pd.DataFrame(tops)


def group_summary(df, types, by):
    by_lower = {str(c).lower(): c for c in df.columns}
    if by.lower() not in by_lower:
        sys.exit(f"--group-by: no column called '{by}'. Columns are: {', '.join(map(str, df.columns))}")
    col = by_lower[by.lower()]
    work = df.copy()
    if types.get(col) == "date":
        work[col] = pd.to_datetime(work[col]).dt.to_period("M").astype(str)
    nums = [c for c in numeric_columns(df, types) if c != col]
    for c in nums:
        work[c] = pd.to_numeric(work[c], errors="coerce")
    grouped = work.groupby(col, dropna=False)
    out = grouped.size().rename("Rows").to_frame()
    for c in nums:
        if AVERAGE_HINT.search(str(c)):
            out[f"{c} (average)"] = grouped[c].mean().round(2)
        else:
            out[f"{c} (total)"] = grouped[c].sum().round(2)
    out = out.reset_index()
    sort_col = next((c for c in out.columns if str(c).endswith("(total)")), "Rows" if len(out.columns) > 1 else None)
    if sort_col:
        out = out.sort_values(sort_col, ascending=False)
    return out.reset_index(drop=True), col


# --------------------------------------------------------------------------
# Excel output
# --------------------------------------------------------------------------

def write_clean_workbook(path, result, group_by=None, sort_by=None, extra_log=()):
    clean, types = result["clean"], result["types"]
    if sort_by:
        by_lower = {str(c).lower(): c for c in clean.columns}
        if sort_by.lower() not in by_lower:
            sys.exit(f"--sort-by: no column called '{sort_by}'. Columns are: {', '.join(map(str, clean.columns))}")
        key = by_lower[sort_by.lower()]
        clean = clean.sort_values(key, key=lambda s: s.map(lambda v: (v is None or pd.isna(v), v)
                                                          if not isinstance(v, str) else (False, v.lower())),
                                  kind="stable").reset_index(drop=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Clean Data"
    formats = {}
    for c in clean.columns:
        if types.get(c) == "date":
            formats[c] = "DD/MM/YYYY"
        elif types.get(c) == "number":
            formats[c] = number_format(list(clean[c]))
    write_table(ws, clean, formats=formats)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    autosize(ws)

    if not result["review"].empty:
        autosize(_sheet(wb, "Needs Review", result["review"]))
    if not result["removed"].empty:
        autosize(_sheet(wb, "Removed Rows", result["removed"]))
    autosize(_sheet(wb, "Column Profile", result["profile"]))

    nums, tops = quick_stats(clean, types)
    if not nums.empty or not tops.empty:
        ws = wb.create_sheet("Quick Stats")
        row = 1
        if not nums.empty:
            row = write_table(ws, nums, top=row) + 3
        if not tops.empty:
            write_table(ws, tops, top=row, formats={"Share": "0.0%"})
        autosize(ws)

    if group_by:
        summary, col = group_summary(clean, types, group_by)
        ws = wb.create_sheet("Group Summary")
        last = write_table(ws, summary, formats={c: "#,##0.00" for c in summary.columns[2:]})
        chart_col = next((i + 1 for i, c in enumerate(summary.columns) if str(c).endswith("(total)")), 2)
        if len(summary):
            bar_chart(ws, f"{summary.columns[chart_col - 1]} by {col}", [chart_col], 1, min(last, 26), "H2",
                      str(summary.columns[chart_col - 1]))
        autosize(ws)

    add_log_sheet(wb, result["log"] + list(extra_log), "Cleaning Log")
    save_workbook(wb, path)


def _sheet(wb, name, df):
    ws = wb.create_sheet(name)
    write_table(ws, df)
    return ws


# --------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------

def add_arguments(p):
    p.add_argument("input", help="Messy spreadsheet (.csv or .xlsx)")
    p.add_argument("-o", "--output", help="Output file (default: <input>_clean.xlsx)")
    p.add_argument("--sheet", help="Sheet name (Excel files only; default: the first sheet)")
    p.add_argument("--keep-duplicates", action="store_true", help="Do not remove exact duplicate rows")
    p.add_argument("--drop-missing", default="", help='Remove rows missing these columns, e.g. "Email,Name"')
    p.add_argument("--calc", help='Add a column made from two others, e.g. "Revenue=Unit Price*Qty"')
    p.add_argument("--sort-by", help="Sort the clean data by this column")
    p.add_argument("--group-by", help="Add a summary grouped by this column (dates group by month)")
    p.add_argument("--month-first", action="store_true", help="Read 03/11/2026 as March 11 (US style)")


def run(args):
    df, _, first_row = read_table(args.input, args.sheet)
    result = clean_dataframe(df, first_row=first_row, dedupe=not args.keep_duplicates,
                             drop_missing=args.drop_missing.split(","), day_first=not args.month_first)
    if getattr(args, "calc", None):
        add_calculated_column(result, args.calc)
    output = args.output or f"{Path(args.input).stem}_clean.xlsx"
    write_clean_workbook(output, result, group_by=args.group_by, sort_by=args.sort_by)
    print(f"Cleaned {args.input}:")
    for step, detail in result["log"]:
        print(f"  - {step}: {detail}")
    if not result["review"].empty:
        print(f"{len(result['review'])} value(s) could not be read. See the 'Needs Review' sheet.")
    print(f"Saved to {output}")
    return output
