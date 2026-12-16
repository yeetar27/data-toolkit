"""Merge tool: combine many CSV/Excel files (e.g. one per month or branch) into one table.

Columns are matched by name, ignoring capitalisation, spaces and underscores, so
'Unit Price', 'unit_price' and 'UNIT PRICE' end up in one column.
"""
import glob
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

from .clean import clean_dataframe, write_clean_workbook
from .common import add_log_sheet, save_workbook, autosize, is_blank, norm_header, read_table, tidy_text, write_table

SUPPORTED = (".csv", ".xlsx", ".xlsm", ".xls")


def collect_files(inputs, folder=None):
    files = []
    for item in inputs:
        matches = glob.glob(item)           # lets you use patterns like sales_*.csv
        files += matches if matches else [item]
    if folder:
        files += sorted(str(p) for p in Path(folder).iterdir()
                        if p.suffix.lower() in SUPPORTED and not p.name.startswith(("~$", ".")))
    seen, unique = set(), []
    for f in files:
        key = str(Path(f).resolve())
        if key not in seen:
            seen.add(key)
            unique.append(f)
    return unique


def merge_tables(files, sheet=None):
    """Return (merged DataFrame, file summary, column map, log)."""
    frames, summary, canonical, presence = [], [], {}, {}
    for f in files:
        if not Path(f).exists():
            sys.exit(f"File not found: {f}")
        df, _, _ = read_table(f, sheet)
        df = df.map(lambda v: None if is_blank(v) else (tidy_text(v) if isinstance(v, str) else v))
        df = df.dropna(how="all")
        rename = {}
        for c in df.columns:
            key = norm_header(c)
            canonical.setdefault(key, c)    # the first spelling we meet becomes the column name
            rename[c] = canonical[key]
            presence.setdefault(key, set()).add(Path(f).name)
        df = df.rename(columns=rename)
        df = df.loc[:, ~df.columns.duplicated()]
        df.insert(0, "Source File", Path(f).name)
        frames.append(df)
        summary.append({"File": Path(f).name, "Rows": len(df), "Columns": len(df.columns) - 1})

    merged = pd.concat(frames, ignore_index=True)
    names = [Path(f).name for f in files]
    colmap = pd.DataFrame(
        [{"Column": canonical[k], **{n: ("yes" if n in presence[k] else "MISSING") for n in names}}
         for k in canonical])
    partial = [canonical[k] for k in canonical if len(presence[k]) < len(files)]
    log = [("Files merged", len(files)), ("Total rows", len(merged)), ("Columns in merged table", len(canonical))]
    if partial:
        log.append(("Columns missing from some files (left blank there)", ", ".join(partial)))
    return merged, pd.DataFrame(summary), colmap, log


def add_arguments(p):
    p.add_argument("inputs", nargs="*", help="Files to merge (patterns like sales_*.csv work)")
    p.add_argument("--folder", help="Merge every CSV/Excel file in this folder")
    p.add_argument("-o", "--output", default="merged.xlsx", help="Output file (default: merged.xlsx)")
    p.add_argument("--sheet", help="Sheet name to read from Excel files (default: first sheet)")
    p.add_argument("--clean", action="store_true",
                   help="Also run the cleaner on the merged table (fix dates, numbers, case, duplicates)")
    p.add_argument("--group-by", help="With --clean: add a summary grouped by this column")


def run(args):
    files = collect_files(args.inputs, args.folder)
    if len(files) < 2:
        sys.exit("Give me at least two files to merge, e.g. merge jan.csv feb.csv  or  merge --folder monthly/")
    merged, files_df, colmap, log = merge_tables(files, args.sheet)

    if args.clean:
        result = clean_dataframe(merged, first_row=2, dedupe=True)
        write_clean_workbook(args.output, result, group_by=args.group_by,
                             extra_log=[("(merge) " + a, b) for a, b in log])
        # put the merge details in the same workbook
        from openpyxl import load_workbook
        wb = load_workbook(args.output)
        for name, df in (("Files Merged", files_df), ("Column Match", colmap)):
            ws = wb.create_sheet(name)
            write_table(ws, df)
            autosize(ws)
        save_workbook(wb, args.output)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Merged"
        write_table(ws, merged)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        autosize(ws)
        for name, df in (("Files Merged", files_df), ("Column Match", colmap)):
            ws = wb.create_sheet(name)
            write_table(ws, df)
            autosize(ws)
        add_log_sheet(wb, log, "Log")
        save_workbook(wb, args.output)

    print(f"Merged {len(files)} files into {len(merged)} rows:")
    for step, detail in log:
        print(f"  - {step}: {detail}")
    print(f"Saved to {args.output}")
    return args.output
