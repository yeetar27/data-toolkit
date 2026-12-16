"""Finance tool: bank/card statements -> categorised monthly Excel report.

Handles one or many statements, most bank layouts (one signed Amount column,
separate Debit/Credit columns, card statements with positive purchases),
and compares spending to an optional budget.
"""
import csv
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

from . import learn, pdfstatement
from .common import (
    save_workbook,
    HEADER_FILL, HEADER_FONT, RULES_DIR, add_log_sheet, autosize, bar_chart, is_blank,
    norm_header, parse_amount, parse_date, read_raw, tidy_text, to_cell, write_table,
)

# ---------------------------------------------------------------------------
# 1. Finding the right columns
# ---------------------------------------------------------------------------

HEADER_HINTS = {
    "debit": ["debit", "debits", "withdrawal", "withdrawals", "paid out", "money out", "dr"],
    "credit": ["credit", "credits", "deposit", "deposits", "paid in", "money in", "cr"],
    "amount": ["amount", "amt", "transaction amount", "value"],
    "date": ["transaction date", "txn date", "trans date", "posting date", "post date",
             "posted date", "value date", "date"],
    "description": ["transaction description", "description", "transaction details", "details",
                    "narrative", "particulars", "merchant", "payee", "memo", "remarks",
                    "reference"],
}
DETECT_ORDER = ["debit", "credit", "amount", "date", "description"]

INCOME_CATEGORIES = {"Income", "Other Income"}
SKIP_FROM_SPEND = INCOME_CATEGORIES | {"Transfer", "Savings & Investments"}
POSITIVE_ONLY = {"Income", "Refund"}   # these rules only fire on money coming IN
NEGATIVE_ONLY = {"Transfers Out"}      # payments to other people: only fires on money going OUT (counts as spending)


def detect_columns(headers):
    """Return {role: column_index} for the headers we can recognise."""
    normed = [norm_header(h) for h in headers]
    found, used = {}, set()
    for role in DETECT_ORDER:
        for hint in HEADER_HINTS[role]:
            for idx, name in enumerate(normed):
                if idx in used or not name:
                    continue
                short = len(hint) <= 3
                if name == hint or (not short and re.search(rf"\b{re.escape(hint)}\b", name)):
                    found[role] = idx
                    used.add(idx)
                    break
            if role in found:
                break
    return found


def apply_overrides(headers, cols, overrides):
    if not overrides:
        return cols
    cols = dict(cols)
    normed = [norm_header(h) for h in headers]
    for role, wanted in overrides.items():
        target = norm_header(wanted)
        if target in normed:
            cols[role] = normed.index(target)
    return cols


def find_header_row(raw, overrides=None):
    """Banks often put account info above the table. Find the real header row."""
    for i in range(min(40, len(raw))):
        headers = ["" if is_blank(v) else str(v) for v in raw.iloc[i].tolist()]
        cols = apply_overrides(headers, detect_columns(headers), overrides)
        has_money = "amount" in cols or "debit" in cols or "credit" in cols
        if "date" in cols and "description" in cols and has_money:
            return i, cols
    return None, None


def parse_overrides(text):
    if not text:
        return {}
    result = {}
    for part in text.split(","):
        if "=" not in part:
            sys.exit(f'Bad --map entry "{part}". Use e.g. --map "date=Txn Date,amount=Amt"')
        role, name = part.split("=", 1)
        role = role.strip().lower()
        if role not in HEADER_HINTS:
            sys.exit(f"Unknown column role '{role}'. Use: {', '.join(HEADER_HINTS)}")
        result[role] = name.strip()
    return result


# ---------------------------------------------------------------------------
# 2. Loading statements
# ---------------------------------------------------------------------------

def load_statement(path, overrides=None, day_first=True, spend_sign="auto"):
    """Turn one statement file into a tidy table: Date, Description, Amount.

    Amount is signed: money IN is positive, money OUT is negative.
    """
    raw = read_raw(path)
    header_row, cols = find_header_row(raw, overrides)
    if header_row is None:
        sys.exit(
            f"Could not find the Date / Description / Amount columns in {path}.\n"
            'Tell me which columns to use, e.g. --map "date=Txn Date,description=Details,amount=Amt"\n'
            "(or debit=... and credit=... if your bank uses two columns)."
        )
    log = []
    body = raw.iloc[header_row + 1:].reset_index(drop=True)
    name = Path(path).name
    for note in raw.attrs.get("notes", []):
        log.append((f"{name}: PDF", note))
    for warning in raw.attrs.get("warnings", []):
        log.append((f"{name}: PDF WARNING", warning))
        print(f"WARNING ({name}): {warning}")
    log.append((f"{name}: rows below the header", len(body)))
    if header_row > 0:
        log.append((f"{name}: account-info lines skipped above the table", header_row))

    col = lambda role: body.iloc[:, cols[role]] if role in cols else None
    df = pd.DataFrame({
        "Date": col("date").apply(lambda v: parse_date(v, day_first)),
        "Description": col("description").apply(lambda v: "" if is_blank(v) else tidy_text(v)),
    })

    numbers = lambda role: pd.to_numeric(col(role).apply(parse_amount), errors="coerce")   # blank column -> NaN, not None
    if "debit" in cols or "credit" in cols:
        debit = numbers("debit").abs().fillna(0) if "debit" in cols else 0
        credit = numbers("credit").abs().fillna(0) if "credit" in cols else 0
        df["Amount"] = credit - debit
        convention = "separate Debit/Credit columns"
    else:
        df["Amount"] = numbers("amount")
        convention = "single Amount column"

    before = len(df)
    df = df.dropna(subset=["Date", "Amount"])
    df = df[df["Amount"] != 0].reset_index(drop=True)
    log.append((f"{name}: blank, total or footer lines removed", before - len(df)))

    if "amount" in cols and "debit" not in cols and "credit" not in cols:
        negatives, positives = (df["Amount"] < 0).sum(), (df["Amount"] > 0).sum()
        flip = (spend_sign == "positive") or (spend_sign == "auto" and positives > negatives)
        if flip:
            df["Amount"] = -df["Amount"]
            convention += ": purchases were shown as positive numbers, flipped so spending is negative"
        else:
            convention += ": spending is already negative"
    log.append((f"{name}: amount format detected", convention))
    df["Source"] = name
    return df, log


def load_many(paths, overrides=None, day_first=True, spend_sign="auto"):
    """Load one or several statements. Rows that appear in overlapping files are counted once."""
    frames, log = [], []
    for p in paths:
        df, file_log = load_statement(p, overrides, day_first, spend_sign)
        # number repeats within a file, so two real identical purchases survive
        df["_n"] = df.groupby(["Date", "Description", "Amount"]).cumcount()
        frames.append(df)
        log += file_log
    combined = pd.concat(frames, ignore_index=True)
    if len(frames) > 1:
        before = len(combined)
        combined = combined.drop_duplicates(subset=["Date", "Description", "Amount", "_n"])
        log.append(("Overlapping rows across files counted once", before - len(combined)))
    return combined.drop(columns="_n").reset_index(drop=True), log


# ---------------------------------------------------------------------------
# 3. Categorising
# ---------------------------------------------------------------------------

def keyword_pattern(keyword, whole_word=False):
    """Regex for a rule keyword: starts at a word boundary; spaces match any run of spaces.
    A trailing space in the rules file (whole_word) means the keyword must also end at a word boundary."""
    pattern = r"(?<![a-z0-9])" + re.escape(keyword.strip().lower()).replace(r"\ ", r"\s+")
    if whole_word:
        pattern += r"(?![a-z0-9])"
    return pattern


def load_rules(*paths):
    """Load keyword rules from one or more files, in priority order (first file wins)."""
    rules = []
    for path in paths:
        if not path or not Path(path).exists():
            continue
        with open(path, newline="", encoding="utf-8-sig") as f:
            lines = [ln for ln in f if ln.strip() and not ln.lstrip().startswith("#")]
        for row in csv.reader(lines):
            if len(row) < 2 or row[0].strip().lower() == "keyword":
                continue
            raw, category = row[0], row[1].strip()
            direction = row[2].strip().lower() if len(row) > 2 else ""      # optional: "out" or "in"
            if direction not in ("", "in", "out"):
                direction = ""
            keyword = raw.strip().lower()
            if not keyword or not category:
                continue
            rules.append((re.compile(keyword_pattern(keyword, whole_word=raw.endswith(" "))), category, direction))
    return rules


def default_rule_files(extra=None):
    files = []
    for candidate in (extra, Path.cwd() / "my_rules.csv", Path(__file__).resolve().parent.parent / "my_rules.csv"):
        if candidate and Path(candidate).exists() and Path(candidate) not in files:
            files.append(Path(candidate))
    files.append(RULES_DIR / "categories.csv")
    return files


def categorise(description, amount, rules):
    text = description.lower()
    for pattern, category, direction in rules:
        if (category in POSITIVE_ONLY or direction == "in") and amount <= 0:
            continue
        if (category in NEGATIVE_ONLY or direction == "out") and amount >= 0:
            continue
        if pattern.search(text):
            return category
    return "Other Income" if amount > 0 else "Uncategorised"


def enrich(df, rules):
    df = df.copy()
    df["Category"] = [categorise(d, a, rules) for d, a in zip(df["Description"], df["Amount"])]
    df["Month"] = df["Date"].dt.to_period("M").astype(str)
    # Spend = money out (refunds reduce it). Income = money in. Transfers and investing count as neither.
    skip = df["Category"].isin(SKIP_FROM_SPEND)
    df["Spend"] = (-df["Amount"]).where(~skip, 0.0)
    df["Income"] = df["Amount"].where(df["Category"].isin(INCOME_CATEGORIES), 0.0)
    df["Invested"] = (-df["Amount"]).where(df["Category"] == "Savings & Investments", 0.0)
    return df.sort_values(["Date", "Description"]).reset_index(drop=True)


def find_possible_duplicates(df):
    """Same date + description + amount more than once. Flagged only: it may be legitimate."""
    return int(df.duplicated(subset=["Date", "Description", "Amount"], keep="first").sum())


# ---------------------------------------------------------------------------
# 4. Summaries
# ---------------------------------------------------------------------------

def summarise(df):
    monthly = df.groupby("Month").agg(Income=("Income", "sum"), Spending=("Spend", "sum")).reset_index()
    monthly["Net"] = monthly["Income"] - monthly["Spending"]
    monthly["Savings Rate"] = (monthly["Net"] / monthly["Income"]).where(monthly["Income"] > 0)
    monthly = monthly.round(2)

    spend = df[df["Spend"] != 0]
    by_cat = spend.groupby("Category").agg(Total=("Spend", "sum"), Transactions=("Spend", "size"))
    by_cat = by_cat.sort_values("Total", ascending=False).reset_index()
    total_spend = by_cat["Total"].sum()
    by_cat["Share of Spending"] = by_cat["Total"] / total_spend if total_spend else 0
    by_cat["Total"] = by_cat["Total"].round(2)

    if spend.empty:
        pivot = pd.DataFrame({"Category": [], "Total": []})
    else:
        pivot = spend.pivot_table(index="Category", columns="Month", values="Spend",
                                  aggfunc="sum", fill_value=0.0)
        pivot["Total"] = pivot.sum(axis=1)
        pivot = pivot.sort_values("Total", ascending=False).round(2).reset_index()

    top = df[df["Spend"] > 0].nlargest(15, "Spend")[["Date", "Description", "Category", "Spend"]]
    top = top.rename(columns={"Spend": "Amount"})

    unc = learn.group_uncategorised(df)
    return monthly, by_cat, pivot, top, unc


def load_budget(path):
    """budget.csv: category,monthly_budget"""
    rows = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.reader(ln for ln in f if ln.strip() and not ln.lstrip().startswith("#")):
            if len(row) < 2 or row[0].strip().lower() in ("category", ""):
                continue
            amount = parse_amount(row[1])
            if amount is not None:
                rows.append((row[0].strip(), amount))
    if not rows:
        sys.exit(f"No budget lines found in {path}. Use lines like: Food & Dining,400")
    return dict(rows)


def budget_vs_actual(df, budget):
    months = max(df["Month"].nunique(), 1)
    actual = df.groupby("Category")["Spend"].sum()
    cats = list(dict.fromkeys(list(budget) + [c for c in actual.index if actual[c] != 0]))
    rows = []
    for cat in cats:
        monthly = budget.get(cat)
        period_budget = monthly * months if monthly is not None else None
        spent = round(float(actual.get(cat, 0.0)), 2)
        if period_budget is None:
            status, diff, used = "No budget set", None, None
        else:
            diff = round(period_budget - spent, 2)
            used = spent / period_budget if period_budget else None
            status = "OVER budget" if diff < 0 else ("Close to limit" if used and used >= 0.9 else "Within budget")
        rows.append({"Category": cat, "Monthly Budget": monthly, "Budget for Period": period_budget,
                     "Actual Spending": spent, "Remaining": diff, "Used": used, "Status": status})
    out = pd.DataFrame(rows)
    order = {"OVER budget": 0, "Close to limit": 1, "Within budget": 2, "No budget set": 3}
    return out.sort_values("Status", key=lambda s: s.map(order), kind="stable").reset_index(drop=True), months


# ---------------------------------------------------------------------------
# 5. Excel report
# ---------------------------------------------------------------------------

def build_report(df, log, path, currency, rules_files, possible_dupes, budget=None):
    monthly, by_cat, pivot, top, unc = summarise(df)
    money = f'"{currency}"#,##0.00' if currency else "#,##0.00"
    wb = Workbook()

    ws = wb.active
    ws.title = "Summary"
    income, spending, invested = df["Income"].sum(), df["Spend"].sum(), df["Invested"].sum()
    months = max(len(monthly), 1)
    unc_share = (df.loc[df["Category"] == "Uncategorised", "Spend"].sum() / spending) if spending else 0
    metrics = [
        ("Period", f"{df['Date'].min():%d %b %Y} to {df['Date'].max():%d %b %Y}", None),
        ("Total income", income, money),
        ("Total spending", spending, money),
        ("Net savings (income minus spending)", income - spending, money),
        ("Savings rate", (income - spending) / income if income > 0 else None, "0.0%"),
        ("Moved into savings / investments", invested, money),
        ("Average monthly spending", spending / months, money),
        ("Transactions analysed", len(df), "#,##0"),
        ("Spending still uncategorised", unc_share, "0.0%"),
    ]
    ws.cell(row=1, column=1, value="Metric")
    ws.cell(row=1, column=2, value="Value")
    for c in (1, 2):
        ws.cell(row=1, column=c).fill, ws.cell(row=1, column=c).font = HEADER_FILL, HEADER_FONT
    for i, (name, value, fmt) in enumerate(metrics, start=2):
        ws.cell(row=i, column=1, value=name)
        cell = ws.cell(row=i, column=2, value=to_cell(value))
        cell.alignment = Alignment(horizontal="right")
        if fmt:
            cell.number_format = fmt
    start = len(metrics) + 4
    ws.cell(row=start - 1, column=1, value="Month by month").font = Font(bold=True, size=12)
    last = write_table(ws, monthly, top=start, formats={
        "Income": money, "Spending": money, "Net": money, "Savings Rate": "0.0%"})
    bar_chart(ws, "Income vs Spending", [2, 3], start, last, "H2", f"Amount ({currency or 'currency'})")
    autosize(ws)

    ws = wb.create_sheet("By Category")
    last = write_table(ws, by_cat, formats={"Total": money, "Share of Spending": "0.0%"})
    if len(by_cat):
        bar_chart(ws, "Spending by Category", [2], 1, last, "G2", f"Amount ({currency or 'currency'})")
    autosize(ws)

    if budget:
        bva, nmonths = budget_vs_actual(df, budget)
        ws = wb.create_sheet("Budget vs Actual")
        last = write_table(ws, bva, formats={
            "Monthly Budget": money, "Budget for Period": money, "Actual Spending": money,
            "Remaining": money, "Used": "0%"})
        ws.cell(row=last + 2, column=1,
                value=f"Budget for Period = monthly budget x {nmonths} month(s) covered by this report.")
        bar_chart(ws, "Budget vs Actual", [3, 4], 1, last, "J2", f"Amount ({currency or 'currency'})")
        autosize(ws)

    ws = wb.create_sheet("Category by Month")
    write_table(ws, pivot, formats={c: money for c in pivot.columns if c != "Category"})
    ws.freeze_panes = "B2"
    autosize(ws)

    ws = wb.create_sheet("Top Expenses")
    write_table(ws, top, formats={"Amount": money, "Date": "DD/MM/YYYY"})
    autosize(ws)

    ws = wb.create_sheet("Uncategorised")
    unc = unc.assign(**{learn.CATEGORY_HEADER: None})
    write_table(ws, unc, formats={"Total": money})
    autosize(ws)
    category_col = list(unc.columns).index(learn.CATEGORY_HEADER) + 1
    ws.column_dimensions[ws.cell(1, category_col).column_letter].width = 24
    if len(unc):
        add_category_picker(wb, ws, category_col, len(unc) + 1, rules_files)

    ws = wb.create_sheet("Transactions")
    cols = ["Date", "Description", "Category", "Amount"] + (["Source"] if df["Source"].nunique() > 1 else [])
    write_table(ws, df[cols], formats={"Amount": money, "Date": "DD/MM/YYYY"})
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    autosize(ws)

    log = list(log) + [
        ("Possible duplicate transactions (kept, not removed)", possible_dupes),
        ("Transactions in report", len(df)),
        ("Rule files used (first match wins)", ", ".join(Path(p).name for p in rules_files)),
    ]
    add_log_sheet(wb, log, "Notes", extra_lines=[
        "How to read this report:",
        "- Spending = money out. Refunds reduce spending. Income = money in categorised as Income.",
        "- 'Transfer' (moving money between your own accounts, wallet top-ups) and "
        "'Savings & Investments' are excluded from spending.",
        "- 'Transfers Out' (PayNow payments to other people) ARE counted as spending. If one of them was really "
        "a move between your own accounts, add a line like  to: your name,Transfer  to my_rules.csv.",
        "- 'Uncategorised' sheet lists merchants no rule matched. Type a category in its 'Your category' column "
        "and save the file: the watcher saves a rule in my_rules.csv, so that merchant is labelled from now on. "
        "(Type +Name to create a new category. No watcher? Run: python toolkit.py learn <this report>.)",
        "- Possible duplicates are flagged only: two identical purchases on one day can be genuine.",
    ])
    save_workbook(wb, path)


def add_category_picker(wb, ws, column, last_row, rules_files):
    """Yellow 'Your category' cells with a drop-down of the known categories (typing anything else is allowed)."""
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    categories = sorted(c for c in learn.known_categories(rules_files).values() if c not in POSITIVE_ONLY)
    lists = wb.create_sheet("Lists")
    for i, name in enumerate(categories, 1):
        lists.cell(i, 1, name)
    lists.sheet_state = "hidden"
    letter = ws.cell(1, column).column_letter
    validation = DataValidation(type="list", formula1=f"=Lists!$A$1:$A${max(len(categories), 1)}", allow_blank=True,
                                showErrorMessage=False, showInputMessage=True,
                                promptTitle="Your category", prompt="Pick a category, or type +Name to create a new one.")
    ws.add_data_validation(validation)
    validation.add(f"{letter}2:{letter}{last_row}")
    fill = PatternFill("solid", fgColor="FFF2CC")
    for row in range(2, last_row + 1):
        ws.cell(row, column).fill = fill
    hint = ws.cell(1, column + 2, "How to use: type a category in the yellow cells, then save this file. "
                   "The Keyword column is the part of the description that identifies the merchant (you can edit it).")
    hint.font = Font(italic=True)


# ---------------------------------------------------------------------------
# 6. Command line
# ---------------------------------------------------------------------------

def add_arguments(p):
    p.add_argument("inputs", nargs="+", help="One or more statement files (.csv or .xlsx)")
    p.add_argument("-o", "--output", help="Report file name (default: <first input>_report.xlsx)")
    p.add_argument("--rules", help="Extra rules file, checked before the built-in categories.csv")
    p.add_argument("--budget", help='Budget file with lines like "Food & Dining,400" (monthly amounts)')
    p.add_argument("--currency", default="S$", help='Currency symbol in the report (default "S$")')
    p.add_argument("--month", help="Only report on one month, e.g. 2026-11")
    p.add_argument("--map", help='Override columns, e.g. "date=Txn Date,description=Details,amount=Amt"')
    p.add_argument("--month-first", action="store_true", help="Read 03/11/2026 as March 11 (US style)")
    p.add_argument("--spend-sign", choices=["auto", "negative", "positive"], default="auto",
                   help="Are purchases shown as negative or positive numbers? (default: auto-detect)")
    p.add_argument("--year", type=int, help="For PDFs whose dates have no year (e.g. 03 NOV): the statement year")


def run(args):
    for f in args.inputs:
        if not Path(f).exists():
            sys.exit(f"File not found: {f}")
    pdfstatement.OPTIONS["year"] = getattr(args, "year", None)
    rule_files = default_rule_files(args.rules)
    df, log = load_many(args.inputs, parse_overrides(args.map),
                        day_first=not args.month_first, spend_sign=args.spend_sign)
    if args.month:
        df = df[df["Date"].dt.strftime("%Y-%m") == args.month]
        if df.empty:
            sys.exit(f"No transactions found for {args.month}.")
    if df.empty:
        sys.exit("No valid transactions found. Check the file format or use --map.")

    possible_dupes = find_possible_duplicates(df)
    df = enrich(df, load_rules(*rule_files))
    budget = load_budget(args.budget) if args.budget else None
    output = args.output or f"{Path(args.inputs[0]).stem}_report.xlsx"
    build_report(df, log, output, args.currency, rule_files, possible_dupes, budget)

    income, spending, cur = df["Income"].sum(), df["Spend"].sum(), args.currency
    print(f"Read {len(df)} transactions ({df['Date'].min():%d %b %Y} to {df['Date'].max():%d %b %Y})")
    for step, detail in log:
        print(f"  - {step}: {detail}")
    def show(x):
        return f"-{cur}{abs(x):,.2f}" if x < 0 else f"{cur}{x:,.2f}"
    print(f"Income:   {show(income)}")
    print(f"Spending: {show(spending)}")
    print(f"Net:      {show(income - spending)}")
    if budget:
        bva, _ = budget_vs_actual(df, budget)
        over = bva[bva["Status"] == "OVER budget"]["Category"].tolist()
        print("Over budget: " + (", ".join(over) if over else "nothing, nice"))
    unc = (df["Category"] == "Uncategorised").sum()
    if unc:
        print(f"{unc} transactions are Uncategorised. In the 'Uncategorised' sheet, type a category next to each merchant and save the file.")
    if possible_dupes:
        print(f"{possible_dupes} possible duplicate(s) flagged in the Notes sheet (not removed).")
    print(f"Report saved to {output}")
    return output
