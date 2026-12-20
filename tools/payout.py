"""payout: check marketplace payouts (Shopee, Lazada, TikTok Shop) against what reached your bank.

    python toolkit.py payout shopee_income.xlsx --bank statement.pdf

Marketplaces pay you one lump sum that has already had commission, service and transaction fees,
vouchers, shipping and refunds taken out. This tool:
  1. reads the settlement export you download from Seller Centre (one row per order, or one row per fee line),
  2. breaks every order into sales, fees, discounts, shipping and refunds,
  3. checks that each order's payout adds up, and flags negative payouts and unusually high fees,
  4. matches every payout to a deposit in your bank statement (also when several days were paid as one deposit),
     and lists payouts that never arrived and marketplace deposits with no settlement record.

Export layouts change. If a file is not recognised, the message says which columns were missing.
"""
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from . import finance
from .common import (add_log_sheet, autosize, is_blank, norm_header, parse_amount, parse_date, read_raw,
                     save_workbook, tidy_text, write_table)

ORDER_HINTS = ["order id", "order no", "order number", "order sn", "order adjustment id", "order ref", "order"]
NET_HINTS = ["total released amount", "released amount", "escrow amount", "total settlement amount",
             "settlement amount", "payout amount", "net payout", "total payout", "amount released", "net amount"]
DATE_HINTS = ["payout completed date", "payout date", "release date", "released date", "order settled time",
              "settled time", "settlement date", "settlement time", "payout time", "transaction date", "date"]
PAYOUT_ID_HINTS = ["payout id", "statement id", "statement number", "statement no", "settlement id", "payment id",
                   "statement"]
GROSS_HINTS = ["original product price", "product price", "item price", "total revenue", "gross sales",
               "order amount", "sales amount", "subtotal"]
FEE_NAME_HINTS = ["fee name", "fee type", "transaction type", "fee description", "type"]
LINE_AMOUNT_HINTS = ["amount", "value", "amount include vat", "amount incl gst"]

# Words that make a numeric column part of the payout breakdown (anything else, like Quantity, is ignored).
COMPONENT_WORDS = ("fee", "commission", "charge", "voucher", "discount", "rebate", "coin", "refund", "return",
                   "shipping", "delivery", "subsidy", "adjustment", "tax", "gst", "levy", "cost", "compensation")
PLATFORMS = {"Shopee": r"shopee", "Lazada": r"lazada", "TikTok Shop": r"tik ?tok|bytedance"}
MARKETPLACE_DEPOSIT = re.compile(r"shopee|lazada|tik ?tok|bytedance|zalora|qoo10|carousell|marketplace", re.I)
CARD_TRANSACTION = re.compile(r"card transaction|debit card|credit card|\bvisa\b|mastercard|\bnets\b|"
                              r"\d{4}[- ]?\d{4}[- ]?\d{4}[- ]?\d{4}|x{4}", re.I)
GROUPS = ["Fees", "Discounts & vouchers", "Shipping", "Refunds", "Other"]
DEDUCTIONS = {"Fees", "Discounts & vouchers", "Refunds"}         # always money taken off your payout


def _find(normed, hints, used=()):
    """Index of the first column matching a hint (exact, or the hint as whole words for long hints)."""
    for hint in hints:
        for i, name in enumerate(normed):
            if i in used or not name:
                continue
            if name == hint or (len(hint) > 5 and re.search(rf"\b{re.escape(hint)}\b", name)):
                return i
    return None


def component_group(name):
    """Which part of the payout a column or fee line belongs to."""
    n = name.lower()
    if re.search(r"refund|return|reversal|chargeback", n):
        return "Refunds"
    if re.search(r"voucher|discount|rebate|coin|promo", n):
        return "Discounts & vouchers"
    if re.search(r"shipping|delivery|logistic|subsidy", n):
        return "Shipping"
    if re.search(r"fee|commission|charge|cost|tax|gst|levy|vat", n):
        return "Fees"
    return "Other"


def detect_layout(raw):
    """Find the header row. Returns (row, layout, columns) or (None, None, None).

    layout 'orders': one row per order with a payout column.  layout 'lines': one row per fee/credit line."""
    for i in range(min(40, len(raw))):
        headers = ["" if is_blank(v) else str(v) for v in raw.iloc[i].tolist()]
        normed = [norm_header(h) for h in headers]
        order = _find(normed, ORDER_HINTS)
        if order is None:
            continue
        used = {order}
        net = _find(normed, NET_HINTS, used)
        if net is not None:
            used.add(net)
            cols = {"order": order, "net": net}
            for role, hints in (("payout_id", PAYOUT_ID_HINTS), ("date", DATE_HINTS), ("gross", GROSS_HINTS)):
                idx = _find(normed, hints, used)
                if idx is not None:
                    cols[role] = idx
                    used.add(idx)
            cols["components"] = [j for j, name in enumerate(normed)
                                  if j not in used and name and any(w in name for w in COMPONENT_WORDS)]
            return i, "orders", cols
        fee = _find(normed, FEE_NAME_HINTS, used)
        amount = _find(normed, LINE_AMOUNT_HINTS, used | ({fee} if fee is not None else set()))
        if fee is not None and amount is not None:
            used |= {fee, amount}
            cols = {"order": order, "fee": fee, "amount": amount}
            for role, hints in (("payout_id", PAYOUT_ID_HINTS), ("date", DATE_HINTS)):
                idx = _find(normed, hints, used)
                if idx is not None:
                    cols[role] = idx
                    used.add(idx)
            return i, "lines", cols
    return None, None, None


def looks_like_settlement(raw):
    return detect_layout(raw)[0] is not None


def guess_platform(path, raw):
    text = Path(path).name.lower() + " " + " ".join(
        str(v) for v in raw.head(12).values.ravel().tolist() if not is_blank(v)).lower()
    for platform, pattern in PLATFORMS.items():
        if re.search(pattern, text):
            return platform
    return "Marketplace"


def _num(value):
    n = parse_amount(value)
    return None if n is None else float(n)


def load_settlement(path, day_first=True):
    """Read one settlement export into a per-order table. Returns (orders DataFrame, fee totals dict, log)."""
    raw = read_raw(path)
    header_row, layout, cols = detect_layout(raw)
    name = Path(path).name
    if header_row is None:
        sys.exit(f"{name} does not look like a marketplace settlement export. I need an Order ID column and either a "
                 "payout column (for example 'Total Released Amount' or 'Total settlement amount') or one row per fee "
                 "with 'Fee Name' and 'Amount'. Download the income / settlement report from Seller Centre.")
    headers = ["" if is_blank(v) else tidy_text(v) for v in raw.iloc[header_row].tolist()]
    body = raw.iloc[header_row + 1:].reset_index(drop=True)
    platform = guess_platform(path, raw)
    log = [(f"{name}: platform", platform), (f"{name}: layout", "one row per order" if layout == "orders"
                                                else "one row per fee line")]
    fee_totals = {}
    get = lambda row, role: row[cols[role]] if role in cols else None
    records = []
    if layout == "orders":
        comp_names = {j: headers[j] for j in cols["components"]}
        log.append((f"{name}: payout column", headers[cols["net"]]))
        log.append((f"{name}: breakdown columns", ", ".join(comp_names.values()) or "none found"))
        for raw_row in body.itertuples(index=False):
            row = list(raw_row)
            order = get(row, "order")
            if is_blank(order):
                continue
            order = tidy_text(order)
            if re.match(r"(sub)?total", order, re.I):
                continue
            parts = {g: 0.0 for g in GROUPS}
            computed = _num(get(row, "gross")) if "gross" in cols else None
            for j, label in comp_names.items():
                value = _num(row[j])
                if value is None:
                    continue
                group = component_group(label)
                signed = -abs(value) if group in DEDUCTIONS else value
                parts[group] += signed
                fee_totals[label] = fee_totals.get(label, 0.0) + signed
                if computed is not None:
                    computed += signed
            records.append({
                "Platform": platform, "Order": order,
                "Payout date": parse_date(get(row, "date"), day_first) if "date" in cols else pd.NaT,
                "Payout ID": "" if is_blank(get(row, "payout_id")) else tidy_text(get(row, "payout_id")),
                "Gross sales": _num(get(row, "gross")) if "gross" in cols else None,
                **parts,
                "Net payout": _num(get(row, "net")),
                "_computed": computed,
                "_signature": tuple("" if is_blank(v) else str(v) for v in row),
            })
    else:
        lines = []
        for raw_row in body.itertuples(index=False):
            row = list(raw_row)
            order, fee, amount = get(row, "order"), get(row, "fee"), _num(get(row, "amount"))
            if is_blank(order) or amount is None:
                continue
            lines.append((tidy_text(order), "" if is_blank(fee) else tidy_text(fee), amount,
                          parse_date(get(row, "date"), day_first) if "date" in cols else pd.NaT,
                          "" if is_blank(get(row, "payout_id")) else tidy_text(get(row, "payout_id"))))
        by_order = {}
        for order, fee, amount, when, payout_id in lines:
            entry = by_order.setdefault(order, {"Platform": platform, "Order": order, "Payout date": pd.NaT,
                                                "Payout ID": "", "Gross sales": 0.0, **{g: 0.0 for g in GROUPS},
                                                "Net payout": 0.0, "_computed": None, "_signature": None})
            is_sale = re.search(r"item price|product price|sales|revenue|order amount", fee, re.I) and \
                not re.search(r"refund|return|reversal", fee, re.I)
            if is_sale:
                entry["Gross sales"] += amount
            else:
                group = component_group(fee)
                entry[group] += amount
                fee_totals[fee or "(no name)"] = fee_totals.get(fee or "(no name)", 0.0) + amount
            entry["Net payout"] += amount
            if not pd.isna(when) and (pd.isna(entry["Payout date"]) or when > entry["Payout date"]):
                entry["Payout date"] = when
            if payout_id and not entry["Payout ID"]:
                entry["Payout ID"] = payout_id
        records = list(by_order.values())
        log.append((f"{name}: fee lines read", len(lines)))
    orders = pd.DataFrame(records)
    if orders.empty:
        sys.exit(f"{name}: found the columns but no orders under them.")
    log.append((f"{name}: orders read", len(orders)))
    orders["Source"] = name
    return orders, fee_totals, log


def check_orders(orders, high_fee=0.25):
    """Add a Flags column. Returns (orders, note about the payout formula)."""
    orders = orders.copy()
    flags = [[] for _ in range(len(orders))]
    wide = orders["_signature"].notna().any() if "_signature" in orders else False
    note = ("Payout check not possible: this export has no sales / product price column." if wide else
            "Payouts are the sum of their fee lines, so each order adds up by definition.")
    comparable = orders[orders["_computed"].notna() & orders["Net payout"].notna()]
    if len(comparable):
        diff = (comparable["Net payout"] - comparable["_computed"]).round(2)
        agree = (diff.abs() <= 0.01).mean()
        if agree >= 0.7:
            note = (f"Payout check: {agree:.0%} of orders add up exactly (sales minus fees, vouchers and refunds, "
                    "plus shipping). The rest are flagged below.")
            for idx, d in diff.items():
                if abs(d) > 0.01:
                    word = "less" if d < 0 else "more"
                    flags[orders.index.get_loc(idx)].append(
                        f"Paid S${abs(d):,.2f} {word} than its sales and fees add up to")
        else:
            note = ("Payout check skipped: this export's columns do not add up to the payout in a consistent way, "
                    "so I did not flag individual orders (fees and bank deposits are still checked).")
    for i, row in enumerate(orders.itertuples(index=False)):
        net, gross = row[orders.columns.get_loc("Net payout")], row[orders.columns.get_loc("Gross sales")]
        fees = -row[orders.columns.get_loc("Fees")]
        if net is None or pd.isna(net):
            flags[i].append("No payout amount on this line")
        elif net < 0:
            flags[i].append("Negative payout (a refund or clawback was taken from you)")
        if gross and not pd.isna(gross) and gross > 0 and fees / gross > high_fee:
            flags[i].append(f"Fees are {fees / gross:.0%} of the sale")
    if "_signature" in orders and orders["_signature"].notna().any():
        dupes = orders["_signature"].duplicated(keep=False) & orders["_signature"].notna()
        for i in [orders.index.get_loc(x) for x in orders.index[dupes]]:
            flags[i].append("The same line appears twice (possible double count)")
    orders["Fee rate"] = [(-f / g) if g and not pd.isna(g) and g > 0 else None
                          for f, g in zip(orders["Fees"], orders["Gross sales"])]
    orders["Flags"] = ["; ".join(f) for f in flags]
    return orders, note


def payout_groups(orders):
    """One row per payout (by Payout ID if the export has one, otherwise by payout date)."""
    df = orders.dropna(subset=["Net payout"]).copy()
    df["Key"] = [pid if pid else (d.strftime("%d %b %Y") if not pd.isna(d) else "(no date)")
                 for pid, d in zip(df["Payout ID"], df["Payout date"])]
    groups = (df.groupby(["Platform", "Key"], sort=False)
              .agg(Date=("Payout date", "max"), Orders=("Order", "size"), Amount=("Net payout", "sum"))
              .reset_index())
    groups["Amount"] = groups["Amount"].round(2)
    return groups.sort_values(["Date", "Platform"], na_position="last").reset_index(drop=True)


def bank_deposits(paths):
    """Money coming in, from one or more bank statements."""
    if not paths:
        return None, []
    df, log = finance.load_many([str(p) for p in paths])
    dep = df[df["Amount"] > 0][["Date", "Description", "Amount", "Source"]].reset_index(drop=True)
    return dep, log


def _platform_of(description):
    for platform, pattern in PLATFORMS.items():
        if re.search(pattern, str(description), re.I):
            return platform
    return None


def match_deposits(groups, deposits, window=7, combine_days=14):
    """Match payouts to bank deposits. Returns (groups with Status columns, unmatched marketplace deposits)."""
    groups = groups.copy()
    for col in ("Bank date", "Bank amount", "Bank description"):
        groups[col] = None
    groups["Status"] = ""
    if deposits is None:
        groups["Status"] = "No bank statement given"
        return groups, pd.DataFrame(columns=["Date", "Description", "Amount", "Source"])
    used = set()
    nothing = groups["Amount"] <= 0                       # a refund taken back: no deposit is ever made for it
    groups.loc[nothing, "Status"] = "Nothing to deposit (money taken back, not paid out)"

    def allowed(dep_row, platform):
        named = _platform_of(dep_row["Description"])
        return named is None or named == platform or platform == "Marketplace"

    def take(gi, di, status):
        d = deposits.loc[di]
        groups.loc[gi, ["Bank date", "Bank amount", "Bank description", "Status"]] = \
            [d["Date"], d["Amount"], d["Description"], status]

    # 1. one payout = one deposit
    for gi, g in groups.iterrows():
        if pd.isna(g["Date"]) or g["Status"]:
            continue
        best = None
        for di, d in deposits.iterrows():
            if di in used or not allowed(d, g["Platform"]) or abs(d["Amount"] - g["Amount"]) > 0.01:
                continue
            gap = (d["Date"] - g["Date"]).days
            if -1 <= gap <= window and (best is None or gap < best[0]):
                best = (gap, di)
        if best:
            used.add(best[1])
            take(gi, best[1], "Matched")
    # 2. several payouts paid out together as one deposit (for example a weekly withdrawal)
    for di, d in deposits.sort_values("Date").iterrows():
        if di in used:
            continue
        pool = groups[(groups["Status"] == "") & groups["Date"].notna()]
        pool = pool[pool["Platform"].map(lambda p: allowed(d, p)).astype(bool)] if len(pool) else pool
        pool = pool[(pool["Date"] <= d["Date"] + pd.Timedelta(days=1)) &
                    (pool["Date"] >= d["Date"] - pd.Timedelta(days=combine_days))].sort_values("Date")
        idx = list(pool.index)
        found = None
        for end in range(len(idx) - 1, -1, -1):
            total = 0.0
            for start in range(end, -1, -1):
                total += groups.loc[idx[start], "Amount"]
                if end - start >= 1 and abs(total - d["Amount"]) <= 0.01:
                    found = idx[start:end + 1]
                    break
            if found:
                break
        if found:
            used.add(di)
            for gi in found:
                take(gi, di, f"Matched (paid together with {len(found) - 1} other payout(s) in one deposit)")
    # 3. what is left: say how close the nearest deposit was
    for gi, g in groups.iterrows():
        if g["Status"]:
            continue
        near = None
        if not pd.isna(g["Date"]):
            for di, d in deposits.iterrows():
                if di in used or not allowed(d, g["Platform"]):
                    continue
                gap = (d["Date"] - g["Date"]).days
                if -1 <= gap <= window and abs(d["Amount"] - g["Amount"]) <= max(0.1 * abs(g["Amount"]), 1):
                    if near is None or abs(d["Amount"] - g["Amount"]) < abs(near[1]["Amount"] - g["Amount"]):
                        near = (di, d)
        if near:
            diff = near[1]["Amount"] - g["Amount"]
            groups.loc[gi, ["Bank date", "Bank amount", "Bank description"]] = \
                [near[1]["Date"], near[1]["Amount"], near[1]["Description"]]
            groups.loc[gi, "Status"] = (f"Deposit is S${abs(diff):,.2f} {'short' if diff < 0 else 'over'} "
                                        f"(closest deposit on {near[1]['Date']:%d %b})")
            used.add(near[0])
        else:
            groups.loc[gi, "Status"] = "NOT FOUND in the bank statement"
    platforms = set(groups["Platform"])

    def ours(description):
        """A marketplace deposit for a platform in THIS export (other platforms have their own reports).
        Card refunds from a shop are not payouts: sellers are paid by bank transfer, never through a card."""
        if CARD_TRANSACTION.search(str(description)):
            return False
        named = _platform_of(description)
        if named is not None:
            return named in platforms
        return bool(MARKETPLACE_DEPOSIT.search(str(description))) and "Marketplace" in platforms

    extra = deposits[[di not in used and ours(d) for di, d in zip(deposits.index, deposits["Description"])]]
    if len(groups) and groups["Date"].notna().any():
        start, end = groups["Date"].min() - pd.Timedelta(days=1), groups["Date"].max() + pd.Timedelta(days=window)
        extra = extra[(extra["Date"] >= start) & (extra["Date"] <= end)]
    return groups, extra.reset_index(drop=True)


# --------------------------------------------------------------------------
# Report
# --------------------------------------------------------------------------

def is_ok(status):
    return str(status).startswith(("Matched", "Nothing to deposit"))


def build_report(orders, groups, extra, fee_totals, log, note, path, has_bank):
    money = '"S$"#,##0.00;[Red]-"S$"#,##0.00'
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    gross = orders["Gross sales"].fillna(0).sum()
    totals = {g: orders[g].sum() for g in GROUPS}
    net = orders["Net payout"].fillna(0).sum()
    flagged = orders[orders["Flags"] != ""]
    platforms = ", ".join(sorted(orders["Platform"].unique()))
    dates = orders["Payout date"].dropna()
    ws["A1"] = f"Marketplace payout check: {platforms}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"Payouts from {dates.min():%d %b %Y} to {dates.max():%d %b %Y}" if len(dates) else "")
    rows = [("Orders", len(orders), None), ("Gross sales", gross, money)]
    for g in GROUPS:
        if abs(totals[g]) > 0.005:
            rows.append((g, totals[g], money))
    rows.append(("Net paid to you", net, money))
    if gross > 0:
        rows.append(("Fees as % of sales", -totals["Fees"] / gross, "0.0%"))
        rows.append(("Everything taken off as % of sales", (gross - net) / gross, "0.0%"))
    rows.append(("", None, None))
    if has_bank:
        ok = groups["Status"].map(is_ok)
        rows += [("Payouts found in your bank", f"{int(ok.sum())} of {len(groups)}", None),
                 ("Payout money NOT found in your bank", groups.loc[~ok, "Amount"].sum(), money),
                 ("Marketplace deposits with no settlement record", len(extra), None)]
    else:
        rows.append(("Bank check", "not done: no bank statement given", None))
    rows.append(("Orders flagged", len(flagged), None))
    for i, (label, value, fmt) in enumerate(rows, start=4):
        ws.cell(i, 1, label).font = Font(bold=bool(label) and label.startswith(("Net", "Payout money")))
        cell = ws.cell(i, 2, value)
        if fmt:
            cell.number_format = fmt
    ws.cell(len(rows) + 5, 1, note).font = Font(italic=True)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 48, 22

    ws = wb.create_sheet("Bank check")
    view = groups.rename(columns={"Key": "Payout", "Amount": "Payout amount"})
    view = view[["Platform", "Payout", "Date", "Orders", "Payout amount", "Bank date", "Bank amount",
                 "Bank description", "Status"]]
    write_table(ws, view, formats={"Date": "dd mmm yyyy", "Bank date": "dd mmm yyyy",
                                   "Payout amount": money, "Bank amount": money})
    red = PatternFill("solid", fgColor="F8CBAD")
    for r, status in enumerate(view["Status"], start=2):
        if not is_ok(status):
            for c in range(1, view.shape[1] + 1):
                ws.cell(r, c).fill = red
    if len(extra):
        top = len(view) + 3
        ws.cell(top, 1, "Marketplace deposits in your bank with no settlement record:").font = Font(bold=True)
        write_table(ws, extra, top=top + 1, formats={"Date": "dd mmm yyyy", "Amount": money})
    autosize(ws)

    ws = wb.create_sheet("Problems")
    problems = []
    for _, g in groups.iterrows():
        if not is_ok(g["Status"]) and has_bank:
            problems.append(("Payout", f"{g['Platform']} {g['Key']}", g["Amount"], g["Status"],
                             "Check the payout in Seller Centre and ask the marketplace if it was not paid."))
    for _, d in extra.iterrows():
        problems.append(("Bank deposit", f"{d['Date']:%d %b %Y} {d['Description']}", d["Amount"],
                         "Money from a marketplace with no matching payout in this export",
                         "Download the settlement export that covers this date."))
    for _, o in flagged.iterrows():
        problems.append(("Order", f"{o['Platform']} {o['Order']}", o["Net payout"], o["Flags"],
                         "Open the order in Seller Centre and compare its fee breakdown."))
    write_table(ws, pd.DataFrame(problems, columns=["Type", "Which", "Amount", "Problem", "What to do"]),
                formats={"Amount": money})
    autosize(ws, max_width=70)

    ws = wb.create_sheet("Orders")
    cols = ["Platform", "Order", "Payout date", "Payout ID", "Gross sales", *GROUPS, "Net payout", "Fee rate",
            "Flags", "Source"]
    view = orders[cols]
    view = view.drop(columns=[c for c in ("Payout ID", "Other") if not view[c].astype(bool).any()])
    write_table(ws, view, formats={"Payout date": "dd mmm yyyy", "Gross sales": money, "Net payout": money,
                                   "Fee rate": "0.0%", **{g: money for g in GROUPS}})
    autosize(ws)

    ws = wb.create_sheet("Fees by type")
    fees = pd.DataFrame(sorted(fee_totals.items(), key=lambda kv: kv[1]), columns=["Fee or deduction", "Total"])
    fees["Part of"] = fees["Fee or deduction"].map(component_group)
    if gross > 0:
        fees["% of sales"] = (-fees["Total"] / gross).round(4)
    write_table(ws, fees, formats={"Total": money, "% of sales": "0.0%"})
    autosize(ws)

    add_log_sheet(wb, log, title="Notes", extra_lines=[
        "HOW TO READ THIS REPORT:",
        "- 'Bank check' lists every payout and the bank deposit it was matched to. Red rows need a look.",
        "- A deposit can pay several payouts at once (for example a weekly withdrawal); those are matched together.",
        "- 'Problems' is your to-do list. 'Orders' has the full breakdown of every order.",
        "- Fees, vouchers and refunds are shown as negative numbers (money taken off your payout).",
        f"- {note}"])
    save_workbook(wb, path)


# --------------------------------------------------------------------------
# Command line
# --------------------------------------------------------------------------

def add_arguments(p):
    p.add_argument("inputs", nargs="+", help="Settlement / income export(s) from Shopee, Lazada or TikTok Shop")
    p.add_argument("--bank", nargs="+", help="Bank statement(s) (PDF, CSV or Excel) to check the deposits against")
    p.add_argument("-o", "--output", help="Report file name (default: <first input>_payout_report.xlsx)")
    p.add_argument("--high-fee", type=float, default=25, help="Flag orders whose fees are above this %% of the sale "
                                                               "(default 25)")


def run(args):
    frames, fee_totals, log = [], {}, []
    for path in args.inputs:
        orders, fees, file_log = load_settlement(path)
        frames.append(orders)
        log += file_log
        for k, v in fees.items():
            fee_totals[k] = fee_totals.get(k, 0.0) + v
    orders = pd.concat(frames, ignore_index=True)
    orders, note = check_orders(orders, high_fee=args.high_fee / 100)
    groups = payout_groups(orders)
    deposits, bank_log = bank_deposits(args.bank or [])
    log += bank_log
    groups, extra = match_deposits(groups, deposits)
    output = Path(args.output) if args.output else Path(args.inputs[0]).with_name(
        Path(args.inputs[0]).stem + "_payout_report.xlsx")
    build_report(orders, groups, extra, fee_totals, log, note, output, deposits is not None)

    gross, net = orders["Gross sales"].fillna(0).sum(), orders["Net payout"].fillna(0).sum()
    print(f"Read {len(orders)} orders ({', '.join(sorted(orders['Platform'].unique()))})")
    print(f"Gross sales: S${gross:,.2f}")
    print(f"Fees:        S${-orders['Fees'].sum():,.2f}" + (f" ({-orders['Fees'].sum() / gross:.1%} of sales)"
                                                            if gross > 0 else ""))
    print(f"Net paid:    S${net:,.2f}")
    if deposits is not None:
        ok = groups["Status"].map(is_ok)
        print(f"Bank check:  {int(ok.sum())} of {len(groups)} payouts found in your bank")
        if (~ok).any():
            print(f"WARNING: S${groups.loc[~ok, 'Amount'].sum():,.2f} of payouts not found in your bank "
                  f"({int((~ok).sum())} payout(s)). See the 'Problems' sheet.")
        if len(extra):
            print(f"WARNING: {len(extra)} marketplace deposit(s) in your bank have no settlement record.")
    else:
        print("Bank check:  skipped (add --bank your_statement.pdf to check the deposits)")
    flagged = int((orders["Flags"] != "").sum())
    if flagged:
        print(f"{flagged} order(s) flagged. See the 'Problems' sheet.")
    print(f"Saved to {output}")
    return output
