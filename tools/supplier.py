"""supplier: check a supplier's statement of account against your own books (payables ledger).

    python toolkit.py supplier statement.pdf --ledger payables_ledger.xlsx

Suppliers send a statement each month saying what they think you owe. This tool lines it up with your
payables ledger, invoice by invoice, and tells you:
  - which invoices match, and which match but with a different amount,
  - invoices on their statement that are not in your books (not received, or not entered yet),
  - items in your books that are not on their statement (payments in transit, credit notes they have not applied),
  - invoices entered twice,
  - whether the two balances agree, and how much of any difference the items above explain.

Statements can be PDF, CSV or Excel. The ledger can hold every supplier: the right one is picked automatically.
"""
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from .common import (add_log_sheet, autosize, is_blank, norm_header, parse_amount, parse_date, read_raw,
                     save_workbook, tidy_text, write_table)

REF_HINTS = ["invoice no", "invoice number", "invoice num", "inv no", "invoice ref", "invoice", "inv",
             "document no", "document number", "doc no", "bill no", "bill number", "reference no", "ref no",
             "reference", "ref"]
STRONG_REF = re.compile(r"\binv|invoice|\bdoc|document|\bbill\b", re.I)
DATE_HINTS = ["invoice date", "document date", "doc date", "transaction date", "posting date", "date"]
SUPPLIER_HINTS = ["supplier name", "vendor name", "supplier", "vendor", "creditor", "payee", "account name"]
DESC_HINTS = ["description", "details", "particulars", "memo", "narration", "remarks"]
TYPE_HINTS = ["document type", "doc type", "transaction type", "type"]
DEBIT_HINTS = ["debit", "debits", "dr"]
CREDIT_HINTS = ["credit", "credits", "cr"]
AMOUNT_HINTS = ["amount", "invoice amount", "total amount", "total", "value", "amount sgd"]
BALANCE_HINTS = ["balance", "running balance", "balance sgd"]
REDUCES_DEBT = re.compile(r"payment|paid|receipt|credit note|\bcn\b|refund|rebate|contra|write.?off", re.I)
INVOICE_WORDS = re.compile(r"invoice|\binv\b|tax invoice|credit note|\bcn\b", re.I)
OPENING = re.compile(r"brought forward|b/f|opening balance|previous balance|balance forward", re.I)
LEDGER_NAME = re.compile(r"ledger|payable|\bap\b|creditors?|purchases?|bills", re.I)
STATEMENT_NAME = re.compile(r"statement|soa|\bsoa\b|account", re.I)
MONEY_RE = re.compile(r"^\(?-?\$?\d{1,3}(?:,\d{3})*\.\d{2}\)?$|^\(?-?\$?\d+\.\d{2}\)?$")
DATE_TOKEN = re.compile(r"^\d{1,2}[/\-.][A-Za-z0-9]{1,9}[/\-.]\d{2,4}$|^\d{4}-\d{2}-\d{2}$")


def _find(normed, hints, used=()):
    for hint in hints:
        for i, name in enumerate(normed):
            if i in used or not name:
                continue
            if name == hint or (len(hint) > 3 and re.search(rf"\b{re.escape(hint)}\b", name)):
                return i
    return None


def detect_columns(headers):
    normed = [norm_header(h) for h in headers]
    cols, used = {}, set()
    for role, hints in (("ref", REF_HINTS), ("supplier", SUPPLIER_HINTS), ("date", DATE_HINTS),
                        ("type", TYPE_HINTS), ("description", DESC_HINTS), ("debit", DEBIT_HINTS),
                        ("credit", CREDIT_HINTS), ("balance", BALANCE_HINTS), ("amount", AMOUNT_HINTS)):
        idx = _find(normed, hints, used)
        if idx is not None:
            cols[role] = idx
            used.add(idx)
    return cols


def find_header(raw):
    """(row, columns) of a table with an invoice reference and money, or (None, None)."""
    for i in range(min(40, len(raw))):
        headers = ["" if is_blank(v) else str(v) for v in raw.iloc[i].tolist()]
        cols = detect_columns(headers)
        money = "amount" in cols or "debit" in cols or "credit" in cols
        if "ref" in cols and money:
            strong = bool(STRONG_REF.search(headers[cols["ref"]]))
            if not strong:                                     # 'Reference' alone: banks use it too, so check the values
                body = raw.iloc[i + 1:i + 60]
                text_cols = [cols[r] for r in ("type", "description", "ref") if r in cols]
                values = " ".join(str(v) for c in text_cols for v in body.iloc[:, c].tolist() if not is_blank(v))
                strong = bool(INVOICE_WORDS.search(values)) or bool(re.search(r"\bINV[-\s]?\d", values, re.I))
            if strong:
                return i, cols
    return None, None


def classify(path, raw):
    """'ledger', 'statement' or None for a CSV/Excel file."""
    row, cols = find_header(raw)
    if row is None:
        return None
    name = Path(path).stem
    headers = [norm_header(v) for v in raw.iloc[row].tolist() if not is_blank(v)]
    if any(re.search(r"\b(qty|quantity|unit price|sku|unit cost)\b", h) for h in headers):
        return None                                            # an invoice list of sales, not a supplier account
    body = raw.iloc[row + 1:row + 200]
    text_cols = [cols[r] for r in ("type", "description") if r in cols]
    values = " ".join(str(v) for c in text_cols for v in body.iloc[:, c].tolist() if not is_blank(v))
    account_shaped = (LEDGER_NAME.search(name) or STATEMENT_NAME.search(name) or "balance" in cols
                      or "debit" in cols or "credit" in cols or REDUCES_DEBT.search(values))
    if not account_shaped:
        return None
    if LEDGER_NAME.search(name):
        return "ledger"
    if STATEMENT_NAME.search(name):
        return "statement"
    if "supplier" in cols:
        suppliers = {tidy_text(v).lower() for v in raw.iloc[row + 1:, cols["supplier"]].tolist() if not is_blank(v)}
        return "ledger" if len(suppliers) > 1 else "statement"
    return "statement"


def pdf_is_supplier_statement(lines_text):
    """True when a PDF has a short table-header line with Date, an Invoice / Document column and a money column."""
    for line in lines_text:
        tokens = set(re.findall(r"[a-z]+", line.lower()))
        if len(tokens) > 12:
            continue                                          # a sentence (legal text), not a table header
        if "date" in tokens and tokens & {"invoice", "inv", "document", "doc", "bill"} and \
                tokens & {"amount", "debit", "credit", "balance", "total"}:
            return True
    return False


def norm_ref(value):
    return re.sub(r"[^A-Z0-9]", "", str(value).upper())


def digits_ref(value):
    digits = re.sub(r"\D", "", str(value))
    return digits.lstrip("0") or ("0" if digits else "")


def _signed(row, cols, side):
    """Amount you owe this supplier: positive for an invoice, negative for a payment or credit note."""
    get = lambda r: parse_amount(row[cols[r]]) if r in cols else None
    text = " ".join(str(row[cols[r]]) for r in ("type", "description", "ref") if r in cols and not is_blank(row[cols[r]]))
    if "debit" in cols or "credit" in cols:
        debit, credit = abs(get("debit") or 0), abs(get("credit") or 0)
        if not debit and not credit:
            return None
        # The supplier's statement shows what you owe as a debit; your own payables ledger shows it as a credit.
        value = debit - credit if side == "statement" else credit - debit
    else:
        value = get("amount")
        if value is None:
            return None
    if REDUCES_DEBT.search(text) and value > 0 and "debit" not in cols and "credit" not in cols:
        value = -value
    return value


def rows_from_table(raw, row, cols, side):
    items, opening, closing = [], None, None
    body = raw.iloc[row + 1:].reset_index(drop=True)
    for r in body.itertuples(index=False):
        r = list(r)
        text = " ".join(str(v) for v in r if not is_blank(v))
        balance = parse_amount(r[cols["balance"]]) if "balance" in cols else None
        if OPENING.search(text):
            opening = balance if balance is not None else _signed(r, cols, side)
            continue
        if re.match(r"\s*(sub)?total|closing balance|amount due|balance due", text, re.I) and \
                (is_blank(r[cols["ref"]]) or re.match(r"(sub)?total", str(r[cols["ref"]]), re.I)):
            continue
        value = _signed(r, cols, side)
        if value is None:
            continue
        if balance is not None:
            closing = balance
        items.append({
            "Date": parse_date(r[cols["date"]]) if "date" in cols else pd.NaT,
            "Reference": "" if is_blank(r[cols["ref"]]) else tidy_text(r[cols["ref"]]),
            "Description": " ".join(tidy_text(r[cols[c]]) for c in ("type", "description")
                                    if c in cols and not is_blank(r[cols[c]])),
            "Supplier": tidy_text(r[cols["supplier"]]) if "supplier" in cols and not is_blank(r[cols["supplier"]]) else "",
            "Amount": round(value, 2),
        })
    return pd.DataFrame(items, columns=["Date", "Reference", "Description", "Supplier", "Amount"]), opening, closing


# --------------------------------------------------------------------------
# PDF statements
# --------------------------------------------------------------------------

def read_pdf_statement(path):
    """Supplier statement PDF -> (items, opening, closing, supplier name guess)."""
    from . import pdfstatement
    with pdfstatement._open(path) as pdf:
        pages = [pdfstatement._lines(p.extract_words(x_tolerance=1.5, y_tolerance=2)) for p in pdf.pages]
        first_text = pdf.pages[0].extract_text() or "" if pdf.pages else ""
    header = None
    items, opening, closing = [], None, None
    for lines in pages:
        for line in lines:
            low = line["text"].lower()
            if "date" in low and STRONG_REF.search(low) and re.search(r"amount|debit|credit|balance", low):
                header = {}
                for w in line["words"]:
                    t = re.sub(r"[^a-z]", "", w["text"].lower())
                    for role, names in (("debit", {"debit", "dr", "debits"}), ("credit", {"credit", "cr", "credits"}),
                                        ("amount", {"amount", "total"}), ("balance", {"balance"})):
                        if t in names and role not in header:
                            header[role] = (w["x0"] + w["x1"]) / 2
                continue
            if header is None:
                continue
            words = line["words"]
            money = [w for w in words if MONEY_RE.match(w["text"])]
            if OPENING.search(line["text"]):
                if money:
                    opening = parse_amount(money[-1]["text"])
                continue
            if not words or not DATE_TOKEN.match(words[0]["text"]) or not money:
                if re.search(r"closing balance|amount due|balance due|total due", low) and money:
                    closing = parse_amount(money[-1]["text"])
                continue
            values = {}
            for w in money:
                centre = (w["x0"] + w["x1"]) / 2
                role = min(header, key=lambda k: abs(header[k] - centre)) if header else "amount"
                values.setdefault(role, parse_amount(w["text"]))
            text_words = [w["text"] for w in words[1:] if w not in money]
            ref = text_words[0] if text_words and re.search(r"\d", text_words[0]) else ""
            desc = " ".join(text_words[1:] if ref else text_words)
            if "debit" in values or "credit" in values:
                amount = abs(values.get("debit") or 0) - abs(values.get("credit") or 0)
            else:
                amount = values.get("amount")
                if amount is None:
                    continue
                if REDUCES_DEBT.search(desc + " " + ref) and amount > 0:
                    amount = -amount
            if "balance" in values:
                closing = values["balance"]
            items.append({"Date": parse_date(words[0]["text"]), "Reference": ref, "Description": desc,
                          "Supplier": "", "Amount": round(amount, 2)})
    if header is None:
        sys.exit(f"I could not find an invoice table in {Path(path).name}. I look for a header line with Date, "
                 "Invoice (or Document / Reference) and Amount, Debit, Credit or Balance.")
    top = " ".join(ln.strip() for ln in first_text.splitlines()[:8] if ln.strip())
    return pd.DataFrame(items, columns=["Date", "Reference", "Description", "Supplier", "Amount"]), \
        opening, closing, top


def load_side(path, side):
    """Returns (items, opening balance or None, closing balance or None, text that may name the supplier)."""
    if Path(path).suffix.lower() == ".pdf":
        if side == "ledger":
            sys.exit("Please give the ledger as a CSV or Excel export from your accounting software.")
        return read_pdf_statement(path)
    raw = read_raw(path)
    row, cols = find_header(raw)
    if row is None:
        sys.exit(f"I could not find an invoice table in {Path(path).name}. I need an invoice / document number "
                 "column and an Amount (or Debit and Credit) column.")
    items, opening, closing = rows_from_table(raw, row, cols, side)
    title = " ".join(str(v) for v in raw.iloc[:row].values.ravel().tolist() if not is_blank(v))
    return items, opening, closing, title


# --------------------------------------------------------------------------
# Matching
# --------------------------------------------------------------------------

def _name_key(text):
    words = re.findall(r"[a-z0-9]+", str(text).lower())
    return [w for w in words if w not in {"pte", "ltd", "llp", "private", "limited", "co", "the", "sdn", "bhd",
                                          "inc", "statement", "of", "account", "soa"}]


def pick_supplier(ledger, statement, hint_text, wanted=None):
    """Which supplier in the ledger this statement belongs to."""
    names = [n for n in ledger["Supplier"].unique() if n]
    if not names:
        return None, "ledger has no supplier column: using every line"
    if wanted:
        match = [n for n in names if wanted.lower() in n.lower()]
        if not match:
            sys.exit(f"No supplier called '{wanted}' in the ledger. Suppliers there: {', '.join(names)}")
        return match[0], "chosen with --supplier"
    refs = set(statement["Reference"].map(norm_ref)) - {""}
    overlap = {n: len(refs & set(ledger.loc[ledger["Supplier"] == n, "Reference"].map(norm_ref))) for n in names}
    best = max(overlap, key=overlap.get)
    if overlap[best] > 0 and list(overlap.values()).count(overlap[best]) == 1:
        return best, f"{overlap[best]} invoice number(s) in common"
    words = set(_name_key(hint_text))
    scored = {n: len(words & set(_name_key(n))) for n in names}
    best = max(scored, key=scored.get)
    if scored[best] > 0 and list(scored.values()).count(scored[best]) == 1:
        return best, "supplier name found on the statement"
    sys.exit("I could not tell which supplier this statement is from. Run it with --supplier \"Name\". "
             f"Suppliers in your ledger: {', '.join(names)}")


def reconcile(statement, ledger, opening=None):
    """Line the two sides up. Returns (results DataFrame, notes)."""
    st = statement.reset_index(drop=True).copy()
    lg = ledger.reset_index(drop=True).copy()
    st["Key"], lg["Key"] = st["Reference"].map(norm_ref), lg["Reference"].map(norm_ref)
    notes = []
    results = []
    st_used, lg_used = set(), set()

    # Brought-forward balance: ledger lines dated before the statement's first line are covered by it.
    if opening is not None and st["Date"].notna().any():
        start = st["Date"].min()
        before = lg[lg["Date"] < start]
        lg_used |= set(before.index)
        diff = round(opening - before["Amount"].sum(), 2)
        results.append({"Result": "Matched" if abs(diff) <= 0.01 else "Opening balance differs",
                        "Reference": "Balance brought forward", "Statement date": pd.NaT, "Statement amount": opening,
                        "Your date": pd.NaT, "Your amount": round(before["Amount"].sum(), 2), "Difference": diff,
                        "Note": f"{len(before)} line(s) in your books dated before {start:%d %b %Y}"})

    # Duplicates in either set of books (the same invoice number entered twice)
    for side, df, label in (("statement", st, "on their statement"), ("books", lg, "in your books")):
        invoices = df[(df["Amount"] > 0) & (df["Key"] != "")]
        for key, grp in invoices.groupby("Key"):
            if len(grp) > 1:
                notes.append(f"Invoice {grp['Reference'].iloc[0]} appears {len(grp)} times {label}.")
                for extra in grp.index[1:]:
                    row = df.loc[extra]
                    results.append({"Result": f"Entered twice {label}", "Reference": row["Reference"],
                                    "Statement date": row["Date"] if side == "statement" else pd.NaT,
                                    "Statement amount": row["Amount"] if side == "statement" else None,
                                    "Your date": row["Date"] if side == "books" else pd.NaT,
                                    "Your amount": row["Amount"] if side == "books" else None,
                                    "Difference": row["Amount"] if side == "statement" else -row["Amount"],
                                    "Note": "Delete the extra entry" if side == "books" else
                                    "Ask the supplier to remove the duplicate"})
                    (st_used if side == "statement" else lg_used).add(extra)

    def pair(si, li, how):
        s, b = st.loc[si], lg.loc[li]
        diff = round(s["Amount"] - b["Amount"], 2)
        results.append({"Result": "Matched" if abs(diff) <= 0.01 else "Amount differs",
                        "Reference": s["Reference"] or b["Reference"], "Statement date": s["Date"],
                        "Statement amount": s["Amount"], "Your date": b["Date"], "Your amount": b["Amount"],
                        "Difference": diff, "Note": how})
        st_used.add(si)
        lg_used.add(li)

    # 1. same reference  2. same digits (INV-00123 vs 123)  3. no reference: same amount within 10 days
    for key_fn, how in ((lambda df: df["Key"], "same reference"),
                        (lambda df: df["Reference"].map(digits_ref), "same number, written differently")):
        lg_keys = key_fn(lg)
        for si, key in key_fn(st).items():
            if si in st_used or not key:
                continue
            cands = [li for li in lg.index[lg_keys == key] if li not in lg_used
                     and (lg.loc[li, "Amount"] > 0) == (st.loc[si, "Amount"] > 0)]
            if len(cands) >= 1:
                pair(si, cands[0], how)
    for si, s in st.iterrows():
        if si in st_used:
            continue
        for li, b in lg.iterrows():
            if li in lg_used or abs(s["Amount"] - b["Amount"]) > 0.01:
                continue
            if pd.isna(s["Date"]) or pd.isna(b["Date"]) or abs((s["Date"] - b["Date"]).days) <= 10:
                pair(si, li, "same amount and date (references differ)")
                break
    for si, s in st.iterrows():
        if si not in st_used:
            what = ("Invoice on their statement, NOT in your books" if s["Amount"] > 0 else
                    "Payment / credit on their statement, NOT in your books")
            results.append({"Result": what, "Reference": s["Reference"], "Statement date": s["Date"],
                            "Statement amount": s["Amount"], "Your date": pd.NaT, "Your amount": None,
                            "Difference": s["Amount"],
                            "Note": "Ask for a copy of the invoice, or enter it if you have it" if s["Amount"] > 0
                            else "Record this credit note / payment"})
    for li, b in lg.iterrows():
        if li not in lg_used:
            what = ("Invoice in your books, NOT on their statement" if b["Amount"] > 0 else
                    "Payment / credit in your books, NOT on their statement")
            results.append({"Result": what, "Reference": b["Reference"], "Statement date": pd.NaT,
                            "Statement amount": None, "Your date": b["Date"], "Your amount": b["Amount"],
                            "Difference": -b["Amount"],
                            "Note": "Probably a payment they have not received or applied yet" if b["Amount"] < 0
                            else "Check the invoice number with the supplier"})
    order = {"Opening balance differs": 0, "Amount differs": 1}
    out = pd.DataFrame(results)
    out["_o"] = out["Result"].map(lambda r: 9 if r == "Matched" else order.get(r, 2))
    out = out.sort_values(["_o", "Statement date", "Your date"], na_position="last").drop(columns="_o")
    return out.reset_index(drop=True), notes


def build_report(results, supplier, how, st_balance, lg_balance, end_date, log, notes, path):
    money = '"S$"#,##0.00;[Red]-"S$"#,##0.00'
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    problems = results[results["Result"] != "Matched"]
    explained = round(problems["Difference"].fillna(0).sum(), 2)
    gap = round(st_balance - lg_balance, 2)
    ws["A1"] = f"Supplier statement check: {supplier or 'supplier'}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Statement up to {end_date:%d %b %Y}" if end_date is not None and not pd.isna(end_date) else ""
    rows = [("They say you owe", st_balance, money), ("Your books say you owe", lg_balance, money),
            ("Difference", gap, money), ("Explained by the items below", explained, money),
            ("Not explained", round(gap - explained, 2), money), ("", None, None),
            ("Lines matched", int((results["Result"] == "Matched").sum()), None),
            ("Lines that need a look", len(problems), None)]
    for result, n in problems["Result"].value_counts().items():
        rows.append((f"   {result}", int(n), None))
    for i, (label, value, fmt) in enumerate(rows, start=4):
        ws.cell(i, 1, label).font = Font(bold=label in ("Difference", "Not explained"))
        c = ws.cell(i, 2, value)
        if fmt:
            c.number_format = fmt
    verdict = ("The balances agree." if abs(gap) <= 0.01 else
               "Every cent of the difference is explained by the items listed." if abs(gap - explained) <= 0.01 else
               "Part of the difference is not explained by individual lines: check the opening balance and any "
               "lines without dates.")
    ws.cell(len(rows) + 5, 1, verdict).font = Font(italic=True)
    ws.cell(len(rows) + 6, 1, f"Supplier picked from your ledger: {supplier} ({how})" if supplier else how)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 58, 18

    ws = wb.create_sheet("To check")
    view = problems.drop(columns=[]).reset_index(drop=True)
    write_table(ws, view, formats={"Statement date": "dd mmm yyyy", "Your date": "dd mmm yyyy",
                                   "Statement amount": money, "Your amount": money, "Difference": money})
    autosize(ws, max_width=60)
    ws = wb.create_sheet("All lines")
    write_table(ws, results, formats={"Statement date": "dd mmm yyyy", "Your date": "dd mmm yyyy",
                                      "Statement amount": money, "Your amount": money, "Difference": money})
    fill = PatternFill("solid", fgColor="F8CBAD")
    for r, res in enumerate(results["Result"], start=2):
        if res != "Matched":
            for c in range(1, results.shape[1] + 1):
                ws.cell(r, c).fill = fill
    autosize(ws, max_width=60)
    add_log_sheet(wb, log + [("Note", n) for n in notes], title="Notes", extra_lines=[
        "HOW TO READ THIS REPORT:",
        "- Amounts are what you owe: invoices are positive, payments and credit notes negative.",
        "- 'Difference' is their amount minus yours. The differences of all lines add up to the balance gap.",
        "- 'To check' is your to-do list. Lines in your books dated after the statement date are left out.",
    ])
    save_workbook(wb, path)


def statement_date(items, hint_text):
    """The statement's own date (often later than its last line), else the last line's date."""
    last = items["Date"].max()
    found = []
    for token in re.findall(r"\b\d{1,2}[/\-. ](?:\d{1,2}|[A-Za-z]{3,9})[/\-. ]\d{4}\b|\b\d{4}-\d{2}-\d{2}\b",
                            str(hint_text)):
        when = parse_date(token)
        if not pd.isna(when) and (pd.isna(last) or (last <= when <= last + pd.Timedelta(days=45))):
            found.append(when)
    return max(found) if found else last


def add_arguments(p):
    p.add_argument("statement", help="The supplier's statement of account (PDF, CSV or Excel)")
    p.add_argument("--ledger", required=True, help="Your payables ledger / supplier transactions export (CSV or Excel)")
    p.add_argument("--supplier", help="Which supplier in the ledger (normally worked out automatically)")
    p.add_argument("-o", "--output", help="Report file name (default: <statement>_supplier_report.xlsx)")


def run(args):
    statement, opening, closing, hint = load_side(args.statement, "statement")
    ledger, _, _, _ = load_side(args.ledger, "ledger")
    if statement.empty:
        sys.exit(f"No invoice lines found in {Path(args.statement).name}.")
    hint = f"{Path(args.statement).stem} {hint}"
    supplier, how = pick_supplier(ledger, statement, hint, args.supplier)
    books = ledger[ledger["Supplier"] == supplier] if supplier else ledger
    end = statement_date(statement, hint)
    later = books[books["Date"] > end] if not pd.isna(end) else books.iloc[0:0]
    books = books.drop(later.index)
    results, notes = reconcile(statement, books, opening)
    st_balance = closing if closing is not None else round((opening or 0) + statement["Amount"].sum(), 2)
    lg_balance = round(books["Amount"].sum(), 2)
    log = [("Statement", Path(args.statement).name), ("Statement lines read", len(statement)),
           ("Opening balance on statement", opening if opening is not None else "none"),
           ("Closing balance", closing if closing is not None else "worked out from the lines"),
           ("Ledger", Path(args.ledger).name), ("Supplier", supplier or "(all lines)"), ("How it was picked", how),
           ("Ledger lines for this supplier", len(books) + len(later)),
           ("Ledger lines after the statement date (left out)", len(later))]
    output = Path(args.output) if args.output else Path(args.statement).with_name(
        Path(args.statement).stem + "_supplier_report.xlsx")
    build_report(results, supplier, how, st_balance, lg_balance, end, log, notes, output)
    problems = results[results["Result"] != "Matched"]
    gap = round(st_balance - lg_balance, 2)
    print(f"Supplier: {supplier or '(ledger has no supplier column)'} ({how})")
    print(f"They say you owe:       S${st_balance:,.2f}")
    print(f"Your books say you owe: S${lg_balance:,.2f}")
    print(f"Difference:             S${gap:,.2f}")
    print(f"{int((results['Result'] == 'Matched').sum())} line(s) matched, {len(problems)} need a look.")
    for result, n in problems["Result"].value_counts().items():
        print(f"  - {result}: {n}")
    print(f"Saved to {output}")
    return output
