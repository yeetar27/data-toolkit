"""Read a bank or credit-card statement PDF and return it as a plain grid, exactly like a CSV.

The rest of the toolkit then treats it like any other statement.

How it works (no bank-specific code, so it should cope with most layouts):
  1. Find the table header row (Date / Description / Withdrawal / Deposit / Balance ...)
     and remember where each column sits on the page.
  2. Read each transaction row, putting every number into the column it sits under.
     Descriptions that wrap onto a second line are joined back together.
  3. If there is no table header, fall back to reading lines like "03 NOV  KOUFU  5.60".
  4. Check the result against the running balance, and say so if anything does not add up.

It only works on PDFs that contain real text (the normal kind from a bank), not scans.
"""
import getpass
from pathlib import Path
import re
import sys
from datetime import date

import pandas as pd

OPTIONS = {"year": None}          # set by the command line (--year) for statements whose dates have no year

ROLE_WORDS = {
    "date": {"date"},
    "description": {"description", "details", "particulars", "narrative"},
    "withdrawal": {"withdrawal", "withdrawals", "debit", "debits", "dr"},
    "deposit": {"deposit", "deposits", "credit", "credits", "cr"},
    "amount": {"amount", "amt"},
    "balance": {"balance"},
}
NUMERIC_ROLES = ("withdrawal", "deposit", "amount", "balance")
MONEY_RE = re.compile(r"^\(?-?\d{1,3}(?:,\d{3})*\.\d{2}\)?$|^\(?-?\d+\.\d{2}\)?$")
DATE_RE = re.compile(r"^\d{1,2}[ /\-.](?:[A-Za-z]{3,9}|\d{1,2})(?:[ /\-.]\d{2,4})?$")
FULL_DATE_RE = re.compile(r"\b(\d{1,2})[ /\-.]([A-Za-z]{3,9}|\d{1,2})[ /\-.](\d{4})\b")
OPENING_RE = re.compile(r"brought forward|b/f|opening balance|previous balance|balance b/?f", re.I)
END_RE = re.compile(r"total\b.*carried forward|total balance", re.I)
SKIP_RE = re.compile(r"carried forward|\bc/f\b|closing balance", re.I)          # never a transaction
TOTAL_RE = re.compile(r"^\s*(sub)?total\b", re.I)                            # a totals line (only when it has numbers)
PAGE_RE = re.compile(r"\bpage \d+( of \d+)?\b", re.I)                         # page footer
MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], start=1)}


# --------------------------------------------------------------------------
# Opening the PDF
# --------------------------------------------------------------------------

def _is_password_error(error):
    """pdfplumber wraps pdfminer's password error in its own exception, so look inside it."""
    names = {type(error).__name__} | {type(a).__name__ for a in getattr(error, "args", ())}
    return "PDFPasswordIncorrect" in names


_REMEMBERED = []     # passwords typed during this run, kept in memory only (never written to disk)
PASSWORD_PROMPT = None   # optional function(file name, attempt) -> password or None; used when there is no console window


def _try_open(pdfplumber, path, password):
    """Open the PDF with this password. Returns the PDF, or None if the password is wrong."""
    try:
        return pdfplumber.open(path, password=password)
    except Exception as error:
        if _is_password_error(error):
            return None
        sys.exit(f"Could not open {path} as a PDF: {error or type(error).__name__}")


def _open(path):
    try:
        import pdfplumber
    except ImportError:
        sys.exit("PDF support needs one extra library. Run:  pip install pdfplumber\n"
                 "(or: pip install -r requirements-pdf.txt)")
    for password in [""] + _REMEMBERED:               # no password first, then ones already typed this run
        pdf = _try_open(pdfplumber, path, password)
        if pdf is not None:
            return pdf
    has_console = sys.stdin is not None and sys.stdin.isatty()
    if PASSWORD_PROMPT is None and not has_console:
        sys.exit(f"{path} is password protected and I can't ask for the password here. "
                 "Run the command in a normal terminal window.")
    for attempt in range(3):
        if PASSWORD_PROMPT is not None:
            password = PASSWORD_PROMPT(Path(path).name, attempt)
            if password is None:
                sys.exit(f"{Path(path).name} is password protected and no password was entered.")
        else:
            label = "This PDF is password protected. Password" if attempt == 0 else "Wrong password, try again"
            password = getpass.getpass(f"{label} (typing is hidden, nothing is saved): ")
        pdf = _try_open(pdfplumber, path, password)
        if pdf is not None:
            if password not in _REMEMBERED:
                _REMEMBERED.append(password)
            return pdf
    sys.exit("Could not open the PDF: wrong password three times.")


# --------------------------------------------------------------------------
# Words -> lines
# --------------------------------------------------------------------------

def _lines(words, tolerance=3.0):
    """Group the words of one page into text lines, top to bottom, left to right."""
    lines = []
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if lines and abs(w["top"] - lines[-1]["top"]) <= tolerance:
            lines[-1]["words"].append(w)
            lines[-1]["bottom"] = max(lines[-1]["bottom"], w["bottom"])
        else:
            lines.append({"top": w["top"], "bottom": w["bottom"], "words": [w]})
    for line in lines:
        line["words"].sort(key=lambda w: w["x0"])
        line["text"] = " ".join(w["text"] for w in line["words"])
    return lines


def _clean_word(text):
    return re.sub(r"[^a-z/]", "", text.lower())


def _find_header(line):
    """If this line is a table header, return {role: word}. Otherwise None."""
    found = {}
    for w in line["words"]:
        token = _clean_word(w["text"])
        for role, names in ROLE_WORDS.items():
            if token in names and role not in found:
                found[role] = w
                break
    if "date" in found and any(r in found for r in ("withdrawal", "deposit", "amount")):
        return found
    return None


def _money(text):
    text = text.strip()
    if not MONEY_RE.match(text):
        return None
    negative = text.startswith("(") or text.startswith("-")
    value = float(re.sub(r"[^0-9.]", "", text))
    return -value if negative else value


# --------------------------------------------------------------------------
# Dates (some statements leave the year off)
# --------------------------------------------------------------------------

def _statement_end_date(text):
    """The latest full date mentioned anywhere (usually the statement date / period end)."""
    best = None
    for d, m, y in FULL_DATE_RE.findall(text):
        month = int(m) if m.isdigit() else MONTHS.get(m[:3].lower())
        try:
            candidate = date(int(y), month, int(d))
        except (TypeError, ValueError):
            continue
        if 2000 <= candidate.year <= 2100 and (best is None or candidate > best):
            best = candidate
    return best


def _add_year(token, end_date, forced_year):
    """'03 NOV' -> '03 NOV 2026'. Dates already carrying a year are left alone."""
    parts = re.split(r"[ /\-.]", token.strip())
    if len(parts) >= 3:
        return token.strip()
    sep = "/" if "/" in token else " "
    day = int(parts[0])
    month = int(parts[1]) if parts[1].isdigit() else MONTHS.get(parts[1][:3].lower())
    if month is None:
        return token.strip()
    if forced_year:
        year = forced_year
    elif end_date:
        year = end_date.year
        try:
            if date(year, month, day) > end_date:        # e.g. a December charge on a January statement
                year -= 1
        except ValueError:
            pass
    else:
        year = date.today().year
    return f"{parts[0]}{sep}{parts[1]}{sep}{year}"


# --------------------------------------------------------------------------
# The two readers
# --------------------------------------------------------------------------

def _read_with_columns(pages_lines):
    """Header-based reading. Returns (rows, opening_balance) or (None, None) if no header was found."""
    cols = None
    rows, opening = [], None
    saw_header = False
    for page_no, lines in enumerate(pages_lines):
        last = None
        for line in lines:
            header = _find_header(line)
            if header:
                saw_header = True
                cols = {role: (w["x0"], w["x1"]) for role, w in header.items()}
                last = None
                continue
            if cols is None:
                continue
            num_roles = [r for r in NUMERIC_ROLES if r in cols]
            num_left = min(cols[r][0] for r in num_roles)
            desc_x0 = cols["description"][0] if "description" in cols else cols["date"][1] + 35
            threshold = num_left - 30                                  # right of this: numbers, left: text

            def nearest(w):
                return min(num_roles, key=lambda r: min(abs(w["x1"] - cols[r][1]),
                                                        abs((w["x0"] + w["x1"]) / 2 - sum(cols[r]) / 2)))

            # DBS-style statements print small sideways text in the page margin: ignore anything left of the Date column
            line_words = [w for w in line["words"] if w["x1"] >= cols["date"][0]]
            if not line_words:
                continue                    # a line holding only margin text: skip it, keep any wrapped description going
            line = dict(line, words=line_words, text=" ".join(w["text"] for w in line_words))
            date_words = [w for w in line_words if w["x1"] <= desc_x0 + 1]
            date_text = " ".join(w["text"] for w in date_words)
            desc_words = [w for w in line_words if desc_x0 - 2 <= w["x0"] < num_left - 1
                          and _money(w["text"]) is None and w["text"].upper() not in ("CR", "DR")]
            numbers = {}
            crdr = None
            for w in line_words:
                if w["x1"] > threshold and _money(w["text"]) is not None:
                    numbers.setdefault(nearest(w), _money(w["text"]))
                elif w["x0"] > threshold and w["text"].upper() in ("CR", "DR"):
                    crdr = w["text"].upper()
            desc = " ".join(w["text"] for w in desc_words).strip()

            if DATE_RE.match(date_text.strip()):
                if OPENING_RE.search(desc):
                    opening = numbers.get("balance", opening)
                    rows.append({"opening": numbers.get("balance")})
                    last = None
                    continue
                if SKIP_RE.search(desc) or (not numbers and not desc):
                    last = None
                    continue
                last = {"date": date_text.strip(), "desc": desc, "numbers": numbers, "crdr": crdr,
                        "bottom": line["bottom"], "height": line["bottom"] - line["top"], "page": page_no}
                rows.append(last)
            elif not date_text.strip():
                if OPENING_RE.search(desc) and "balance" in numbers:
                    opening = numbers["balance"]
                    rows.append({"opening": opening})
                    last = None
                elif END_RE.search(line["text"]):
                    cols, last = None, None                     # end of this table: ignore notes and legal text after it
                elif SKIP_RE.search(line["text"]) or PAGE_RE.search(line["text"]) or \
                        (numbers and TOTAL_RE.search(line["text"])):
                    last = None
                elif (last is not None and last["page"] == page_no and desc and not numbers
                        and line["top"] - last["bottom"] <= max(4.0, last["height"] * 0.9)):
                    last["desc"] = f"{last['desc']} {desc}".strip()          # wrapped description line
                    last["bottom"] = line["bottom"]
                else:
                    last = None
            else:
                last = None
    return (rows, opening) if saw_header else (None, None)


TEXT_ROW_RE = re.compile(
    r"^(?P<date>\d{1,2}[ /\-.](?:[A-Za-z]{3,9}|\d{1,2})(?:[ /\-.]\d{2,4})?)\s+(?P<desc>.+?)\s+"
    r"(?P<amt>\(?-?[\d,]+\.\d{2}\)?)\s*(?P<crdr>CR|DR)?\s*$", re.I)


def _read_text_lines(pages_lines):
    """No table header: read lines shaped like  '03 NOV  KOUFU FOOD COURT  5.60  [CR]'."""
    rows = []
    for page_no, lines in enumerate(pages_lines):
        last = None
        for line in lines:
            m = TEXT_ROW_RE.match(line["text"].strip())
            if m and not SKIP_RE.search(m.group("desc")) and not OPENING_RE.search(m.group("desc")):
                last = {"date": m.group("date"), "desc": m.group("desc").strip(),
                        "numbers": {"amount": _money(m.group("amt"))}, "crdr": (m.group("crdr") or "").upper() or None,
                        "bottom": line["bottom"], "height": line["bottom"] - line["top"], "page": page_no}
                rows.append(last)
            else:
                last = None
    return rows


# --------------------------------------------------------------------------
# Putting it together
# --------------------------------------------------------------------------

def _fmt(value):
    return "" if value is None else f"{value:.2f}"


def read_pdf_grid(path):
    """Return the statement as a grid DataFrame (header row first), like read_raw does for a CSV.

    df.attrs["notes"] and df.attrs["warnings"] carry what the reader found and anything doubtful.
    """
    with _open(path) as pdf:
        pages_lines = []
        text_parts = []
        for page in pdf.pages:
            words = page.extract_words(x_tolerance=1.5, y_tolerance=2, keep_blank_chars=False)
            pages_lines.append(_lines(words))
            text_parts.append(page.extract_text() or "")
    text = "\n".join(text_parts)
    if not text.strip():
        sys.exit(f"{path} has no readable text. It looks like a scan or photo of a statement, "
                 "which this tool can't read. Download the digital PDF (or a CSV) from your bank instead.")

    rows, opening = _read_with_columns(pages_lines)
    mode = "table columns"
    if rows is None or not any("opening" not in r for r in rows):
        rows, opening, mode = _read_text_lines(pages_lines), None, "text lines"
    if not rows:
        sys.exit(f"I could not find any transactions in {path}. If you can share a copy with your name, "
                 "account number and real amounts blanked out, I can adapt the reader to that layout.")

    end_date = _statement_end_date(text_parts[0]) or _statement_end_date(text)   # the statement date is on page 1
    warnings = []
    two_columns = any(("withdrawal" in r["numbers"] or "deposit" in r["numbers"])
                      for r in rows if "opening" not in r)

    rows_all = rows
    # direction of each amount
    prev = opening
    unresolved = 0
    checked = mismatched = 0
    for r in rows:
        if "opening" in r:                      # a "Balance Brought Forward" line: restart the balance check here
            prev = r["opening"]
            continue
        n = r["numbers"]
        bal = n.get("balance")
        if two_columns:
            move = (n.get("deposit") or 0) - (n.get("withdrawal") or 0)
            r["signed"] = move
        else:
            amt = n.get("amount")
            if amt is None:
                r["signed"] = None
            elif bal is not None and prev is not None:
                delta = bal - prev
                r["signed"] = amt if abs(delta - amt) < 0.015 else (-amt if abs(delta + amt) < 0.015 else
                                                                       (abs(amt) if delta > 0 else -abs(amt)))
            elif r["crdr"] == "CR":
                r["signed"] = -abs(amt)          # card statements: CR = payment/refund (reduces the bill)
            elif r["crdr"] == "DR":
                r["signed"] = abs(amt)
            elif bal is None:
                r["signed"] = amt                # plain card style: positive = purchase (sign auto-detected later)
            else:
                r["signed"] = None
                unresolved += 1
        if bal is not None and prev is not None and r.get("signed") is not None:
            checked += 1
            if abs(prev + r["signed"] - bal) > 0.015:
                mismatched += 1
        if bal is not None:
            prev = bal

    rows = [r for r in rows_all if "opening" not in r]
    if not rows:
        sys.exit(f"I could not find any transactions in {path}.")
    no_amount = sum(1 for r in rows if not any(r["numbers"].get(k) is not None for k in ("withdrawal", "deposit", "amount")))
    if no_amount:
        warnings.append(f"{no_amount} transaction(s) have no readable amount (the amount may sit on a different "
                        "line from the date). Compare with your statement.")
    currencies = {m.strip() for m in re.findall(r"CURRENCY:[ \t]*((?:(?!CURRENCY\b)[A-Z]+[ \t]?)+)", text)}
    if len(currencies) > 1:
        warnings.append("this statement lists more than one currency (" + ", ".join(sorted(currencies)) +
                        "). Amounts are added together as if they were the same currency.")
    if unresolved:
        warnings.append(f"{unresolved} amount(s) had no way to tell money in from money out; check them.")
    notes = [f"read {len(rows)} transactions using {mode}"]
    if checked:
        if mismatched:
            warnings.append(f"{mismatched} of {checked} rows do not match the running balance, so some "
                            "rows may be misread or missing. Compare the totals with your statement.")
        else:
            notes.append(f"running balance checked on {checked} rows: everything adds up")
    elif mode == "text lines" or not any(r["numbers"].get("balance") is not None for r in rows):
        notes.append("no running balance in this PDF, so the totals could not be cross-checked: "
                     "compare them with your statement")

    # build the grid
    if two_columns:
        header = ["Date", "Description", "Withdrawal", "Deposit"]
        body = [[_add_year(r["date"], end_date, OPTIONS["year"]), r["desc"],
                 _fmt(r["numbers"].get("withdrawal")), _fmt(r["numbers"].get("deposit"))] for r in rows]
        if any("balance" in r["numbers"] for r in rows):
            header.append("Balance")
            for row, r in zip(body, rows):
                row.append(_fmt(r["numbers"].get("balance")))
    else:
        header = ["Date", "Description", "Amount"]
        body = [[_add_year(r["date"], end_date, OPTIONS["year"]), r["desc"], _fmt(r["signed"])] for r in rows]
        if end_date is None and OPTIONS["year"] is None and any(len(re.split(r"[ /\-.]", r["date"])) < 3 for r in rows):
            warnings.append(f"the dates have no year and I could not find the statement date, so I assumed "
                            f"{date.today().year}. Use --year if that is wrong.")

    grid = pd.DataFrame([header] + body, dtype=object)
    grid.attrs["notes"], grid.attrs["warnings"] = notes, warnings
    return grid
