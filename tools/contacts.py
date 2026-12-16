"""Contacts tool: clean a customer / member / client list.

Fixes names and emails, standardises Singapore phone numbers, merges duplicate
people, and lists anything that still needs a human to look at it.
"""
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

from .common import (
    save_workbook,
    add_log_sheet, autosize, is_blank, norm_header, read_table, smart_title, tidy_text, write_table,
)

HINTS = {
    "name": ["full name", "name", "contact name", "customer", "client", "member"],
    "first": ["first name", "given name", "firstname"],
    "last": ["last name", "surname", "family name", "lastname"],
    "email": ["email address", "e-mail", "email", "mail"],
    "phone": ["mobile number", "phone number", "contact number", "handphone", "telephone",
              "mobile", "phone", "hp", "tel", "cell"],
    "company": ["company", "organisation", "organization", "business", "employer"],
}
DETECT_ORDER = ["email", "phone", "first", "last", "company", "name"]

EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}$")
DOMAIN_TYPOS = {
    "gmial.com": "gmail.com", "gmai.com": "gmail.com", "gmail.con": "gmail.com", "gmail.co": "gmail.com",
    "gamil.com": "gmail.com", "gnail.com": "gmail.com", "gmal.com": "gmail.com", "gmail.cm": "gmail.com",
    "hotmial.com": "hotmail.com", "hotmai.com": "hotmail.com", "hotmail.con": "hotmail.com",
    "yahooo.com": "yahoo.com", "yaho.com": "yahoo.com", "yahoo.con": "yahoo.com",
    "outlok.com": "outlook.com", "outlook.con": "outlook.com", "iclod.com": "icloud.com",
    "icloud.con": "icloud.com", "singnet.com": "singnet.com.sg",
}


def detect_columns(columns):
    normed = [norm_header(c) for c in columns]
    found, used = {}, set()
    for role in DETECT_ORDER:
        for hint in HINTS[role]:
            for i, name in enumerate(normed):
                if i not in used and (name == hint or (len(hint) > 3 and hint in name.split()) or
                                      (len(hint) > 3 and name.startswith(hint))):
                    found[role] = columns[i]
                    used.add(i)
                    break
            if role in found:
                break
    return found


def clean_name(value):
    if is_blank(value):
        return None
    text = tidy_text(value)
    letters = re.sub(r"[^A-Za-z]", "", text)
    if letters and (text == text.lower() or text == text.upper()):
        text = smart_title(text)
    return text


def clean_email(value):
    """Returns (email or None, note or None)."""
    if is_blank(value):
        return None, None
    email = tidy_text(value).lower().replace(" ", "").strip(".,;<>")
    note = None
    if "@" in email:
        local, domain = email.rsplit("@", 1)
        if domain in DOMAIN_TYPOS:
            note = f"fixed domain typo ({domain} -> {DOMAIN_TYPOS[domain]})"
            email = f"{local}@{DOMAIN_TYPOS[domain]}"
    if not EMAIL_RE.match(email):
        return str(value).strip(), "email looks invalid"
    return email, note


def clean_phone(value, country_code="65"):
    """Singapore numbers -> '+65 9123 4567'. Returns (phone or None, note or None)."""
    if is_blank(value):
        return None, None
    original = str(value).strip()
    if isinstance(value, float) and value.is_integer():
        original = str(int(value))
    has_plus = original.lstrip().startswith("+") or original.lstrip().startswith("00")
    digits = re.sub(r"\D", "", original)
    if digits.startswith("00"):
        digits = digits[2:]
    if country_code == "65":
        if len(digits) == 10 and digits.startswith("65") and digits[2] in "3689":
            digits = digits[2:]
        if len(digits) == 8 and digits[0] in "3689":
            return f"+65 {digits[:4]} {digits[4:]}", None
        if has_plus or (len(digits) > 8):
            return f"+{digits}", "international number kept as typed, please check"
        return original, "not a valid 8-digit Singapore number"
    # Other countries: only tidy what we can, never guess
    if has_plus:
        return f"+{digits}", None
    return original, "no country code, cannot verify (set --country-code)"


def clean_contacts(df, country_code="65", first_row=2):
    cols = detect_columns(list(df.columns))
    if not cols or not ({"email", "phone", "name", "first"} & set(cols)):
        sys.exit("I could not find any name, email or phone columns. "
                 f"Columns in the file: {', '.join(map(str, df.columns))}")
    out = df.copy().map(lambda v: None if is_blank(v) else (tidy_text(v) if isinstance(v, str) else v))
    out.insert(0, "Original Row", range(first_row, first_row + len(out)))   # sheet row, for the review list
    out = out.dropna(how="all", subset=[c for c in out.columns if c != "Original Row"]).reset_index(drop=True)
    log = [("Rows in original file", len(out)), ("Columns detected", ", ".join(f"{k}={v}" for k, v in cols.items()))]

    notes = {i: [] for i in out.index}     # things a human should look at
    fixes = {i: [] for i in out.index}     # things we changed automatically (worth a glance)
    for role in ("name", "first", "last", "company"):
        if role in cols:
            out[cols[role]] = out[cols[role]].map(clean_name)
    if "email" in cols:
        pairs = out[cols["email"]].map(clean_email)
        out[cols["email"]] = pairs.map(lambda p: p[0])
        for i, p in pairs.items():
            if p[1]:
                (fixes if p[1].startswith("fixed") else notes)[i].append(p[1])
        log.append(("Email domain typos fixed", sum(1 for p in pairs if p[1] and p[1].startswith("fixed"))))
    if "phone" in cols:
        pairs = out[cols["phone"]].map(lambda v: clean_phone(v, country_code))
        out[cols["phone"]] = pairs.map(lambda p: p[0])
        for i, p in pairs.items():
            if p[1]:
                notes[i].append(p[1])

    # Missing name?
    name_cols = [cols[r] for r in ("name", "first", "last") if r in cols]
    if name_cols:
        for i in out.index:
            if all(is_blank(out.at[i, c]) for c in name_cols):
                notes[i].append("no name")
    # No way to contact?
    reach = [cols[r] for r in ("email", "phone") if r in cols]
    if reach:
        for i in out.index:
            if all(is_blank(out.at[i, c]) for c in reach):
                notes[i].append("no email or phone")

    # Merge duplicates: same email or same valid phone = same person. Keep the first row,
    # fill its blanks from the duplicate, and list what was merged.
    email_col, phone_col = cols.get("email"), cols.get("phone")
    key_owner, keep, merged_rows = {}, [], []
    data_cols = [c for c in out.columns if c != "Original Row"]
    for i in out.index:
        keys = []
        if email_col and not is_blank(out.at[i, email_col]) and EMAIL_RE.match(str(out.at[i, email_col])):
            keys.append(("e", str(out.at[i, email_col]).lower()))
        if phone_col and not is_blank(out.at[i, phone_col]) and re.fullmatch(r"\+65 \d{4} \d{4}", str(out.at[i, phone_col])):
            keys.append(("p", str(out.at[i, phone_col])))
        hit = next((k for k in keys if k in key_owner), None)
        owner = key_owner[hit] if hit else None
        if owner is None:
            keep.append(i)
            for k in keys:
                key_owner[k] = i
        else:
            for c in data_cols:                       # fill blanks of the kept row
                if is_blank(out.at[owner, c]) and not is_blank(out.at[i, c]):
                    out.at[owner, c] = out.at[i, c]
            for k in keys:
                key_owner.setdefault(k, owner)
            merged_rows.append({"Merged Into Row": int(out.at[owner, "Original Row"]),
                                "Duplicate Row": int(out.at[i, "Original Row"]),
                                "Matched On": "email" if hit[0] == "e" else "phone",
                                **{c: out.at[i, c] for c in data_cols}})
            notes[owner] += [n for n in notes[i] if n not in notes[owner]]
            fixes[owner] += [n for n in fixes[i] if n not in fixes[owner]]
    clean = out.loc[keep].copy()
    log.append(("Duplicate contacts merged (same email or phone)", len(merged_rows)))

    review = clean[[bool(notes[i] or fixes[i]) for i in clean.index]].copy()
    review.insert(1, "Needs Attention", ["; ".join(notes[i]) for i in review.index])
    review.insert(2, "Auto-fixed (please glance)", ["; ".join(fixes[i]) for i in review.index])
    log.append(("Contacts needing a human look", sum(1 for i in clean.index if notes[i])))
    log.append(("Contacts with automatic fixes to double-check", sum(1 for i in clean.index if fixes[i] and not notes[i])))
    log.append(("Contacts in clean list", len(clean)))
    return {"clean": clean.drop(columns="Original Row").reset_index(drop=True), "review": review.reset_index(drop=True),
            "merged": pd.DataFrame(merged_rows), "log": log, "columns": cols}


def add_arguments(p):
    p.add_argument("input", help="Contact list (.csv or .xlsx)")
    p.add_argument("-o", "--output", help="Output file (default: <input>_clean.xlsx)")
    p.add_argument("--sheet", help="Sheet name (Excel files only)")
    p.add_argument("--country-code", default="65", help="Phone country code (default 65 = Singapore)")
    p.add_argument("--also-csv", action="store_true", help="Also write the clean list as a CSV for importing")


def run(args):
    df, _, first_row = read_table(args.input, args.sheet)
    result = clean_contacts(df, args.country_code, first_row)
    output = args.output or f"{Path(args.input).stem}_clean.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Clean Contacts"
    write_table(ws, result["clean"])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    autosize(ws)
    for name, frame in (("Needs Review", result["review"]), ("Duplicates Merged", result["merged"])):
        if not frame.empty:
            ws = wb.create_sheet(name)
            write_table(ws, frame)
            autosize(ws)
    add_log_sheet(wb, result["log"], "Cleaning Log")
    save_workbook(wb, output)
    if args.also_csv:
        result["clean"].to_csv(Path(output).with_suffix(".csv"), index=False)

    print(f"Cleaned {args.input}:")
    for step, detail in result["log"]:
        print(f"  - {step}: {detail}")
    print(f"Saved to {output}")
    return output
