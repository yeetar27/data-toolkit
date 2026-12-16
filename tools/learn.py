"""learn: turn the 'Your category' column of a finished report into saved rules.

In a report, open the 'Uncategorised' sheet, type a category next to each merchant you want labelled,
and save the file. The watcher (or this command) adds one line per merchant to my_rules.csv, so
from then on every statement labels that merchant by itself.

    python toolkit.py learn "Statement Inbox/Reports/nov_report.xlsx"

In the 'Your category' column:
  - pick a category from the drop-down list (or type its name), or
  - type  +Pets  (a plus sign first) to create a brand-new category called Pets.
The 'Keyword' column is the piece of the description that identifies the merchant. Edit it if you like.
"""
import csv
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
MY_RULES = ROOT / "my_rules.csv"
SHEET = "Uncategorised"
KEYWORD_HEADER, CATEGORY_HEADER = "Keyword", "Your category"

# Generic words banks put in front of the merchant name. Dropped when suggesting a keyword.
NOISE_PREFIXES = sorted([
    "debit card transaction", "point-of-sale transaction", "point of sale", "pos purchase",
    "nets qr payment", "nets qr", "nets payment", "nets", "card transaction", "card purchase",
    "purchase", "paynow transfer", "paynow", "fast payment", "fast transfer", "giro payment",
    "giro", "bill payment", "funds transfer", "ibanking",
], key=len, reverse=True)
TAIL_WORDS = {"sg", "sgp", "singapore", "pte", "ltd", "llp", "inc", "co", "corp"}
TOKEN = re.compile(r"[a-z]+(?:['&][a-z]+)*")
MAX_WORDS = 3


def suggest_keyword(description):
    """The short piece of a description that names the merchant, e.g. 'guzman y gomez'."""
    text = " ".join(str(description).lower().split())
    original = text
    stripped = True
    while stripped:
        stripped = False
        for prefix in NOISE_PREFIXES:
            if text == prefix:
                break
            if text.startswith(prefix + " "):
                rest = text[len(prefix):].lstrip(" -:*/")
                if rest:
                    text, stripped = rest, True
                    break
    for candidate in (text, original):
        tokens = list(TOKEN.finditer(candidate))[:MAX_WORDS]
        while len(tokens) > 1 and tokens[-1].group() in TAIL_WORDS:
            tokens.pop()
        if tokens:
            return candidate[tokens[0].start():tokens[-1].end()]
    return original[:20].strip()


def group_uncategorised(df):
    """One row per merchant for the Uncategorised sheet: Keyword, Times, Total, Example."""
    unc = df[df["Category"] == "Uncategorised"].copy()
    unc["Keyword"] = unc["Description"].map(suggest_keyword)
    out = (unc.groupby("Keyword").agg(Times=("Spend", "size"), Total=("Spend", "sum"),
                                      Example=("Description", "first"))
           .sort_values("Total", ascending=False).head(40).reset_index())
    out["Total"] = out["Total"].round(2)
    return out


def known_categories(rules_files=None):
    """{lowercase name: proper name} of every category the rules use."""
    from . import finance
    files = rules_files if rules_files is not None else finance.default_rule_files()
    found = {}
    for _, category, _ in finance.load_rules(*files):
        found.setdefault(category.lower(), category)
    found.pop("uncategorised", None)
    return found


def existing_keywords(path):
    """{keyword: category} already saved in a rules file."""
    result = {}
    if Path(path).exists():
        with open(path, newline="", encoding="utf-8-sig") as f:
            lines = [ln for ln in f if ln.strip() and not ln.lstrip().startswith("#")]
        for row in csv.reader(lines):
            if len(row) >= 2 and row[0].strip().lower() != "keyword":
                result.setdefault(" ".join(row[0].lower().split()), row[1].strip())
    return result


def read_report(path):
    """Rows the user filled in on the Uncategorised sheet: [{keyword, category, example}]."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        if SHEET not in wb.sheetnames:
            return []
        rows = list(wb[SHEET].iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        return []
    header = [str(h or "").strip().lower() for h in rows[0]]
    if KEYWORD_HEADER.lower() not in header or CATEGORY_HEADER.lower() not in header:
        return []
    ki, ci = header.index(KEYWORD_HEADER.lower()), header.index(CATEGORY_HEADER.lower())
    ei = header.index("example") if "example" in header else None
    filled = []
    for row in rows[1:]:
        category = row[ci] if ci < len(row) else None
        if category is None or not str(category).strip():
            continue
        keyword = row[ki] if ki < len(row) else None
        example = row[ei] if ei is not None and ei < len(row) else None
        filled.append({"keyword": "" if keyword is None else str(keyword),
                       "category": str(category).strip(),
                       "example": "" if example is None else str(example)})
    return filled


def make_rules(entries, existing, known):
    """Check what the user typed. Returns (new_rules, problems); never changes any file."""
    from . import finance
    new_rules, problems = [], []
    existing = dict(existing)
    for entry in entries:
        keyword = " ".join(entry["keyword"].lower().split())
        typed = entry["category"].strip()
        if not keyword:
            problems.append(f"A row has a category ('{typed}') but an empty Keyword, so I skipped it.")
            continue
        creating = typed.startswith("+")
        name = typed[1:].strip() if creating else typed
        if not name or "\n" in name or len(name) > 40:
            problems.append(f"'{typed}' is not a usable category name (keyword '{keyword}').")
            continue
        if name.lower() == "uncategorised":
            continue                                        # leaving it as Uncategorised is a no-op
        category = known.get(name.lower())
        if category is None:
            if not creating:
                problems.append(
                    f"'{name}' is not a category I know (keyword '{keyword}'). Pick one from the drop-down list, "
                    f"or type +{name} to create it as a new category.")
                continue
            category = name
        if category in finance.POSITIVE_ONLY:
            problems.append(f"'{category}' is only for money coming IN, so it cannot label spending "
                            f"(keyword '{keyword}'). Choose another category.")
            continue
        example = " ".join(entry["example"].lower().split())
        if example and not re.search(finance.keyword_pattern(keyword), example):
            problems.append(f"The keyword '{keyword}' does not appear in the example '{entry['example']}', so I "
                            "skipped it. Put a piece of the merchant's name in the Keyword column.")
            continue
        saved = existing.get(keyword)
        if saved is not None:
            if saved.lower() != category.lower():
                problems.append(f"'{keyword}' is already a rule for '{saved}'. Edit my_rules.csv if you want to change it.")
            continue
        existing[keyword] = category
        known.setdefault(category.lower(), category)
        new_rules.append((keyword, category))
    return new_rules, problems


def append_rules(path, rules):
    """Add lines to my_rules.csv (creates it if needed). Raises PermissionError if it is open in Excel."""
    path = Path(path)
    text = ""
    if path.exists():
        with open(path, encoding="utf-8-sig") as f:
            text = f.read()
    with open(path, "a", newline="", encoding="utf-8") as f:
        if not text:
            f.write("# keyword,category[,out or in]\r\n")
        elif not text.endswith("\n"):
            f.write("\r\n")
        writer = csv.writer(f, lineterminator="\r\n")
        for keyword, category in rules:
            writer.writerow([keyword, category])


def learn_from_report(report, rules_path=None, rules_files=None):
    """Read one report and save any categories the user typed. Returns (new_rules, problems)."""
    rules_path = Path(rules_path) if rules_path else MY_RULES
    entries = read_report(report)
    if not entries:
        return [], []
    new_rules, problems = make_rules(entries, existing_keywords(rules_path), known_categories(rules_files))
    if new_rules:
        append_rules(rules_path, new_rules)
    return new_rules, problems


# --------------------------------------------------------------------------
# Command line:  python toolkit.py learn report.xlsx
# --------------------------------------------------------------------------

def add_arguments(p):
    p.add_argument("reports", nargs="+", help="Finished finance report(s) (.xlsx) where you filled in 'Your category'")


def run(args):
    import sys
    total = 0
    for report in args.reports:
        if not Path(report).exists():
            sys.exit(f"I can't find '{report}'. Check the name, or drag the file into the window.")
        try:
            new_rules, problems = learn_from_report(report)
        except PermissionError:
            sys.exit("my_rules.csv is open in another program (probably Excel). Close it and run this again.")
        for keyword, category in new_rules:
            print(f"  Saved rule: {keyword}  ->  {category}")
        for problem in problems:
            print(f"  Skipped: {problem}")
        total += len(new_rules)
    if total:
        print(f"{total} new rule(s) saved in my_rules.csv. Run your statement again (or let the watcher rebuild) to see them applied.")
    else:
        print("No new rules saved. Type a category in the 'Your category' column of the Uncategorised sheet, save, and run this again.")
