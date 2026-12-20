"""Tests for every tool. Run with:  python -m pytest"""
import io
import os
import shutil
import subprocess
import sys
import time
import types
from pathlib import Path

import pandas as pd
import pytest

import make_sample_data as sample
from tools import clean, common, contacts, files, finance, learn, merge, payout, pdfstatement, supplier, watch
import toolkit

ROOT = Path(__file__).resolve().parent.parent
RULES = ROOT / "rules" / "categories.csv"


@pytest.fixture(scope="module")
def data(tmp_path_factory):
    out = tmp_path_factory.mktemp("sample")
    tx = sample.make_all(out)
    return out, tx


# ======================================================================
# common helpers
# ======================================================================

@pytest.mark.parametrize("text,expected", [
    ("1,200.50", 1200.5), ("$45.00", 45.0), ("S$ 3.20", 3.2), ("-12.30", -12.3), ("(45.00)", -45.0),
    ("12.30 DR", -12.3), ("12.30 CR", 12.3), ("45.00-", -45.0), ("", None), ("n/a", None),
])
def test_parse_amount(text, expected):
    assert common.parse_amount(text) == expected


@pytest.mark.parametrize("text,expected", [
    ("$1,200.50", 1200.5), ("S$4.5", 4.5), ("12 pcs", 12.0), ("(5.00)", -5.0), ("7", 7.0),
    ("Level 3", None), ("2026-11-03", None), ("abc", None), ("91234567 ext 2", None),
])
def test_strict_number_only_accepts_real_numbers(text, expected):
    assert common.parse_number_strict(text) == expected


def test_dates():
    assert common.parse_date("03/11/2026") == pd.Timestamp(2026, 11, 3)            # day first (Singapore)
    assert common.parse_date("03/11/2026", day_first=False) == pd.Timestamp(2026, 3, 11)
    assert common.parse_date("2026-03-11") == pd.Timestamp(2026, 3, 11)            # ISO stays year-month-day
    assert common.parse_date("3 Nov 2026") == pd.Timestamp(2026, 11, 3)
    assert common.parse_date("03-Nov-26") == pd.Timestamp(2026, 11, 3)
    assert pd.isna(common.parse_date("TOTAL"))


def test_looks_like_date_is_not_fooled_by_words():
    assert not any(common.looks_like_date(v) for v in ["May", "Level 3", "1.5", "hello", "12345", ""])
    assert all(common.looks_like_date(v) for v in ["03/11/2026", "2026-11-03", "3 Nov 2026", "Nov 3, 2026"])


def test_unify_case_only_merges_same_words():
    s = pd.Series(["KOPI", "kopi", "Kopi", "Teh", "teh", "Milo"], dtype=object)
    new, changed = common.unify_case(s)
    assert set(new) == {"Kopi", "Teh", "Milo"}
    assert changed == 3


# ======================================================================
# finance
# ======================================================================

def test_column_detection():
    cols = finance.detect_columns(["Transaction Date", "Transaction Details", "Withdrawals", "Deposits", "Balance"])
    assert cols == {"debit": 2, "credit": 3, "date": 0, "description": 1}
    assert finance.detect_columns(["Date", "Description", "Amount", "Balance"]) == {"amount": 2, "date": 0, "description": 1}
    assert "credit" not in finance.detect_columns(["Date", "Description", "Amount"])   # 'cr' inside 'description'


@pytest.fixture(scope="module")
def rules():
    return finance.load_rules(RULES)


@pytest.mark.parametrize("desc,amount,expected", [
    ("FAST PAYMENT TO LANDLORD RENT", -1100, "Rent & Housing"),
    ("PAYNOW TO PARENTS", -50, "Uncategorised"),                 # 'rent' inside 'parents' must NOT match
    ("GRABFOOD *ORDER", -20, "Food & Dining"),                   # specific before generic 'grab'
    ("GRAB* RIDE", -9, "Transport"),
    ("NTUC INCOME INSURANCE", -85, "Insurance"),                 # specific NTUC brands before 'ntuc'
    ("NTUC FAIRPRICE XTRA", -40, "Groceries"),
    ("FIVERR PAYOUT", 120, "Income"),                            # money in
    ("FIVERR.COM ORDER 123", -25, "Business & Software"),        # same keyword, money out
    ("INTEREST CHARGED", -12, "Fees & Charges"),
    ("INTEREST", 1.5, "Income"),
    ("CAR RENTAL HERTZ", -80, "Transport"),                      # before the generic 'rent'
    ("FINE DINING RESTAURANT", -90, "Food & Dining"),
    ("ANYTIME FITNESS MEMBERSHIP", -60, "Fitness"),              # beats generic 'membership'
    ("EZ-LINK TOP UP", -20, "Transport"),                        # beats generic 'top up'
    ("DBS PAYLAH TOP UP", -50, "Transfer"),
    ("SHOPEE REFUND", 18.9, "Refund"),
    ("SOMEONE PAID YOU", 50, "Other Income"),
    ("MOOMOO SG", -1000, "Savings & Investments"),
    ("RANDOM SHOP PTE LTD", -10, "Uncategorised"),
])
def test_categorise(rules, desc, amount, expected):
    assert finance.categorise(desc, amount, rules) == expected


def test_rules_file_is_big_and_has_no_blank_categories():
    df = pd.read_csv(RULES, comment="#")
    assert len(df) > 900
    assert df["category"].notna().all() and df["keyword"].notna().all()
    assert df["category"].nunique() >= 20


def test_my_rules_override_built_in(tmp_path, rules):
    mine = tmp_path / "my_rules.csv"
    mine.write_text("keyword,category\nkoufu,Lunch Club\n")
    both = finance.load_rules(mine, RULES)
    assert finance.categorise("KOUFU FOOD COURT", -5, both) == "Lunch Club"
    assert finance.categorise("KOUFU FOOD COURT", -5, rules) == "Food & Dining"


@pytest.mark.parametrize("name", ["bank_a_single_amount.csv", "bank_b_debit_credit.csv", "card_c_purchases_positive.csv"])
def test_three_bank_layouts_give_the_same_correct_totals(data, rules, name):
    out, tx = data
    df, _ = finance.load_statement(out / name)
    df = finance.enrich(df, rules)
    assert len(df) == len(tx)
    assert round(df.loc[df.Amount > 0, "Amount"].sum(), 2) == round(sum(a for *_, a in tx if a > 0), 2)
    assert round(df.loc[df.Amount < 0, "Amount"].sum(), 2) == round(sum(a for *_, a in tx if a < 0), 2)
    salary = sum(a for _, d, a in tx if d.startswith("SALARY"))
    transfers = -sum(a for _, d, a in tx if "OWN ACCOUNT" in d)
    refund = sum(a for _, d, a in tx if "REFUND" in d)
    money_out = -sum(a for *_, a in tx if a < 0)
    assert round(df["Income"].sum(), 2) == round(salary, 2)
    assert round(df["Spend"].sum(), 2) == round(money_out - transfers - refund, 2)
    assert (df["Category"] == "Uncategorised").sum() == 6          # the 2 made-up merchants x 3 months


def test_duplicates_flagged_not_removed(data):
    out, tx = data
    df, _ = finance.load_statement(out / "bank_a_single_amount.csv")
    assert finance.find_possible_duplicates(df) == 3
    assert len(df) == len(tx)


def test_overlapping_statements_are_counted_once(tmp_path, data):
    _, tx = data
    a, b = tmp_path / "a", tmp_path / "b"
    a.mkdir(); b.mkdir()
    sample.write_bank_a(tx[:50], a)
    sample.write_bank_a(tx[30:], b)                 # 20 transactions appear in both files
    df, log = finance.load_many([a / "bank_a_single_amount.csv", b / "bank_a_single_amount.csv"])
    assert len(df) == len(tx)
    assert dict(log)["Overlapping rows across files counted once"] == 20
    assert round(df["Amount"].sum(), 2) == round(sum(a for *_, a in tx), 2)


def test_budget_vs_actual(data, rules, tmp_path):
    out, _ = data
    df, _ = finance.load_statement(out / "bank_a_single_amount.csv")
    df = finance.enrich(df, rules)
    bva, months = finance.budget_vs_actual(df, finance.load_budget(out / "budget.csv"))
    assert months == 3
    row = bva.set_index("Category").loc["Groceries"]
    assert row["Budget for Period"] == 540 and row["Status"] == "OVER budget"
    assert bva.set_index("Category").loc["Food & Dining", "Status"] == "Within budget"
    assert bva.iloc[0]["Status"] == "OVER budget"           # worst first


def test_finance_cli_builds_all_sheets(data, tmp_path):
    out, _ = data
    report = tmp_path / "r.xlsx"
    toolkit.main(["finance", str(out / "bank_b_debit_credit.csv"), "--budget", str(out / "budget.csv"),
                  "-o", str(report)])
    sheets = pd.read_excel(report, sheet_name=None)
    assert {"Summary", "By Category", "Budget vs Actual", "Category by Month", "Top Expenses",
            "Uncategorised", "Transactions", "Notes"} <= set(sheets)


def test_month_filter(data, tmp_path):
    out, _ = data
    report = tmp_path / "oct.xlsx"
    toolkit.main(["finance", str(out / "bank_a_single_amount.csv"), "--month", "2026-10", "-o", str(report)])
    tx = pd.read_excel(report, sheet_name="Transactions")
    assert pd.to_datetime(tx["Date"]).dt.strftime("%Y-%m").unique().tolist() == ["2026-10"]


# ======================================================================
# clean
# ======================================================================

def test_type_inference_protects_ids_and_words():
    s = lambda *v: pd.Series(list(v), dtype=object)
    assert clean.infer_type(s("91234567", "81234567", "98765432"), "Mobile") == "text"      # phone-like
    assert clean.infer_type(s("0123", "0456", "0789"), "Code") == "text"                    # leading zeros
    assert clean.infer_type(s("Level 3", "Level 4", "Level 1"), "Grade") == "text"
    assert clean.infer_type(s("$1.50", "2", "3 pcs"), "Price") == "number"
    assert clean.infer_type(s("03/11/2026", "2026-11-04", "5 Nov 2026"), "When") == "date"
    assert clean.infer_type(s(None, None), "Empty") == "empty"


def test_clean_messy_sales_and_nothing_is_lost(data):
    out, _ = data
    df, _, first_row = common.read_table(out / "messy_sales.xlsx")
    n = len(df)
    result = clean.clean_dataframe(df, first_row=first_row, drop_missing=["Qty"])
    clean_df, removed, types = result["clean"], result["removed"], result["types"]
    log = dict(result["log"])

    assert types == {"Date": "date", "Item": "text", "Category": "text",
                     "Unit Price": "number", "Qty": "number", "Staff": "text"}
    # every row is either kept, removed (with a reason) or was a blank line
    assert len(clean_df) + len(removed) + log["Blank rows removed"] == n
    assert set(clean_df["Item"]) == set(sample.PRODUCTS)                       # 8 tidy item names
    assert set(clean_df["Category"]) == {"Drinks", "Food", "Breakfast"}
    assert set(clean_df["Staff"]) == set(sample.STAFF)
    assert clean_df["Qty"].notna().all() and clean_df["Qty"].between(1, 12).all()
    # prices are real numbers that match the price list
    for item, price in zip(clean_df["Item"], clean_df["Unit Price"]):
        assert pd.isna(price) or abs(price - sample.PRODUCTS[item][1]) < 1e-9
    assert set(removed["Reason"]) <= {"Exact duplicate of an earlier row", "Missing a required value (Qty)"}


def test_calc_column_and_group_summary_use_correct_maths(data, tmp_path):
    out, _ = data
    report = tmp_path / "c.xlsx"
    toolkit.main(["clean", str(out / "messy_sales.xlsx"), "-o", str(report), "--calc", "Revenue=Unit Price*Qty",
                  "--group-by", "Category", "--drop-missing", "Qty"])
    sheets = pd.read_excel(report, sheet_name=None)
    cd = sheets["Clean Data"]
    expected = (cd["Unit Price"] * cd["Qty"]).round(2)
    assert ((cd["Revenue"] - expected).abs() < 0.01).all() or cd["Revenue"].isna().sum() == cd["Unit Price"].isna().sum()
    g = sheets["Group Summary"].set_index("Category")
    assert "Unit Price (average)" in g.columns and "Revenue (total)" in g.columns   # prices averaged, not summed
    assert round(g["Revenue (total)"].sum(), 2) == round(cd["Revenue"].sum(), 2)
    assert g["Rows"].sum() == len(cd)


def test_clean_flags_unreadable_values_instead_of_guessing():
    df = pd.DataFrame({"Item": ["a", "b", "c", "d", "e"],
                       "Price": ["$1.00", "2.50", "oops", "4", "5"]}, dtype=object)
    result = clean.clean_dataframe(df, first_row=2)
    assert result["types"]["Price"] == "number"
    review = result["review"]
    assert len(review) == 1 and review.iloc[0]["Original Value"] == "oops" and review.iloc[0]["Original Row"] == 4


def test_whole_number_columns_stay_whole_with_blanks():
    df = pd.DataFrame({"Item": list("abcde"), "Qty": ["1", "2", "", "4 pcs", "5"]}, dtype=object)
    result = clean.clean_dataframe(df, first_row=2)
    qty = [v for v in result["clean"]["Qty"] if not pd.isna(v)]
    assert qty == [1, 2, 4, 5] and all(isinstance(v, int) for v in qty)
    assert result["review"].empty                            # a blank is not an error


def test_clean_bad_arguments_give_helpful_errors(data):
    out, _ = data
    with pytest.raises(SystemExit) as e:
        toolkit.main(["clean", str(out / "messy_sales.xlsx"), "--group-by", "Nope"])
    assert "Columns are" in str(e.value)


# ======================================================================
# merge
# ======================================================================

def test_merge_matches_headers_ignoring_case_and_underscores(data, tmp_path):
    out, _ = data
    paths = sorted(str(p) for p in out.glob("sales_2026_*.csv"))
    merged, summary, colmap, log = merge.merge_tables(paths)
    assert len(merged) == 75 and summary["Rows"].tolist() == [25, 25, 25]
    assert list(merged.columns) == ["Source File", "Date", "Item", "Unit Price", "Qty", "Branch", "Notes"]
    assert colmap.set_index("Column").loc["Notes", "sales_2026_09.csv"] == "MISSING"
    assert merged["Source File"].nunique() == 3


def test_merge_cli_with_clean_and_group(data, tmp_path):
    out, _ = data
    report = tmp_path / "m.xlsx"
    toolkit.main(["merge", str(out / "sales_2026_*.csv"), "--clean", "--group-by", "Branch", "-o", str(report)])
    sheets = pd.read_excel(report, sheet_name=None)
    assert {"Clean Data", "Group Summary", "Files Merged", "Column Match"} <= set(sheets)
    assert set(sheets["Clean Data"]["Branch"]) == {"Tampines", "Jurong", "Bishan"}      # 'tampines' unified


def test_merge_needs_two_files(data):
    out, _ = data
    with pytest.raises(SystemExit):
        toolkit.main(["merge", str(out / "sales_2026_09.csv")])


# ======================================================================
# contacts
# ======================================================================

@pytest.mark.parametrize("raw,expected,has_note", [
    ("9123 4567", "+65 9123 4567", False),
    ("+65 9123-4567", "+65 9123 4567", False),
    ("6591234568", "+65 9123 4568", False),
    ("(65) 8123 4567", "+65 8123 4567", False),
    ("12345", "12345", True),                      # not a Singapore number: kept, flagged
    ("+60 12-345 6789", "+60123456789", True),     # foreign: kept, flagged
    ("", None, False),
])
def test_phone_cleaning(raw, expected, has_note):
    phone, note = contacts.clean_phone(raw)
    assert phone == expected and bool(note) == has_note


@pytest.mark.parametrize("raw,expected,note", [
    ("  WEIMING.TAN@GMAIL.COM ", "weiming.tan@gmail.com", False),
    ("a@gmial.com", "a@gmail.com", True),
    ("raj.kumar@", "raj.kumar@", True),
])
def test_email_cleaning(raw, expected, note):
    email, n = contacts.clean_email(raw)
    assert email == expected and bool(n) == note


def test_contacts_merge_duplicates_and_report_correct_rows(data):
    out, _ = data
    df, _, first_row = common.read_table(out / "messy_contacts.csv")
    r = contacts.clean_contacts(df, first_row=first_row)
    clean_df, merged, review = r["clean"], r["merged"], r["review"]
    assert len(clean_df) == 8 and len(merged) == 2
    ben = clean_df[clean_df["Full Name"] == "Ben Lim"].iloc[0]
    assert ben["Mobile"] == "+65 8000 1234" and ben["Company"] == "Lim Pte Ltd"     # blanks filled from the duplicate
    assert "Tan Wei Ming" in set(clean_df["Full Name"])
    assert review[review["Full Name"] == "Nur Aisyah"]["Original Row"].iloc[0] == 12              # real sheet row
    assert "no name" in " ".join(review["Needs Attention"].fillna(""))


# ======================================================================
# files
# ======================================================================

@pytest.fixture
def messy(tmp_path):
    return sample.make_messy_folder(tmp_path / "Downloads")


def snapshot(folder):
    return sorted(str(p.relative_to(folder)) for p in Path(folder).rglob("*") if p.is_file())


def test_files_preview_moves_nothing(messy):
    before = snapshot(messy)
    toolkit.main(["files", str(messy)])
    assert snapshot(messy) == before


def test_files_apply_then_undo_restores_everything(messy):
    before = snapshot(messy)
    toolkit.main(["files", str(messy), "--apply"])
    after = snapshot(messy)
    assert "Images/holiday1.jpg" in after and "Images/holiday2.PNG" in after
    assert "Spreadsheets/budget.xlsx" in after and "Other/random.xyz" in after
    assert "unfinished.crdownload" in after                                # half-finished downloads are left alone
    assert (messy / files.LOG_NAME).exists()
    toolkit.main(["files", str(messy), "--undo"])
    assert snapshot(messy) == before
    assert not (messy / "Images").exists()                                 # empty folders removed
    assert not (messy / files.LOG_NAME).exists()


def test_files_never_overwrite(messy):
    (messy / "Documents").mkdir()
    (messy / "Documents" / "report.pdf").write_text("ORIGINAL, DO NOT LOSE")
    toolkit.main(["files", str(messy), "--apply"])
    assert (messy / "Documents" / "report.pdf").read_text() == "ORIGINAL, DO NOT LOSE"
    assert (messy / "Documents" / "report (2).pdf").exists() or (messy / "Documents" / "report (1).pdf").exists()
    toolkit.main(["files", str(messy), "--undo"])
    assert (messy / "report.pdf").read_text() == "fake report.pdf"


def test_files_by_date(messy):
    toolkit.main(["files", str(messy), "--by", "date", "--apply"])
    top = {p.name for p in messy.iterdir() if p.is_dir()}
    assert top and all(len(n) == 7 and n[4] == "-" for n in top)           # e.g. 2026-10


def test_files_refuses_dangerous_folders(tmp_path):
    for bad in (Path.home(), Path("/"), Path("/usr/lib")):
        with pytest.raises(SystemExit):
            files.check_safe_folder(bad)
    with pytest.raises(SystemExit):
        files.check_safe_folder(tmp_path / "does-not-exist")


def test_undo_skips_files_you_moved_yourself(messy):
    toolkit.main(["files", str(messy), "--apply"])
    (messy / "Images" / "holiday1.jpg").unlink()                           # you deleted one
    toolkit.main(["files", str(messy), "--undo"])
    assert (messy / "holiday2.PNG").exists() and not (messy / "holiday1.jpg").exists()


# ======================================================================
# the command line itself
# ======================================================================

def test_every_tool_has_help():
    for tool in ["finance", "clean", "merge", "contacts", "files"]:
        with pytest.raises(SystemExit) as e:
            toolkit.main([tool, "--help"])
        assert e.value.code == 0


def test_demo_runs_end_to_end(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    toolkit.main(["demo"])
    names = {p.name for p in (tmp_path / "demo_output").glob("*.xlsx")}
    expected = {"finance_report.xlsx", "sales_clean.xlsx", "sales_merged.xlsx", "contacts_clean.xlsx",
                "payout_report.xlsx", "supplier_report.xlsx"}
    assert expected <= names <= expected | {"finance_report_from_pdf.xlsx"}


# ---------------------------------------------------------------------------
# PDF statements (need the optional reportlab + pdfplumber libraries)
# ---------------------------------------------------------------------------

def _pdf_libs():
    pytest.importorskip("reportlab")
    pytest.importorskip("pdfplumber")


@pytest.fixture
def pdf_dir(tmp_path):
    _pdf_libs()
    import make_sample_data
    tx = make_sample_data.make_transactions()
    make_sample_data.write_pdf_account(tx, tmp_path)
    make_sample_data.write_pdf_card(tx, tmp_path)
    return tmp_path, tx


@pytest.mark.parametrize("name", ["bank_pdf_account.pdf", "card_pdf.pdf"])
def test_pdf_statements_give_same_totals_as_csv(pdf_dir, name):
    folder, tx = pdf_dir
    df, _ = finance.load_many([str(folder / name)])
    assert len(df) == len(tx) == 76
    enriched = finance.enrich(df, finance.load_rules(RULES))
    monthly = finance.summarise(enriched)[0]
    assert round(monthly["Income"].sum(), 2) == 9600.00
    assert round(monthly["Spending"].sum(), 2) == 5136.68


def test_pdf_account_running_balance_is_checked(pdf_dir):
    from tools import pdfstatement
    grid = pdfstatement.read_pdf_grid(pdf_dir[0] / "bank_pdf_account.pdf")
    assert grid.attrs["warnings"] == []
    assert any("adds up" in n for n in grid.attrs["notes"])


def test_pdf_wrapped_description_is_joined(pdf_dir):
    from tools import pdfstatement
    grid = pdfstatement.read_pdf_grid(pdf_dir[0] / "bank_pdf_account.pdf")
    assert "FAST PAYMENT TO LANDLORD RENT" in set(grid[1])


def test_pdf_wrong_balance_is_flagged(tmp_path):
    _pdf_libs()
    import datetime as dt
    import make_sample_data
    from tools import pdfstatement
    tx = [(dt.date(2026, 9, 1), "KOUFU", -5.0), (dt.date(2026, 9, 2), "SALARY", 100.0)]
    make_sample_data.write_pdf_account(tx, tmp_path)
    # reading the genuine file is clean; a doctored balance must be caught by the same check
    grid = pdfstatement.read_pdf_grid(tmp_path / "bank_pdf_account.pdf")
    assert grid.attrs["warnings"] == []
    original = pdfstatement._read_with_columns

    def tampered(pages):
        rows, opening = original(pages)
        rows[1]["numbers"]["balance"] += 1.00
        return rows, opening
    pdfstatement._read_with_columns = tampered
    try:
        grid = pdfstatement.read_pdf_grid(tmp_path / "bank_pdf_account.pdf")
    finally:
        pdfstatement._read_with_columns = original
    assert grid.attrs["warnings"]


def test_pdf_without_header_uses_text_mode(tmp_path):
    _pdf_libs()
    import make_sample_data
    from tools import pdfstatement
    tx = make_sample_data.make_transactions()[:8]
    make_sample_data.write_pdf_card(tx, tmp_path, "noheader.pdf", header=False)
    grid = pdfstatement.read_pdf_grid(tmp_path / "noheader.pdf")
    assert len(grid) - 1 == 8
    assert any("text lines" in n for n in grid.attrs["notes"])


def test_pdf_dates_without_year_roll_back_across_new_year(tmp_path):
    _pdf_libs()
    import datetime as dt
    import make_sample_data
    from tools import pdfstatement
    tx = [(dt.date(2026, 12, 28), "KOUFU", -5.0), (dt.date(2027, 1, 3), "NETFLIX", -15.98)]
    make_sample_data.write_pdf_card(tx, tmp_path, "jan.pdf", statement_date="15 Jan 2027")
    grid = pdfstatement.read_pdf_grid(tmp_path / "jan.pdf")
    assert grid[0].tolist()[1:] == ["28 DEC 2026", "03 JAN 2027"]


def test_pdf_year_option_is_used_when_no_statement_date(tmp_path):
    _pdf_libs()
    import datetime as dt
    import make_sample_data
    from tools import pdfstatement
    make_sample_data.write_pdf_card([(dt.date(2025, 3, 4), "KOUFU", -5.0)], tmp_path, "x.pdf", statement_date="n/a")
    pdfstatement.OPTIONS["year"] = 2025
    try:
        grid = pdfstatement.read_pdf_grid(tmp_path / "x.pdf")
    finally:
        pdfstatement.OPTIONS["year"] = None
    assert grid[0].tolist()[1] == "04 MAR 2025"


def test_pdf_with_no_text_gives_clear_message(tmp_path):
    _pdf_libs()
    from reportlab.pdfgen import canvas
    from tools import pdfstatement
    c = canvas.Canvas(str(tmp_path / "scan.pdf"))
    c.rect(50, 50, 100, 100)
    c.save()
    with pytest.raises(SystemExit) as e:
        pdfstatement.read_pdf_grid(tmp_path / "scan.pdf")
    assert "scan" in str(e.value)


def test_pdf_password_protected_needs_terminal(tmp_path):
    _pdf_libs()
    import make_sample_data
    from tools import pdfstatement
    make_sample_data.write_pdf_account(make_sample_data.make_transactions()[:5], tmp_path, "locked.pdf", encrypt="pw123")
    with pytest.raises(SystemExit) as e:
        pdfstatement.read_pdf_grid(tmp_path / "locked.pdf")      # pytest has no terminal attached
    assert "password" in str(e.value)


def test_pdf_password_is_prompted_and_retried(tmp_path, monkeypatch):
    _pdf_libs()
    import make_sample_data
    from tools import pdfstatement
    make_sample_data.write_pdf_account(make_sample_data.make_transactions()[:5], tmp_path, "locked.pdf", encrypt="pw123")
    answers = iter(["wrong", "pw123"])
    monkeypatch.setattr(pdfstatement.sys.stdin, "isatty", lambda: True)
    monkeypatch.setattr(pdfstatement.getpass, "getpass", lambda prompt: next(answers))
    grid = pdfstatement.read_pdf_grid(tmp_path / "locked.pdf")
    assert len(grid) - 1 == 5


def test_not_a_pdf_gives_clear_message(tmp_path):
    _pdf_libs()
    from tools import pdfstatement
    (tmp_path / "fake.pdf").write_text("hello")
    with pytest.raises(SystemExit) as e:
        pdfstatement.read_pdf_grid(tmp_path / "fake.pdf")
    assert "PDF" in str(e.value)


def test_demo_includes_pdf_report_when_libraries_present(tmp_path, monkeypatch):
    _pdf_libs()
    monkeypatch.chdir(tmp_path)
    toolkit.main(["demo"])
    assert (tmp_path / "demo_output" / "finance_report_from_pdf.xlsx").exists()


def test_pdf_consolidated_style_margin_text_and_per_page_balances(tmp_path):
    """DBS-style: dd/mm/yyyy dates, stray text in the left margin, 'Balance Brought Forward' on every page,
    and legal text with a date after the final Total line."""
    _pdf_libs()
    import make_sample_data
    from tools import pdfstatement
    tx = make_sample_data.make_transactions()
    make_sample_data.write_pdf_account(tx, tmp_path, "dbs.pdf", dbs_style=True)
    grid = pdfstatement.read_pdf_grid(tmp_path / "dbs.pdf")
    assert len(grid) - 1 == 76
    assert grid.attrs["warnings"] == []
    df, _ = finance.load_many([str(tmp_path / "dbs.pdf")])
    enriched = finance.enrich(df, finance.load_rules(RULES))
    monthly = finance.summarise(enriched)[0]
    assert round(monthly["Income"].sum(), 2) == 9600.00
    assert round(monthly["Spending"].sum(), 2) == 5136.68


# ---------------------------------------------------------------------------
# Fixes from the full scan
# ---------------------------------------------------------------------------

def _rules():
    return finance.load_rules(RULES)


@pytest.mark.parametrize("desc, amount, expected", [
    ("Advice FAST Payment PAYNOW TRANSFER 1 TO: JOHN TAN OTHER", -20, "Transfers Out"),
    ("Advice FAST Payment PAYNOW TRANSFER 1 TO: GM FOOD CENTRE PTE LTD", -8.5, "Food & Dining"),
    ("Advice FAST Payment INCOMING PAYNOW REF 1 FROM: JANE LIM", 50, "Other Income"),
    ("Advice FAST Payment PAYNOW TRANSFER 1 FROM: JANE LIM", 50, "Other Income"),   # money IN must never reduce spending
    ("PAYNOW TRANSFER TO OWN ACCOUNT", -300, "Transfer"),
])
def test_paynow_payments_count_as_spending_unless_own_account(desc, amount, expected):
    assert finance.categorise(desc, amount, _rules()) == expected


def test_paynow_out_is_spending_and_paynow_in_is_not_negative_spending():
    df = pd.DataFrame({"Date": pd.to_datetime(["2026-11-01", "2026-11-02"]),
                       "Description": ["PAYNOW TRANSFER 1 TO: JOHN TAN", "PAYNOW TRANSFER 2 FROM: JANE LIM"],
                       "Amount": [-20.0, 50.0]})
    out = finance.enrich(df, _rules())
    assert out["Spend"].sum() == 20.0
    assert out["Income"].sum() == 50.0


def test_broken_excel_file_gives_clear_message(tmp_path):
    (tmp_path / "broken.xlsx").write_text("not really excel")
    with pytest.raises(SystemExit) as e:
        common.read_raw(tmp_path / "broken.xlsx")
    assert "Excel" in str(e.value)


def test_semicolon_separated_csv_gives_clear_message(tmp_path):
    (tmp_path / "semi.csv").write_text("Date;Description;Amount\n03/11/2026;KOUFU;-4,50\n")
    with pytest.raises(SystemExit) as e:
        common.read_raw(tmp_path / "semi.csv")
    assert "semicolons" in str(e.value)


def test_title_line_with_one_semicolon_is_not_mistaken_for_a_semicolon_file(tmp_path):
    (tmp_path / "t.csv").write_text("Statement; March\nDate,Description,Amount\n03/11/2026,KOUFU,-4.50\n")
    assert len(common.read_raw(tmp_path / "t.csv")) == 3


def test_negative_net_is_printed_with_minus_before_currency(tmp_path, capsys, monkeypatch):
    monkeypatch.chdir(tmp_path)
    (tmp_path / "s.csv").write_text("Date,Description,Amount\n03/11/2026,KOUFU,-4.50\n")
    toolkit.main(["finance", "s.csv", "-o", "r.xlsx"])
    assert "Net:      -S$4.50" in capsys.readouterr().out


def test_pdf_merchants_named_like_totals_or_pages_are_not_dropped(tmp_path):
    _pdf_libs()
    import datetime as dt
    import make_sample_data
    from tools import pdfstatement
    tx = [(dt.date(2026, 9, 1), "TOTAL ENERGIES FUEL", -60.0), (dt.date(2026, 9, 2), "PAGE INDUSTRIES 12 PTE", -10.0),
          (dt.date(2026, 9, 3), "SUBTOTAL CAFE", -5.0), (dt.date(2026, 9, 4), "CARRIED AWAY BAKERY", -4.0)]
    make_sample_data.write_pdf_account(tx, tmp_path)
    grid = pdfstatement.read_pdf_grid(tmp_path / "bank_pdf_account.pdf")
    assert len(grid) - 1 == 4 and grid.attrs["warnings"] == []


def test_pdf_with_two_currencies_warns(tmp_path):
    _pdf_libs()
    from reportlab.pdfgen import canvas
    from tools import pdfstatement
    c = canvas.Canvas(str(tmp_path / "fx.pdf"))
    c.setFont("Helvetica", 8)
    c.drawString(40, 800, "Statement date 30 Nov 2026")
    c.drawString(40, 785, "CURRENCY: SINGAPORE DOLLAR")
    c.drawString(40, 770, "CURRENCY: US DOLLAR")
    c.drawString(40, 740, "Date"); c.drawString(120, 740, "Description"); c.drawRightString(400, 740, "Withdrawal")
    c.drawRightString(470, 740, "Deposit")
    c.drawString(40, 725, "01 Nov 2026"); c.drawString(120, 725, "KOUFU"); c.drawRightString(400, 725, "5.00")
    c.save()
    grid = pdfstatement.read_pdf_grid(tmp_path / "fx.pdf")
    assert any("currency" in w for w in grid.attrs["warnings"])


def test_rule_direction_column_limits_a_rule_to_money_out_or_in(tmp_path):
    mine = tmp_path / "my_rules.csv"
    mine.write_text("own account,Transfer\npaynow,PAYNOW,out\n")
    both = finance.load_rules(mine, RULES)
    assert finance.categorise("PAYNOW TRANSFER 1 TO: JOHN TAN", -20, both) == "PAYNOW"
    assert finance.categorise("PAYNOW TRANSFER 1 TO: GM FOOD CENTRE", -8, both) == "PAYNOW"   # beats the merchant rule
    assert finance.categorise("INCOMING PAYNOW REF 1 FROM: JANE LIM", 50, both) == "Other Income"   # money in untouched
    assert finance.categorise("PAYNOW TRANSFER TO OWN ACCOUNT", -300, both) == "Transfer"
    mine.write_text("refunded thing,Shopping,in\n")
    assert finance.categorise("REFUNDED THING", -5, finance.load_rules(mine, RULES)) == "Uncategorised"


def test_report_locked_by_excel_gives_clear_message(tmp_path):
    import openpyxl
    path = tmp_path / "r.xlsx"
    path.write_text("x")
    path.chmod(0o444)                      # same effect as Windows locking a file that is open in Excel
    try:
        if os.access(path, os.W_OK):
            pytest.skip("running as a user who can write read-only files")
        with pytest.raises(SystemExit) as e:
            common.save_workbook(openpyxl.Workbook(), path)
        assert "open in Excel" in str(e.value)
    finally:
        path.chmod(0o644)


# ---------------------------------------------------------------------------
# watch: automatic reports from an inbox folder
# ---------------------------------------------------------------------------

@pytest.fixture(autouse=True)
def _forget_typed_pdf_passwords():
    pdfstatement._REMEMBERED.clear()
    yield
    pdfstatement._REMEMBERED.clear()


@pytest.fixture
def inbox(tmp_path):
    folder = tmp_path / "inbox"
    folder.mkdir()
    watch.setup_folders(folder)
    return folder


def _names(folder):
    return sorted(p.name for p in folder.iterdir() if p.is_file())


def _watch_args(folder, **extra):
    return types.SimpleNamespace(folder=str(folder), interval=0.01, once=True, no_open=True, **extra)


def test_watch_identifies_each_kind_of_file(tmp_path):
    sample.make_all(tmp_path)
    assert watch.identify(tmp_path / "bank_a_single_amount.csv") == "statement"
    assert watch.identify(tmp_path / "bank_b_debit_credit.csv") == "statement"
    assert watch.identify(tmp_path / "card_c_purchases_positive.csv") == "statement"
    assert watch.identify(tmp_path / "messy_contacts.csv") == "contacts"
    assert watch.identify(tmp_path / "messy_sales.xlsx") == "table"
    assert watch.identify(tmp_path / "shopee_income_2026_11.xlsx") == "payout"
    assert watch.identify(tmp_path / "lazada_transactions_2026_11.csv") == "payout"
    assert watch.identify(tmp_path / "tiktok_settlements_2026_11.csv") == "payout"
    assert watch.identify(tmp_path / "kopi_king_statement_nov2026.csv") == "supplier"
    assert watch.identify(tmp_path / "payables_ledger_2026_11.xlsx") == "ledger"
    assert watch.identify(tmp_path / "seller_bank_2026_11.csv") == "statement"
    assert watch.identify(tmp_path / "budget.csv") == "table"
    (tmp_path / "photo.JPG").write_bytes(b"x")
    assert watch.identify(tmp_path / "photo.JPG") == "file"
    _pdf_libs()
    assert watch.identify(tmp_path / "bank_pdf_account.pdf") == "statement"
    assert watch.identify(tmp_path / "card_pdf.pdf") == "statement"
    assert watch.identify(tmp_path / "ah_huat_statement_nov2026.pdf") == "supplier"


def test_watch_csv_statement_becomes_report_and_original_moves_to_done(inbox, tmp_path):
    sample.make_all(tmp_path)
    shutil.copy(tmp_path / "bank_a_single_amount.csv", inbox / "nov.csv")
    watch.run(_watch_args(inbox))
    assert _names(inbox / "Reports") == ["nov_report.xlsx"]
    assert _names(inbox / "Filed" / "Bank statements") == ["nov.csv"]
    assert not (inbox / "nov.csv").exists()
    df, _ = finance.load_many([str(inbox / "Filed" / "Bank statements" / "nov.csv")])
    monthly = finance.summarise(finance.enrich(df, finance.load_rules(RULES)))[0]
    assert round(monthly["Spending"].sum(), 2) == 5136.68            # same as running the tool by hand


def test_watch_pdf_statement_and_mixed_pile(inbox, tmp_path):
    _pdf_libs()
    sample.make_all(tmp_path)
    for name in ("bank_pdf_account.pdf", "messy_contacts.csv", "messy_sales.xlsx", "bank_b_debit_credit.csv"):
        shutil.copy(tmp_path / name, inbox / name)
    (inbox / "notes.txt").write_text("not a statement")
    watch.run(_watch_args(inbox))
    assert _names(inbox / "Reports") == ["bank_b_debit_credit_report.xlsx", "bank_pdf_account_report.xlsx",
                                         "messy_contacts_clean.xlsx", "messy_sales_clean.xlsx"]
    assert _names(inbox / "Filed" / "Documents") == ["notes.txt"]   # anything else is filed by type
    assert _names(inbox / "Filed" / "Contact lists") == ["messy_contacts.csv"]
    assert _names(inbox / "Filed" / "Spreadsheets") == ["messy_sales.xlsx"]


def test_watch_same_file_dropped_twice_never_overwrites(inbox, tmp_path):
    sample.make_all(tmp_path)
    for _ in range(2):
        shutil.copy(tmp_path / "bank_a_single_amount.csv", inbox / "nov.csv")
        watch.run(_watch_args(inbox))
    assert _names(inbox / "Reports") == ["nov (1)_report.xlsx", "nov_report.xlsx"]
    assert _names(inbox / "Filed" / "Bank statements") == ["nov (1).csv", "nov.csv"]


def test_watch_unreadable_files_go_to_needs_attention_with_a_reason(inbox):
    (inbox / "broken.xlsx").write_text("not excel")
    (inbox / "headeronly.csv").write_text("Date,Description,Amount\n")
    watch.run(_watch_args(inbox))
    assert _names(inbox / watch.ATTENTION) == ["broken.xlsx", "broken.xlsx.problem.txt",
                                                "headeronly.csv", "headeronly.csv.problem.txt"]
    assert "Excel" in (inbox / watch.ATTENTION / "broken.xlsx.problem.txt").read_text()
    assert _names(inbox / "Reports") == []


def test_watch_ignores_partial_downloads_and_temp_files(inbox):
    for name in ("x.pdf.crdownload", "y.csv.part", "~$z.xlsx", ".hidden.csv", "a.tmp"):
        (inbox / name).write_text("data data data")
    assert watch.ready_files(inbox, {}, min_age=0, need_repeat=False) == []


def test_watch_waits_for_a_growing_file_to_stop_growing(inbox):
    path = inbox / "slow.csv"
    path.write_text("Date,Description,Amount\n")
    state = {}
    assert watch.ready_files(inbox, state, min_age=0) == []         # first sighting: not yet
    path.write_text("Date,Description,Amount\n2026-11-03,KOUFU,-4.50\n")
    assert watch.ready_files(inbox, state, min_age=0) == []         # it changed since the last look
    assert watch.ready_files(inbox, state, min_age=0) == [path]     # unchanged: finished
    assert watch.ready_files(inbox, {}, min_age=3600) == []         # a file that is brand new is never ready


def test_watch_empty_file_is_not_touched_until_it_has_content(inbox):
    (inbox / "e.csv").write_text("")
    assert watch.ready_files(inbox, {}, min_age=0, need_repeat=False) == []


def test_watch_only_one_watcher_per_folder(inbox):
    lock = watch.acquire_lock(inbox)
    with pytest.raises(SystemExit) as e:
        watch.acquire_lock(inbox)
    assert "already running" in str(e.value)
    lock.unlink()
    watch.acquire_lock(inbox).unlink()


def test_watch_rebuilds_reports_when_rules_change_and_waits_if_excel_has_one_open(inbox, tmp_path, monkeypatch):
    sample.make_all(tmp_path)
    shutil.copy(tmp_path / "bank_a_single_amount.csv", inbox / "nov.csv")
    watch.run(_watch_args(inbox))
    done_file = inbox / "Filed" / "Bank statements" / "nov.csv"
    report = inbox / "Reports" / "nov_report.xlsx"
    mine = tmp_path / "my_rules.csv"
    mine.write_text("koufu,Lunch\n")
    monkeypatch.chdir(tmp_path)                                      # my_rules.csv in the working folder is picked up
    assert watch.redo_statement(inbox, done_file) == "ok"
    assert "Lunch" in str([c.value for r in __import__("openpyxl").load_workbook(report)["Transactions"].iter_rows() for c in r])
    real_replace = os.replace

    def excel_has_it_open(src, dst):
        if str(dst).endswith("nov_report.xlsx"):
            raise PermissionError(13, "The process cannot access the file because it is being used by another process")
        return real_replace(src, dst)
    monkeypatch.setattr(common.os, "replace", excel_has_it_open)
    assert watch.redo_statement(inbox, done_file) == "locked"
    assert not list((inbox / "Reports").glob(".*"))                  # no temporary leftovers
    monkeypatch.setattr(common.os, "replace", real_replace)
    assert watch.redo_statement(inbox, done_file) == "ok"


def test_report_is_never_left_half_written(tmp_path):
    import openpyxl
    path = tmp_path / "r.xlsx"
    common.save_workbook(openpyxl.Workbook(), path)
    assert path.exists() and not list(tmp_path.glob(".*"))


def test_watch_pdf_password_is_asked_once_and_remembered_for_the_next_statement(inbox, tmp_path, monkeypatch):
    _pdf_libs()
    tx = sample.make_transactions()[:6]
    sample.write_pdf_account(tx, inbox, "a.pdf", encrypt="pw123")
    sample.write_pdf_account(tx, inbox, "b.pdf", encrypt="pw123")
    asked = []
    monkeypatch.setattr(pdfstatement.sys.stdin, "isatty", lambda: True)
    monkeypatch.setattr(pdfstatement.getpass, "getpass", lambda prompt: asked.append(prompt) or "pw123")
    watch.run(_watch_args(inbox))
    assert len(asked) == 1                                           # typed once, reused for the second PDF
    assert _names(inbox / "Reports") == ["a_report.xlsx", "b_report.xlsx"]


def test_watch_locked_pdf_without_a_terminal_goes_to_needs_attention(inbox):
    _pdf_libs()
    sample.write_pdf_account(sample.make_transactions()[:6], inbox, "locked.pdf", encrypt="pw123")
    watch.run(_watch_args(inbox))
    assert "password" in (inbox / watch.ATTENTION / "locked.pdf.problem.txt").read_text()


def test_toolkit_watch_command_exists():
    with pytest.raises(SystemExit) as e:
        toolkit.main(["watch", "--help"])
    assert e.value.code == 0


@pytest.mark.parametrize("header, rows, income, spend", [
    ("Date,Description,Debit,Credit", ["03/11/2026,KOUFU,4.50,", "04/11/2026,NETFLIX,15.98,"], 0.0, 20.48),   # a month with no deposits
    ("Date,Description,Debit,Credit", ["03/11/2026,SALARY,,1000.00", "04/11/2026,BONUS,,50.00"], 1050.0, 0.0),  # no withdrawals
    ("Date,Description,Withdrawal,Deposit", ["03/11/2026,KOUFU,4.50,"], 0.0, 4.50),
])
def test_statement_with_one_completely_empty_money_column(tmp_path, header, rows, income, spend):
    path = tmp_path / "s.csv"
    path.write_text(header + "\n" + "\n".join(rows) + "\n")
    df, _ = finance.load_many([str(path)])
    monthly = finance.summarise(finance.enrich(df, finance.load_rules(RULES)))[0]
    assert round(monthly["Income"].sum(), 2) == income
    assert round(monthly["Spending"].sum(), 2) == spend


def test_statement_where_every_amount_is_blank_gives_a_clear_message(tmp_path):
    (tmp_path / "s.csv").write_text("Date,Description,Amount\n03/11/2026,KOUFU,\n")
    with pytest.raises(SystemExit) as e:
        toolkit.main(["finance", str(tmp_path / "s.csv"), "-o", str(tmp_path / "r.xlsx")])
    assert "No valid transactions" in str(e.value)


def test_watch_survives_an_unexpected_error_and_unusual_file_names(inbox, tmp_path, monkeypatch, capsys):
    sample.make_all(tmp_path)
    shutil.copy(tmp_path / "bank_a_single_amount.csv", inbox / "ünï 日本 statement.csv")
    calls = {"n": 0}
    real = watch.process_pending

    def flaky(*a, **k):
        calls["n"] += 1
        if calls["n"] == 1:
            raise RuntimeError("something odd happened")
        return real(*a, **k)
    monkeypatch.setattr(watch, "process_pending", flaky)
    sleeps = {"n": 0}

    def stop_after_a_few(_):
        sleeps["n"] += 1
        if sleeps["n"] > 6:
            raise KeyboardInterrupt
    monkeypatch.setattr(watch.time, "sleep", stop_after_a_few)
    monkeypatch.setattr(watch, "ready_files", lambda folder, state, **k: sorted(p for p in Path(folder).iterdir() if watch.is_candidate(p)))
    watch.run(types.SimpleNamespace(folder=str(inbox), interval=0, once=False, no_open=True))
    out = capsys.readouterr().out
    assert "Still watching" in out and "Stopped." in out
    assert len(list((inbox / "Reports").glob("*.xlsx"))) == 1          # kept going and produced the report


def test_watch_print_never_crashes_on_a_console_that_cannot_show_a_character(monkeypatch):
    class AsciiOnly(io.StringIO):
        encoding = "ascii"

        def write(self, text):
            text.encode("ascii")                                       # raises like a limited Windows console
            return super().write(text)
    buffer = AsciiOnly()
    monkeypatch.setattr(sys, "stdout", buffer)
    watch.say("file 日本.csv done")
    assert "done" in buffer.getvalue()


# ---------------------------------------------------------------------------
# watch --hidden: running without a black window
# ---------------------------------------------------------------------------

def _hidden_args(folder, **extra):
    base = dict(folder=str(folder), interval=0.01, once=True, no_open=True, hidden=True, stop=False,
                no_start_message=True)
    base.update(extra)
    return types.SimpleNamespace(**base)


def test_hidden_mode_writes_to_a_log_instead_of_the_screen_and_restores_output(inbox, tmp_path, capsys):
    sample.make_all(tmp_path)
    shutil.copy(tmp_path / "bank_a_single_amount.csv", inbox / "nov.csv")
    capsys.readouterr()                                               # ignore what making the samples printed
    before = (sys.stdout, sys.stderr)
    watch.run(_hidden_args(inbox))
    assert capsys.readouterr().out == ""                              # nothing printed to a window
    assert (sys.stdout, sys.stderr) == before                         # output restored afterwards
    log = (inbox / "watch_window.log").read_text(encoding="utf-8")
    assert "AUTOMATIC REPORTS" in log and "Spending: S$5,136.68" in log
    assert _names(inbox / "Reports") == ["nov_report.xlsx"]
    assert watch.NOTIFY is None and pdfstatement.PASSWORD_PROMPT is None   # nothing left switched on


def test_hidden_mode_shows_a_pop_up_when_a_file_cannot_be_read(inbox, monkeypatch):
    popups = []
    monkeypatch.setattr(watch, "notify", lambda title, text, block=False: popups.append((title, text)))
    (inbox / "broken.xlsx").write_text("not excel")
    watch.run(_hidden_args(inbox))
    assert len(popups) == 1 and "broken.xlsx" in popups[0][1] and "Excel" in popups[0][1]


def test_visible_mode_shows_no_pop_ups(inbox, monkeypatch):
    popups = []
    monkeypatch.setattr(watch, "notify", lambda *a, **k: popups.append(a))
    (inbox / "broken.xlsx").write_text("not excel")
    watch.run(_watch_args(inbox))
    assert popups == []


def test_hidden_mode_asks_for_the_pdf_password_in_a_pop_up(inbox, monkeypatch):
    _pdf_libs()
    sample.write_pdf_account(sample.make_transactions()[:6], inbox, "locked.pdf", encrypt="pw123")
    answers = iter([("locked.pdf", 0, "wrong"), ("locked.pdf", 1, "pw123")])

    def fake_popup(name, attempt):
        expected_name, expected_attempt, reply = next(answers)
        assert (name, attempt) == (expected_name, expected_attempt)
        return reply
    monkeypatch.setattr(watch, "gui_password_prompt", fake_popup)
    watch.run(_hidden_args(inbox))
    assert _names(inbox / "Reports") == ["locked_report.xlsx"]


def test_hidden_mode_cancelled_password_pop_up_goes_to_needs_attention(inbox, monkeypatch):
    _pdf_libs()
    sample.write_pdf_account(sample.make_transactions()[:6], inbox, "locked.pdf", encrypt="pw123")
    monkeypatch.setattr(watch, "gui_password_prompt", lambda name, attempt: None)
    monkeypatch.setattr(watch, "notify", lambda *a, **k: None)
    watch.run(_hidden_args(inbox))
    assert "no password was entered" in (inbox / watch.ATTENTION / "locked.pdf.problem.txt").read_text()


def test_pdf_without_any_console_gives_a_clear_message_not_a_crash(tmp_path, monkeypatch):
    _pdf_libs()
    sample.write_pdf_account(sample.make_transactions()[:5], tmp_path, "locked.pdf", encrypt="pw123")
    monkeypatch.setattr(pdfstatement.sys, "stdin", None)              # what pythonw.exe has
    with pytest.raises(SystemExit) as e:
        pdfstatement.read_pdf_grid(tmp_path / "locked.pdf")
    assert "password" in str(e.value)


def test_hidden_mode_second_copy_shows_a_pop_up_and_refuses(inbox, monkeypatch):
    popups = []
    monkeypatch.setattr(watch, "notify", lambda title, text, block=False: popups.append(text))
    lock = watch.acquire_lock(inbox)
    with pytest.raises(SystemExit):
        watch.run(_hidden_args(inbox))
    lock.unlink()
    assert any("already running" in p for p in popups)


def test_the_heartbeat_keeps_the_lock_fresh_while_the_watcher_is_busy(inbox):
    lock = watch.acquire_lock(inbox)
    os.utime(lock, (time.time() - 100, time.time() - 100))             # looks dead...
    beat = watch.Heartbeat(lock, every=0.05)
    beat.start()
    time.sleep(0.4)
    beat.stopper.set()
    assert time.time() - lock.stat().st_mtime < watch.LOCK_MAX_AGE     # ...until the heartbeat touches it
    lock.unlink()


def test_stop_ends_a_running_watcher_and_cleans_up_the_lock(inbox, capsys):
    proc = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"])
    try:
        (inbox / watch.LOCK_NAME).write_text(str(proc.pid))
        watch.run(types.SimpleNamespace(folder=str(inbox), stop=True))
        proc.wait(timeout=10)
        assert proc.returncode is not None
        assert not (inbox / watch.LOCK_NAME).exists()
        assert "stopped" in capsys.readouterr().out.lower()
    finally:
        proc.kill()


def test_stop_never_kills_a_process_for_a_stale_lock(inbox):
    proc = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"])      # an unrelated program
    try:
        lock = inbox / watch.LOCK_NAME
        lock.write_text(str(proc.pid))
        os.utime(lock, (time.time() - 3600, time.time() - 3600))       # nobody has refreshed it for an hour
        watch.run(types.SimpleNamespace(folder=str(inbox), stop=True))
        assert proc.poll() is None                                      # still alive
        assert not lock.exists()
    finally:
        proc.kill()


def test_stop_when_nothing_is_running(inbox, capsys):
    watch.run(types.SimpleNamespace(folder=str(inbox), stop=True))
    assert "not running" in capsys.readouterr().out


def test_a_real_hidden_watcher_process_end_to_end(tmp_path):
    """A genuine separate process with no console streams at all (like pythonw.exe), started, used and stopped."""
    sample.make_all(tmp_path / "data")
    folder = tmp_path / "inbox"
    proc = subprocess.Popen([sys.executable, "toolkit.py", "watch", "--hidden", "--no-open", "--no-start-message",
                             "--interval", "0.3", "--folder", str(folder)], cwd=ROOT,
                            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        deadline = time.time() + 20
        while time.time() < deadline and not (folder / watch.LOCK_NAME).exists():
            time.sleep(0.2)
        shutil.copy(tmp_path / "data" / "bank_a_single_amount.csv", folder / "nov.csv")
        while time.time() < deadline and not (folder / "Reports" / "nov_report.xlsx").exists():
            time.sleep(0.2)
        assert (folder / "Reports" / "nov_report.xlsx").exists()
        assert "Spending: S$5,136.68" in (folder / "watch_window.log").read_text(encoding="utf-8")
        stop = subprocess.run([sys.executable, "toolkit.py", "watch", "--stop", "--folder", str(folder)],
                              cwd=ROOT, capture_output=True, text=True, timeout=30)
        assert "stopped" in stop.stdout.lower()
        proc.wait(timeout=15)
        assert not (folder / watch.LOCK_NAME).exists()
    finally:
        if proc.poll() is None:
            proc.kill()


# ---------------------------------------------------------------------------
# learn: type a category in the Uncategorised sheet, save, and it becomes a rule
# ---------------------------------------------------------------------------

@pytest.fixture
def private(tmp_path, monkeypatch):
    """Keep the tests away from the real my_rules.csv: rules live in tmp_path for the whole test."""
    home = tmp_path / "home"
    home.mkdir()
    monkeypatch.setattr(watch, "ROOT", home)
    monkeypatch.setattr(learn, "MY_RULES", home / "my_rules.csv")
    monkeypatch.chdir(home)
    return home / "my_rules.csv"


def _fill(report, answers):
    """Pretend to be the user: type categories next to merchants in the Uncategorised sheet and save."""
    import openpyxl
    wb = openpyxl.load_workbook(report)
    ws = wb["Uncategorised"]
    header = [c.value for c in ws[1]]
    ki, ci = header.index("Keyword"), header.index("Your category")
    for row in range(2, ws.max_row + 1):
        keyword = ws.cell(row, ki + 1).value
        for wanted, category in answers.items():
            if keyword and wanted in keyword:
                ws.cell(row, ci + 1, category)
    wb.save(report)


def _statement_report(tmp_path, out_name="nov_report.xlsx"):
    """Run the finance tool (the way the user does) on the sample statement and return the report path."""
    sample.make_all(tmp_path)
    out = tmp_path / out_name
    toolkit.main(["finance", str(tmp_path / "bank_a_single_amount.csv"), "-o", str(out)])
    return out


_build_report = _statement_report


def test_keyword_suggestions_name_the_merchant_not_the_bank_boilerplate():
    s = learn.suggest_keyword
    assert s("Debit Card Transaction GUZMAN Y GOMEZ-WEST COAST 1234 SINGAPORE SG") == "guzman y gomez"
    assert s("NETS QR PAYMENT JINJJA CHICKEN DINER SG") == "jinjja chicken diner"
    assert s("TIKTOK SHOP 998877") == "tiktok shop"
    assert s("  Mutual   Healthcare  SG") == "mutual healthcare"
    assert s("ZXQ TRADING PTE LTD") == "zxq trading"
    assert s("Netsuite Pte Ltd") == "netsuite"                         # 'nets' is only dropped as a whole word
    assert s("Debit Card Transaction") == "debit card transaction"      # nothing else to go on: keep it
    assert s("12345 678") == "12345 678"                                # never returns nothing


def test_a_suggested_keyword_always_matches_its_own_description():
    for text in ["Debit Card Transaction GUZMAN Y GOMEZ-WEST COAST 1234 SINGAPORE SG", "7-ELEVEN #123",
                 "SPL E-SERVICES 12345", "A  B   C  D", "Fast Payment to John Tan"]:
        keyword = learn.suggest_keyword(text)
        assert finance.re.search(finance.keyword_pattern(keyword), " ".join(text.lower().split())), (text, keyword)


def test_rules_match_across_extra_spaces_and_still_need_a_word_start():
    pattern = finance.re.compile(finance.keyword_pattern("guzman y gomez"))
    assert pattern.search("card  guzman   y gomez west")
    assert not pattern.search("xguzman y gomez")


def test_report_has_a_your_category_column_with_a_drop_down(tmp_path, private):
    import openpyxl
    report = _build_report(tmp_path)
    wb = openpyxl.load_workbook(report)
    ws = wb["Uncategorised"]
    header = [c.value for c in ws[1]][:5]
    assert header == ["Keyword", "Times", "Total", "Example", "Your category"]
    validation = ws.data_validations.dataValidation[0]
    assert validation.formula1.startswith("=Lists!") and "E2" in str(validation.sqref)
    assert wb["Lists"].sheet_state == "hidden"
    options = [c.value for c in wb["Lists"]["A"] if c.value]
    assert "Food & Dining" in options or "Groceries" in options        # real categories
    assert "Income" not in options and "Refund" not in options         # money-in-only ones cannot label spending


def test_typed_categories_become_rules_and_the_merchant_is_labelled_afterwards(tmp_path, private):
    import openpyxl
    report = _build_report(tmp_path)
    _fill(report, {"zxq": "+Supplies", "huat": "Groceries"})
    new_rules, problems = learn.learn_from_report(report, rules_path=private)
    assert problems == []
    assert sorted(new_rules) == [("ah huat hardware", "Groceries"), ("zxq trading", "Supplies")]
    text = private.read_text()
    assert text.startswith("# keyword,category") and "zxq trading,Supplies" in text
    # applying it: the same statement now labels both merchants
    out = _statement_report(tmp_path, "again.xlsx")
    wb = openpyxl.load_workbook(out)
    cells = str([c.value for r in wb["Transactions"].iter_rows() for c in r])
    assert "Supplies" in cells and "Groceries" in cells
    assert [r[0].value for r in wb["Uncategorised"].iter_rows(min_row=2)] == []      # nothing left to label
    assert learn.learn_from_report(out, rules_path=private) == ([], [])    # nothing typed: nothing to do


def test_learning_twice_does_not_duplicate_rules(tmp_path, private):
    report = _build_report(tmp_path)
    _fill(report, {"zxq": "Groceries"})
    assert len(learn.learn_from_report(report, rules_path=private)[0]) == 1
    assert learn.learn_from_report(report, rules_path=private) == ([], [])
    assert private.read_text().count("zxq trading") == 1


def test_mistakes_are_reported_and_nothing_wrong_is_saved(tmp_path, private):
    report = _build_report(tmp_path)
    private.write_text("zxq trading,Supplies\n")
    _fill(report, {"zxq": "Groceries", "huat": "Fod"})
    new_rules, problems = learn.learn_from_report(report, rules_path=private)
    assert new_rules == []
    joined = " | ".join(problems)
    assert "already a rule for 'Supplies'" in joined                    # existing rule is never silently changed
    assert "'Fod' is not a category I know" in joined and "+Fod" in joined
    assert private.read_text() == "zxq trading,Supplies\n"             # file untouched


def test_categories_that_cannot_work_are_refused():
    known = {"groceries": "Groceries", "income": "Income"}
    rules, problems = learn.make_rules([
        {"keyword": "shop", "category": "Income", "example": "shop a"},          # money-in-only label on spending
        {"keyword": "", "category": "Groceries", "example": "x"},                 # no keyword
        {"keyword": "zzz", "category": "Groceries", "example": "shop a"},         # keyword not in the example
        {"keyword": "shop", "category": "+" + "x" * 50, "example": "shop a"},     # silly name
        {"keyword": "shop", "category": "Uncategorised", "example": "shop a"},    # a no-op: ignored quietly
    ], {}, known)
    assert rules == [] and len(problems) == 4


def test_new_category_with_a_plus_reuses_an_existing_one_case_insensitively():
    rules, problems = learn.make_rules([{"keyword": "a b", "category": "+groceries", "example": "a  b"}], {}, {"groceries": "Groceries"})
    assert rules == [("a b", "Groceries")] and problems == []


def test_rules_file_is_created_or_extended_safely(tmp_path):
    path = tmp_path / "my_rules.csv"
    learn.append_rules(path, [("a b", "Food, drink")])                  # commas in a category are quoted
    path.write_text(path.read_text().rstrip("\r\n"))                    # simulate an editor that left no final newline
    learn.append_rules(path, [("c", "Other")])
    assert finance.load_rules(path)[0][1] == "Food, drink" and finance.load_rules(path)[1][1] == "Other"
    assert len(path.read_text().splitlines()) == 3


def test_learn_command_works_from_the_command_line(tmp_path, private, capsys):
    report = _build_report(tmp_path)
    _fill(report, {"zxq": "Groceries"})
    toolkit.main(["learn", str(report)])
    out = capsys.readouterr().out
    assert "Saved rule: zxq trading  ->  Groceries" in out and "1 new rule(s)" in out
    with pytest.raises(SystemExit) as e:
        toolkit.main(["learn", str(tmp_path / "missing.xlsx")])
    assert "can't find" in str(e.value)


def test_learn_when_the_rules_file_is_open_in_excel_asks_to_close_it(tmp_path, private, monkeypatch, capsys):
    report = _build_report(tmp_path)
    _fill(report, {"zxq": "Groceries"})

    def locked(*a, **k):
        raise PermissionError(13, "in use")
    monkeypatch.setattr(learn, "append_rules", locked)
    with pytest.raises(SystemExit) as e:
        toolkit.main(["learn", str(report)])
    assert "open in another program" in str(e.value)


def test_old_reports_without_the_column_are_ignored(tmp_path):
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active.title = "Uncategorised"
    wb.active.append(["Merchant", "Times", "Total", "Example"])
    wb.active.append(["acme", 2, 10.0, "ACME 123"])
    path = tmp_path / "old.xlsx"
    wb.save(path)
    assert learn.read_report(path) == []


def test_watcher_saves_your_categories_then_rebuilds_the_report(inbox, tmp_path, private, monkeypatch, capsys):
    import openpyxl
    sample.make_all(tmp_path)
    shutil.copy(tmp_path / "bank_a_single_amount.csv", inbox / "nov.csv")
    watch.run(_watch_args(inbox))
    report = inbox / "Reports" / "nov_report.xlsx"
    assert "Supplies" not in str([c.value for r in openpyxl.load_workbook(report)["Transactions"].iter_rows() for c in r])
    _fill(report, {"zxq": "+Supplies"})
    seen = {}
    watch.learn_from_reports(inbox, seen)                              # just changed: waits one check
    assert not private.exists()
    watch.learn_from_reports(inbox, seen)                              # unchanged since: now it is read
    assert "zxq trading,Supplies" in private.read_text()
    out = capsys.readouterr().out
    assert "Saved 1 new rule(s) from nov_report.xlsx" in out
    watch.learn_from_reports(inbox, seen)                              # and never twice
    assert private.read_text().count("zxq trading") == 1
    assert watch.redo_statement(inbox, inbox / "Filed" / "Bank statements" / "nov.csv") == "ok"
    cells = str([c.value for r in openpyxl.load_workbook(report)["Transactions"].iter_rows() for c in r])
    assert "Supplies" in cells


def test_watcher_tells_you_about_skipped_categories_and_waits_if_rules_are_locked(inbox, tmp_path, private, monkeypatch, capsys):
    sample.make_all(tmp_path)
    shutil.copy(tmp_path / "bank_a_single_amount.csv", inbox / "nov.csv")
    watch.run(_watch_args(inbox))
    report = inbox / "Reports" / "nov_report.xlsx"
    popups = []
    monkeypatch.setattr(watch, "NOTIFY", lambda title, text: popups.append((title, text)))
    _fill(report, {"zxq": "Fod"})
    seen = {}
    watch.learn_from_reports(inbox, seen, immediate=True)
    assert "Skipped:" in capsys.readouterr().out and "not a category I know" in popups[0][1]
    assert not private.exists()
    _fill(report, {"zxq": "Groceries"})                                  # fixed it and saved again
    real = learn.append_rules

    def locked(*a, **k):
        raise PermissionError(13, "in use")
    monkeypatch.setattr(learn, "append_rules", locked)
    watch.learn_from_reports(inbox, seen, immediate=True)
    assert "open in another program" in capsys.readouterr().out and not private.exists()
    monkeypatch.setattr(learn, "append_rules", real)                    # closed it: the next check succeeds
    watch.learn_from_reports(inbox, seen, immediate=True)
    assert "zxq trading,Groceries" in private.read_text()


def test_watcher_ignores_excel_lock_files_and_unreadable_reports(inbox, private, capsys):
    (inbox / "Reports" / "~$nov_report.xlsx").write_text("lock")
    (inbox / "Reports" / "broken_report.xlsx").write_text("not a workbook")
    seen = {}
    watch.learn_from_reports(inbox, seen, immediate=True)
    out = capsys.readouterr().out
    assert "broken_report.xlsx" in out and "~$" not in out
    watch.learn_from_reports(inbox, seen, immediate=True)               # reported once, not on every check
    assert capsys.readouterr().out == ""


# ---------------------------------------------------------------------------
# payout: marketplace settlements checked against the bank
# ---------------------------------------------------------------------------

@pytest.fixture
def market(tmp_path):
    sample.make_all(tmp_path)
    return tmp_path


def _payout_report(market, *names, bank=True):
    out = market / "p.xlsx"
    argv = ["payout", *[str(market / n) for n in names], "-o", str(out)]
    if bank:
        argv += ["--bank", str(market / "seller_bank_2026_11.csv")]
    toolkit.main(argv)
    return pd.read_excel(out, sheet_name=None)


def test_payout_reads_all_three_marketplace_layouts(market):
    for name, platform, layout in [("shopee_income_2026_11.xlsx", "Shopee", "orders"),
                                   ("lazada_transactions_2026_11.csv", "Lazada", "lines"),
                                   ("tiktok_settlements_2026_11.csv", "TikTok Shop", "orders")]:
        raw = common.read_raw(market / name)
        assert payout.detect_layout(raw)[1] == layout
        orders, fees, _ = payout.load_settlement(market / name)
        assert set(orders["Platform"]) == {platform} and fees
    shopee, _, _ = payout.load_settlement(market / "shopee_income_2026_11.xlsx")
    assert len(shopee) == 28
    lazada, _, _ = payout.load_settlement(market / "lazada_transactions_2026_11.csv")
    assert len(lazada) == 16                                            # fee lines folded into one row per order
    assert round(lazada["Net payout"].sum(), 2) == round(lazada[["Gross sales", *payout.GROUPS]].sum().sum(), 2)


def test_payout_finds_every_planted_problem(market):
    x = _payout_report(market, "shopee_income_2026_11.xlsx", "lazada_transactions_2026_11.csv",
                       "tiktok_settlements_2026_11.csv")
    problems = " | ".join(x["Problems"]["Problem"].astype(str))
    assert "Paid S$2.00 less than its sales and fees add up to" in problems
    assert "Fees are 35% of the sale" in problems
    assert problems.count("Negative payout") == 2                      # the Shopee refund and the TikTok refund
    assert "Deposit is S$15.00 short" in problems                       # the Lazada week paid short
    assert "NOT FOUND in the bank statement" in problems                # the Shopee week never paid out
    assert "no matching payout" in problems                             # the stray Shopee deposit of S$512.30
    bank = x["Bank check"]
    combined = bank[bank["Status"].astype(str).str.contains("paid together")]
    assert len(combined) >= 4                                           # weekly Shopee withdrawals matched as a group
    refund = bank[bank["Payout amount"] < 0]
    assert refund["Status"].str.startswith("Nothing to deposit").all()  # a refund is not a missing deposit
    tiktok = bank[(bank["Platform"] == "TikTok Shop") & (bank["Payout amount"] > 0)]
    assert (tiktok["Status"] == "Matched").all()


def test_payout_numbers_add_up(market):
    orders, _, _ = payout.load_settlement(market / "shopee_income_2026_11.xlsx")
    checked, note = payout.check_orders(orders)
    assert "add up exactly" in note
    parts = checked[["Gross sales", *payout.GROUPS]].sum(axis=1).round(2)
    off = (checked["Net payout"] - parts).round(2)
    assert list(off[off != 0]) == [-2.0]                                # only the planted order is out


def test_payout_without_a_bank_statement_still_reports(market, capsys):
    x = _payout_report(market, "tiktok_settlements_2026_11.csv", bank=False)
    assert (x["Bank check"]["Status"].dropna() != "").all()
    assert "Bank check:  skipped" in capsys.readouterr().out


def test_payout_formula_check_switches_itself_off_when_columns_do_not_add_up(tmp_path):
    path = tmp_path / "odd.csv"
    path.write_text("Order ID,Payout Date,Product Price,Mystery Fee,Total Released Amount\n"
                    "A1,2026-11-01,100,-5,50\nA2,2026-11-02,80,-4,20\nA3,2026-11-03,60,-3,10\n")
    orders, _, _ = payout.load_settlement(path)
    checked, note = payout.check_orders(orders)
    assert "skipped" in note and not checked["Flags"].str.contains("add up").any()


def test_payout_rejects_a_file_that_is_not_a_settlement(market):
    with pytest.raises(SystemExit) as e:
        payout.load_settlement(market / "bank_a_single_amount.csv")
    assert "Order ID" in str(e.value)


def test_deposit_matching_rules():
    groups = pd.DataFrame({"Platform": ["Shopee"] * 3, "Key": ["a", "b", "c"],
                           "Date": pd.to_datetime(["2026-11-01", "2026-11-02", "2026-11-10"]),
                           "Orders": [1, 1, 1], "Amount": [10.0, 20.0, 50.0]})
    deposits = pd.DataFrame({"Date": pd.to_datetime(["2026-11-04", "2026-11-11", "2026-11-12"]),
                             "Description": ["SHOPEE PAYOUT", "LAZADA SOUTH EAST ASIA", "SHOPEE"],
                             "Amount": [30.0, 50.0, 49.0], "Source": ["b"] * 3})
    out, extra = payout.match_deposits(groups, deposits)
    assert out["Status"].iloc[0].startswith("Matched (paid together") and out["Status"].iloc[1].startswith("Matched")
    assert "S$1.00 short" in out["Status"].iloc[2]                       # the Lazada deposit is never used for Shopee
    assert list(extra["Description"]) == []                              # ...and belongs in the Lazada report, not here


# ---------------------------------------------------------------------------
# supplier: statement of account vs payables ledger
# ---------------------------------------------------------------------------

def _supplier_report(market, statement):
    out = market / "s.xlsx"
    toolkit.main(["supplier", str(market / statement), "--ledger", str(market / "payables_ledger_2026_11.xlsx"),
                  "-o", str(out)])
    return pd.read_excel(out, sheet_name=None)


def test_supplier_pdf_statement_every_problem_found_and_the_gap_fully_explained(market, capsys):
    _pdf_libs()
    x = _supplier_report(market, "ah_huat_statement_nov2026.pdf")
    out = capsys.readouterr().out
    assert "Ah Huat Packaging Pte Ltd" in out
    summary = dict(zip(x["Summary"].iloc[:, 0].astype(str), x["Summary"].iloc[:, 1]))
    assert summary["They say you owe"] == 1950.50 and summary["Your books say you owe"] == 1173.00
    assert summary["Difference"] == 777.50 and summary["Not explained"] == 0
    todo = x["To check"].set_index("Reference")["Result"].to_dict()
    assert todo == {"AH-1039": "Amount differs",                                  # 405 vs 450 typo
                    "AH-1043": "Invoice on their statement, NOT in your books",
                    "AH-1040": "Entered twice in your books",
                    "PMT-5602": "Payment / credit in your books, NOT on their statement"}
    all_lines = x["All lines"]
    notes = " ".join(all_lines["Note"].astype(str))
    assert "same number, written differently" in notes                    # AH-01041 vs AH1041
    assert "same amount and date" in notes                                # payment with different references
    assert "AH-1047" not in set(all_lines["Reference"].astype(str))       # dated after the statement: left out


def test_supplier_csv_statement_with_a_type_column(market):
    x = _supplier_report(market, "kopi_king_statement_nov2026.csv")
    todo = x["To check"]
    assert list(todo["Reference"]) == ["CN-77"] and todo["Difference"].iloc[0] == -40.0
    summary = dict(zip(x["Summary"].iloc[:, 0].astype(str), x["Summary"].iloc[:, 1]))
    assert summary["Not explained"] == 0


def test_supplier_needs_help_when_it_cannot_tell_the_supplier(tmp_path, market):
    statement = tmp_path / "mystery_statement.csv"
    statement.write_text("Date,Invoice No,Amount\n01/11/2026,ZZ-1,10.00\n")
    with pytest.raises(SystemExit) as e:
        toolkit.main(["supplier", str(statement), "--ledger", str(market / "payables_ledger_2026_11.xlsx")])
    assert "--supplier" in str(e.value) and "Kopi King Supplies" in str(e.value)


def test_supplier_recognition_does_not_grab_sales_sheets_or_bank_statements(tmp_path, market):
    sales = tmp_path / "sales.csv"
    sales.write_text("Date,Invoice No,Item,Qty,Unit Price,Amount\n01/11/2026,INV-1,Kopi,2,1.50,3.00\n")
    assert supplier.classify(sales, common.read_raw(sales)) is None
    bank = tmp_path / "bank.csv"
    bank.write_text("Date,Description,Reference,Amount\n01/11/2026,NETS FAIRPRICE,TX88812,-12.30\n"
                    "02/11/2026,SALARY,TX99,3200.00\n")
    assert supplier.classify(bank, common.read_raw(bank)) is None
    assert watch.identify(bank) == "statement"
    assert supplier.norm_ref(" ah-01041 ") == "AH01041" and supplier.digits_ref("AH-01041") == supplier.digits_ref("AH1041")


def test_bank_pdfs_with_legal_text_are_not_mistaken_for_supplier_statements(tmp_path):
    _pdf_libs()
    sample.write_pdf_account(sample.make_transactions()[:40], tmp_path, "dbs.pdf", dbs_style=True)
    assert watch.identify(tmp_path / "dbs.pdf") == "statement"
    assert not supplier.pdf_is_supplier_statement(
        ["The date of this document is the statement date and the balance shown is the amount owed to the bank"])


# ---------------------------------------------------------------------------
# One inbox for everything
# ---------------------------------------------------------------------------

def _drop(market, inbox, *names):
    for name in names:
        shutil.copy(market / name, inbox / name)


def test_inbox_sorts_a_mixed_pile_of_anything(inbox, market):
    _pdf_libs()
    _drop(market, inbox, "seller_bank_2026_11.csv", "shopee_income_2026_11.xlsx", "lazada_transactions_2026_11.csv",
          "tiktok_settlements_2026_11.csv", "payables_ledger_2026_11.xlsx", "ah_huat_statement_nov2026.pdf",
          "kopi_king_statement_nov2026.csv", "messy_contacts.csv", "messy_sales.xlsx", "bank_pdf_account.pdf")
    (inbox / "receipt photo.jpg").write_bytes(b"\xff\xd8\xff fake jpeg")
    (inbox / "lease agreement.docx").write_bytes(b"PK fake docx")
    (inbox / "holiday.zip").write_bytes(b"PK fake zip")
    (inbox / "no extension").write_text("hello")
    watch.run(_watch_args(inbox))
    filed = inbox / "Filed"
    assert sorted(p.name for p in filed.iterdir()) == sorted([
        "Archives", "Bank statements", "Contact lists", "Documents", "Images", "Marketplace payouts", "Other",
        "Payables ledgers", "Spreadsheets", "Supplier statements"])
    assert _names(filed / "Bank statements") == ["bank_pdf_account.pdf", "seller_bank_2026_11.csv"]
    assert _names(filed / "Marketplace payouts") == ["lazada_transactions_2026_11.csv", "shopee_income_2026_11.xlsx",
                                                     "tiktok_settlements_2026_11.csv"]
    assert _names(filed / "Supplier statements") == ["ah_huat_statement_nov2026.pdf", "kopi_king_statement_nov2026.csv"]
    assert _names(filed / "Images") == ["receipt photo.jpg"]
    assert _names(filed / "Other") == ["no extension"]
    assert _names(inbox / "Reports") == sorted([
        "ah_huat_statement_nov2026_supplier_report.xlsx", "bank_pdf_account_report.xlsx",
        "kopi_king_statement_nov2026_supplier_report.xlsx", "lazada_transactions_2026_11_payout_report.xlsx",
        "messy_contacts_clean.xlsx", "messy_sales_clean.xlsx", "seller_bank_2026_11_report.xlsx",
        "shopee_income_2026_11_payout_report.xlsx", "tiktok_settlements_2026_11_payout_report.xlsx"])
    assert [p.name for p in inbox.iterdir() if p.is_file() and not p.name.startswith(".")] == \
        [p.name for p in inbox.iterdir() if p.is_file() and p.name in ("HOW THIS FOLDER WORKS.txt", "watch_log.txt")]
    report = pd.read_excel(inbox / "Reports" / "shopee_income_2026_11_payout_report.xlsx", sheet_name="Bank check")
    assert report["Status"].astype(str).str.startswith("Matched").any()   # the bank statement in the pile was used
    for name, strays in (("shopee_income_2026_11", 1), ("lazada_transactions_2026_11", 0),
                         ("tiktok_settlements_2026_11", 0)):
        problems = pd.read_excel(inbox / "Reports" / f"{name}_payout_report.xlsx", sheet_name="Problems")
        assert (problems["Type"] == "Bank deposit").sum() == strays        # never another platform's deposits


def test_supplier_statement_before_any_ledger_waits_then_is_checked(inbox, market):
    _drop(market, inbox, "kopi_king_statement_nov2026.csv")
    watch.run(_watch_args(inbox))
    assert _names(inbox / watch.WAITING) == ["kopi_king_statement_nov2026.csv"]
    assert _names(inbox / "Reports") == []
    _drop(market, inbox, "payables_ledger_2026_11.xlsx")
    watch.run(_watch_args(inbox))
    assert _names(inbox / watch.WAITING) == []
    assert _names(inbox / "Reports") == ["kopi_king_statement_nov2026_supplier_report.xlsx"]


def test_a_later_bank_statement_rechecks_earlier_payout_reports(inbox, market, capsys):
    _drop(market, inbox, "tiktok_settlements_2026_11.csv")
    watch.run(_watch_args(inbox))
    report = inbox / "Reports" / "tiktok_settlements_2026_11_payout_report.xlsx"
    assert (pd.read_excel(report, sheet_name="Bank check")["Status"] == "No bank statement given").all()
    capsys.readouterr()
    _drop(market, inbox, "seller_bank_2026_11.csv")
    args = _watch_args(inbox)
    watch.run(args)                                                     # sorts the statement, queues the re-check
    assert "Re-checking 1 earlier report" in capsys.readouterr().out
    sheet = pd.read_excel(report, sheet_name="Bank check")
    status = sheet.loc[sheet["Platform"] == "TikTok Shop", "Status"]
    assert len(status) == 13 and status.astype(str).str.startswith(("Matched", "Nothing")).all()


def test_older_statement_inbox_is_moved_into_the_new_layout(tmp_path, monkeypatch):
    sample.make_all(tmp_path / "data")
    root = tmp_path / "toolkit"
    old = root / "Statement Inbox"
    (old / "Done").mkdir(parents=True)
    (old / "Reports").mkdir()
    shutil.copy(tmp_path / "data" / "bank_a_single_amount.csv", old / "Done" / "oct.csv")
    shutil.copy(tmp_path / "data" / "messy_contacts.csv", old / "Done" / "people.csv")
    (old / "Reports" / "oct_report.xlsx").write_bytes(b"x")
    monkeypatch.setattr(watch, "DEFAULT_FOLDER", root / "Inbox")
    monkeypatch.setattr(watch, "OLD_FOLDERS", [old])
    notes = watch.setup_folders(root / "Inbox")
    new = root / "Inbox"
    assert not old.exists() and not (new / "Done").exists()
    assert _names(new / "Filed" / "Bank statements") == ["oct.csv"]
    assert _names(new / "Filed" / "Contact lists") == ["people.csv"]
    assert _names(new / "Reports") == ["oct_report.xlsx"]                # existing reports kept
    assert any("Renamed" in n for n in notes) and any("Moved 2" in n for n in notes)
    assert "Drop ANY file" in (new / "HOW THIS FOLDER WORKS.txt").read_text()


def test_an_old_watcher_still_running_blocks_the_move_and_stop_finds_it(tmp_path, monkeypatch, capsys):
    root = tmp_path / "toolkit"
    old = root / "Statement Inbox"
    old.mkdir(parents=True)
    (old / watch.LOCK_NAME).write_text("999999")
    monkeypatch.setattr(watch, "DEFAULT_FOLDER", root / "Inbox")
    monkeypatch.setattr(watch, "OLD_FOLDERS", [old])
    with pytest.raises(SystemExit) as e:
        watch.setup_folders(root / "Inbox")
    assert "Stop automatic reports" in str(e.value)
    watch.stop_running(root / "Inbox")
    assert not (old / watch.LOCK_NAME).exists()


def test_scanned_or_ordinary_pdfs_are_filed_as_documents(inbox, tmp_path):
    _pdf_libs()
    from reportlab.pdfgen import canvas
    letter = canvas.Canvas(str(inbox / "letter.pdf"))
    letter.drawString(72, 720, "Dear Yee Tar, thank you for your order. Regards, Kopi King")
    letter.save()
    blank = canvas.Canvas(str(inbox / "scan.pdf"))
    blank.rect(50, 50, 200, 200)                                         # a picture, no text: like a scan
    blank.save()
    watch.run(_watch_args(inbox))
    assert _names(inbox / "Filed" / "Documents") == ["letter.pdf", "scan.pdf"]
    assert _names(inbox / watch.ATTENTION) == []


def test_inbox_leaves_its_own_notes_and_folders_alone(inbox, capsys):
    (inbox / "watch_window.log").write_text("log")
    (inbox / "a folder").mkdir()
    watch.run(_watch_args(inbox))
    assert (inbox / "watch_window.log").exists() and (inbox / "HOW THIS FOLDER WORKS.txt").exists()
    assert (inbox / "a folder").is_dir()
    assert "Ignoring the folder 'a folder'" in capsys.readouterr().out


def test_a_shopping_refund_on_a_card_is_not_mistaken_for_a_seller_payout():
    groups = pd.DataFrame({"Platform": ["TikTok Shop"], "Key": ["a"], "Date": pd.to_datetime(["2026-11-20"]),
                           "Orders": [1], "Amount": [40.0]})
    deposits = pd.DataFrame({"Date": pd.to_datetime(["2026-11-21", "2026-11-24"]),
                             "Description": ["TIKTOK PTE LTD SETTLEMENT",
                                             "Debit Card Transaction TIKTOK SHOP SINGAPORE SGP 21NOV 4628-4500-6605-5741"],
                             "Amount": [40.0, 6.5], "Source": ["b", "b"]})
    out, extra = payout.match_deposits(groups, deposits)
    assert out["Status"].iloc[0] == "Matched" and extra.empty
