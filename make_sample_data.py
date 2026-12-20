"""Creates FAKE data for trying and testing every tool. Nothing here is real.

    python make_sample_data.py

Creates in sample_data/:
    bank_a_single_amount.csv, bank_b_debit_credit.csv, card_c_purchases_positive.csv   (finance)
    budget.csv                                                                           (finance --budget)
    messy_sales.xlsx                                                                     (clean)
    sales_2026_09.csv, sales_2026_10.csv, sales_2026_11.csv                              (merge)
    bank_pdf_account.pdf, card_pdf.pdf                                                   (finance, PDF statements)
    messy_contacts.csv                                                                   (contacts)
    shopee_income_2026_11.xlsx, lazada_transactions_2026_11.csv, tiktok_settlements_2026_11.csv,
    seller_bank_2026_11.csv                                                              (payout)
    payables_ledger_2026_11.xlsx, kopi_king_statement_nov2026.csv,
    ah_huat_statement_nov2026.pdf                                                        (supplier)
The 'files' tool needs a messy folder; make_messy_folder() builds one on demand (see demo.py).
Never commit your own statements or contact lists to GitHub.
"""
import csv
import os
import random
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

DEFAULT_OUT = Path(__file__).parent / "sample_data"


# --------------------------------------------------------------------------
# Finance: the same fake transactions in three bank layouts
# --------------------------------------------------------------------------

def make_transactions(seed=42):
    """Returns a list of (date, description, amount). Money in > 0, money out < 0."""
    rnd = random.Random(seed)
    tx = []
    for year, month in [(2026, 9), (2026, 10), (2026, 11)]:
        first = date(year, month, 1)
        tx.append((date(year, month, 25), "SALARY - ACME PTE LTD", 3200.00))
        tx.append((first + timedelta(days=2), "FAST PAYMENT TO LANDLORD RENT", -1100.00))
        tx.append((first + timedelta(days=4), "NETFLIX.COM", -15.98))
        tx.append((first + timedelta(days=4), "SPOTIFY P1A2B3", -9.90))
        tx.append((first + timedelta(days=9), "SINGTEL MOBILE BILL", -35.00))
        tx.append((first + timedelta(days=14), "PAYNOW TRANSFER TO OWN ACCOUNT", -300.00))
        tx.append((first + timedelta(days=17), "AH HUAT HARDWARE", -42.50))    # no rule: shows 'Uncategorised'
        tx.append((first + timedelta(days=21), "ZXQ TRADING PTE LTD", -88.00))  # no rule
        # Two identical coffees on one day: genuine, should be FLAGGED but kept
        tx.append((first + timedelta(days=11), "STARBUCKS ION ORCHARD", -6.50))
        tx.append((first + timedelta(days=11), "STARBUCKS ION ORCHARD", -6.50))
        for _ in range(rnd.randint(14, 18)):
            d = first + timedelta(days=rnd.randint(0, 27))
            desc, lo, hi = rnd.choice([
                ("KOUFU FOOD COURT", 4, 9), ("MCDONALD'S TAMPINES", 6, 14),
                ("YA KUN KAYA TOAST", 4, 8), ("GRABFOOD *ORDER", 12, 30),
                ("NTUC FAIRPRICE XTRA", 25, 95), ("SHENG SIONG SUPERMARKET", 18, 70),
                ("GRAB* RIDE", 8, 28), ("SIMPLYGO MRT", 1.5, 5),
                ("SHOPEE SINGAPORE", 10, 80), ("GUARDIAN PHARMACY", 8, 35),
                ("GOLDEN VILLAGE CINEMA", 11, 24),
            ])
            tx.append((d, desc, -round(rnd.uniform(lo, hi), 2)))
    tx.append((date(2026, 10, 12), "SHOPEE REFUND", 18.90))
    tx.sort(key=lambda t: (t[0], t[1]))
    return tx


def write_bank_a(tx, out):
    """Single signed Amount column, dates like '03 Nov 2026', amounts with commas, running balance."""
    balance = 2500.00
    with open(out / "bank_a_single_amount.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Date", "Description", "Amount", "Balance"])
        for d, desc, amt in tx:
            balance += amt
            w.writerow([d.strftime("%d %b %Y"), desc, f"{amt:,.2f}", f"{balance:,.2f}"])


def write_bank_b(tx, out):
    """Account info above the table, separate Withdrawals/Deposits, dd/mm/yyyy, and a footer."""
    balance = 2500.00
    with open(out / "bank_b_debit_credit.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Account Statement (SAMPLE)"])
        w.writerow(["Account No:", "000-000000-0 (fake)"])
        w.writerow(["Period:", "01 Sep 2026 to 30 Nov 2026"])
        w.writerow([])
        w.writerow(["Transaction Date", "Transaction Details", "Withdrawals", "Deposits", "Balance"])
        for d, desc, amt in tx:
            balance += amt
            w.writerow([d.strftime("%d/%m/%Y"), desc,
                        f"{-amt:,.2f}" if amt < 0 else "", f"{amt:,.2f}" if amt > 0 else "",
                        f"{balance:,.2f}"])
        w.writerow(["", "TOTAL", "", "", ""])


def write_card_c(tx, out):
    """Credit-card style: purchases POSITIVE, payments/refunds NEGATIVE. ISO dates."""
    with open(out / "card_c_purchases_positive.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Txn Date", "Details", "Amount (SGD)"])
        for d, desc, amt in tx:
            w.writerow([d.isoformat(), desc, f"{-amt:,.2f}"])


def write_budget(out):
    with open(out / "budget.csv", "w", newline="") as f:
        f.write("# category,monthly_budget\ncategory,monthly_budget\n")
        for cat, amt in [("Rent & Housing", 1100), ("Food & Dining", 150), ("Groceries", 180),
                         ("Transport", 60), ("Shopping", 60), ("Subscriptions", 30),
                         ("Entertainment", 25), ("Health", 20)]:
            f.write(f"{cat},{amt}\n")



# --------------------------------------------------------------------------
# Fake PDF statements (need the optional 'reportlab' library to create; reading them needs pdfplumber)
# --------------------------------------------------------------------------

def _wrap(text, width=24):
    """Split a long description over two lines, like banks do."""
    if len(text) <= width:
        return [text]
    cut = text.rfind(" ", 0, width)
    return [text[:cut], text[cut + 1:]] if cut > 0 else [text]


def write_pdf_account(tx, out, name="bank_pdf_account.pdf", encrypt=None, dbs_style=False):
    """Account statement: Date | Description | Withdrawal | Deposit | Balance, several pages,
    wrapped descriptions, repeated headers, page footers, opening and closing balances.

    dbs_style=True also mimics a consolidated bank statement: dd/mm/yyyy dates, "Balance Brought/Carried
    Forward" on every page, stray sideways text in the left margin, and a final Total line followed by legal text."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from reportlab.lib import pdfencrypt

    kwargs = {"encrypt": pdfencrypt.StandardEncryption(encrypt)} if encrypt else {}
    c = canvas.Canvas(str(Path(out) / name), pagesize=A4, **kwargs)
    width, height = A4
    X_DATE, X_DESC, X_WD, X_DEP, X_BAL = 40, 125, 400, 470, 550
    state = {"page": 1, "y": height - 60}

    def header():
        c.setFont("Helvetica-Bold", 11)
        c.drawString(40, height - 40, "SAMPLE BANK ACCOUNT STATEMENT (FAKE DATA)")
        c.setFont("Helvetica", 8)
        c.drawString(40, height - 52, "Account No: 000-000000-0   Statement Period: 01 Sep 2026 to 30 Nov 2026")
        y = height - 80
        c.setFont("Helvetica-Bold", 8)
        c.drawString(X_DATE, y, "Date")
        c.drawString(X_DESC, y, "Description")
        c.drawRightString(X_WD, y, "Withdrawal")
        c.drawRightString(X_DEP, y, "Deposit")
        c.drawRightString(X_BAL, y, "Balance")
        c.setFont("Helvetica", 8)
        state["y"] = y - 14

    def footer():
        c.setFont("Helvetica", 7)
        c.drawString(40, 30, "Sample Bank Ltd. This is a fake statement for testing only.")
        c.drawRightString(width - 40, 30, f"Page {state['page']}")

    def new_page(balance=None):
        if dbs_style and balance is not None:
            c.drawString(X_DESC, state["y"], "Balance Carried Forward")
            c.drawRightString(X_BAL, state["y"], f"{balance:,.2f}")
        footer()
        c.showPage()
        state["page"] += 1
        header()
        if dbs_style and balance is not None:
            c.drawString(X_DESC, state["y"], "Balance Brought Forward")
            c.drawRightString(X_BAL, state["y"], f"{balance:,.2f}")
            state["y"] -= 12

    header()
    balance = 2500.00
    c.drawString(X_DESC, state["y"], "Balance Brought Forward")
    c.drawRightString(X_BAL, state["y"], f"{balance:,.2f}")
    state["y"] -= 12
    total_wd = total_dep = 0.0
    for d, desc, amt in tx:
        lines = _wrap(desc)
        if state["y"] < 80 + 11 * len(lines):
            new_page(balance)
        y = state["y"]
        balance += amt
        if dbs_style and len(lines) == 1 and int(d.day) % 2 == 0:
            c.setFont("Helvetica", 5)
            c.drawString(10, y, "A1234")                       # stray text in the left margin, on the same line
            c.setFont("Helvetica", 8)
        c.drawString(X_DATE, y, d.strftime("%d/%m/%Y") if dbs_style else d.strftime("%d %b %Y"))
        c.drawString(X_DESC, y, lines[0])
        if amt < 0:
            c.drawRightString(X_WD, y, f"{-amt:,.2f}")
            total_wd += -amt
        else:
            c.drawRightString(X_DEP, y, f"{amt:,.2f}")
            total_dep += amt
        c.drawRightString(X_BAL, y, f"{balance:,.2f}")
        for extra in lines[1:]:
            y -= 10
            if dbs_style:                                       # margin text sitting on its own line between the two
                c.setFont("Helvetica", 5)
                c.drawString(10, y + 5, "Reg")
                c.setFont("Helvetica", 8)
            c.drawString(X_DESC, y, extra)
        state["y"] = y - 12
    if state["y"] < 120:
        new_page()
    c.drawString(X_DESC, state["y"], "Balance Carried Forward")
    c.drawRightString(X_BAL, state["y"], f"{balance:,.2f}")
    state["y"] -= 14
    c.drawString(X_DESC, state["y"], "Total Balance Carried Forward in SGD:" if dbs_style else "Total Withdrawals/Deposits")
    c.drawRightString(X_WD, state["y"], f"{total_wd:,.2f}")
    c.drawRightString(X_DEP, state["y"], f"{total_dep:,.2f}")
    if dbs_style:
        footer()
        c.showPage()
        state["page"] += 1
        c.setFont("Helvetica", 8)
        c.drawString(X_DATE, height - 60, "01/01/2026")                  # legal notes with a date at the left edge
        c.drawString(X_DESC, height - 60, "Important notice: please check this statement carefully 99.99")
    footer()
    c.save()


def write_pdf_card(tx, out, name="card_pdf.pdf", header=True, statement_date="30 Nov 2026", year_in_date=False):
    """Card statement: dates like '03 NOV' with NO year, one Amount column, 'CR' on credits."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(str(Path(out) / name), pagesize=A4)
    width, height = A4
    X_DATE, X_DESC, X_AMT = 40, 110, 500
    y = height - 40
    c.setFont("Helvetica-Bold", 11)
    c.drawString(40, y, "SAMPLE CREDIT CARD STATEMENT (FAKE DATA)")
    y -= 12
    c.setFont("Helvetica", 8)
    c.drawString(40, y, f"Statement Date: {statement_date}    Card No: 0000-0000-0000-0000")
    y -= 28
    if header:
        c.setFont("Helvetica-Bold", 8)
        c.drawString(X_DATE, y, "Date")
        c.drawString(X_DESC, y, "Description")
        c.drawRightString(X_AMT, y, "Amount (S$)")
        y -= 14
    c.setFont("Helvetica", 8)
    for d, desc, amt in tx:
        if y < 60:
            c.showPage()
            c.setFont("Helvetica", 8)
            y = height - 60
        shown = d.strftime("%d %b %Y").upper() if year_in_date else d.strftime("%d %b").upper()
        c.drawString(X_DATE, y, shown)
        c.drawString(X_DESC, y, desc)
        text = f"{abs(amt):,.2f}" + (" CR" if amt > 0 else "")
        c.drawRightString(X_AMT, y, text) if amt < 0 else c.drawRightString(X_AMT + 16, y, text)
        y -= 12
    c.drawString(X_DESC, y - 8, "TOTAL AMOUNT DUE")
    c.save()

# --------------------------------------------------------------------------
# Clean: a messy sales sheet
# --------------------------------------------------------------------------

PRODUCTS = {
    "Kopi": ("Drinks", 1.80), "Teh Peng": ("Drinks", 2.20), "Milo Dinosaur": ("Drinks", 3.50),
    "Chicken Rice": ("Food", 5.00), "Nasi Lemak": ("Food", 4.50), "Laksa": ("Food", 6.00),
    "Kaya Toast Set": ("Breakfast", 4.80), "Soft Boiled Eggs": ("Breakfast", 2.00),
}
STAFF = ["Alice Tan", "Ben Lim", "Siti Rahman", "Raj Kumar"]


def _messy_sales_rows(rnd, start, days, n):
    rows = []
    for _ in range(n):
        d = start + timedelta(days=rnd.randint(0, days))
        name = rnd.choice(list(PRODUCTS))
        cat, price = PRODUCTS[name]
        qty = rnd.randint(1, 12)
        staff = rnd.choice(STAFF)
        rows.append({
            "Date": d.strftime(rnd.choice(["%d/%m/%Y", "%Y-%m-%d", "%d %b %Y", "%d-%m-%y"])),
            "Item": rnd.choice([name, name.upper(), name.lower(), f"  {name} "]),
            "Category": rnd.choice([cat, cat.lower(), f"{cat} "]),
            "Unit Price": rnd.choice([price, f"${price:.2f}", f"{price:.2f}", f"S${price}"]),
            "Qty": rnd.choice([qty, str(qty), f"{qty} pcs"]),
            "Staff": rnd.choice([staff, staff.upper(), f" {staff}"]),
        })
    return rows


def write_messy_sales(out, seed=42):
    rnd = random.Random(seed)
    df = pd.DataFrame(_messy_sales_rows(rnd, date(2026, 7, 1), 152, 180))
    df = pd.concat([df, df.sample(15, random_state=1)], ignore_index=True)       # accidental double entries
    blank = pd.DataFrame([{c: None for c in df.columns}] * 8)                    # blank rows
    df = pd.concat([df, blank], ignore_index=True)
    for i in rnd.sample(range(len(df) - 8), 6):                                  # missing values
        df.loc[i, rnd.choice(["Qty", "Unit Price"])] = None
    df = df.sample(frac=1, random_state=7).reset_index(drop=True)
    df.to_excel(out / "messy_sales.xlsx", index=False, sheet_name="Sales")


# --------------------------------------------------------------------------
# Merge: one file per month, headers typed slightly differently each time
# --------------------------------------------------------------------------

def write_monthly_sales(out, seed=5):
    rnd = random.Random(seed)
    layouts = [  # (file, headers, extra column?)
        ("sales_2026_09.csv", ["Date", "Item", "Unit Price", "Qty", "Branch"], date(2026, 9, 1)),
        ("sales_2026_10.csv", ["date", "item", "unit_price", "qty", "branch"], date(2026, 10, 1)),
        ("sales_2026_11.csv", ["DATE", "ITEM", "UNIT PRICE", "QTY", "BRANCH", "Notes"], date(2026, 11, 1)),
    ]
    for fname, headers, start in layouts:
        with open(out / fname, "w", newline="") as f:
            w = csv.writer(f)
            w.writerow(headers)
            for _ in range(25):
                d = start + timedelta(days=rnd.randint(0, 27))
                item = rnd.choice(list(PRODUCTS))
                price = PRODUCTS[item][1]
                row = [d.strftime(rnd.choice(["%d/%m/%Y", "%Y-%m-%d"])), item.upper() if rnd.random() < .3 else item,
                       f"${price:.2f}" if rnd.random() < .5 else price, rnd.randint(1, 10),
                       rnd.choice(["Tampines", "Jurong", "Bishan", "tampines"])]
                if len(headers) == 6:
                    row.append(rnd.choice(["", "", "promo day", "late entry"]))
                w.writerow(row)


# --------------------------------------------------------------------------
# Contacts
# --------------------------------------------------------------------------

def write_messy_contacts(out):
    rows = [
        ["Full Name", "Email", "Mobile", "Company"],
        ["  tan wei ming ", "WEIMING.TAN@GMAIL.COM", "9123 4567", "acme pte ltd"],
        ["TAN WEI MING", "weiming.tan@gmial.com", "+65 9123-4567", ""],               # duplicate of the first
        ["siti rahman", "siti@hotmail.com", "6591234568", "Rahman Catering"],
        ["Raj Kumar", "raj.kumar@", "81234567", "Kumar & Sons"],                        # broken email
        ["", "", "98765432", ""],                                                       # no name
        ["Lim Mei Ling", "meiling@yahooo.com", "12345", ""],                            # typo + short phone
        ["ALICE WONG", "alice.wong@company.com.sg", "+60 12-345 6789", "Wong Trading"],  # foreign number
        ["Ben Lim", "ben@lim.sg", "", ""],
        ["ben lim", "BEN@LIM.SG", "8000 1234", "Lim Pte Ltd"],                          # duplicate: fills in phone
        ["", "", "", ""],
        ["Nur Aisyah", "", "", ""],                                                     # no way to contact
    ]
    with open(out / "messy_contacts.csv", "w", newline="") as f:
        csv.writer(f).writerows(rows)


# --------------------------------------------------------------------------
# A messy folder, for the 'files' tool
# --------------------------------------------------------------------------

def make_messy_folder(folder):
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    names = ["holiday1.jpg", "holiday2.PNG", "invoice_nov.pdf", "resume.docx", "budget.xlsx", "notes.txt",
             "setup.exe", "song.mp3", "clip.mp4", "archive.zip", "script.py", "slides.pptx", "book.epub",
             "data.csv", "random.xyz", "README", "unfinished.crdownload", "report (1).pdf", "report.pdf"]
    rnd = random.Random(3)
    for n in names:
        p = folder / n
        p.write_text("fake " + n)
        when = datetime(2026, rnd.choice([9, 10, 11]), rnd.randint(1, 28), 12, 0).timestamp()
        os.utime(p, (when, when))
    return folder


# --------------------------------------------------------------------------

# --------------------------------------------------------------------------
# Marketplace payouts: Shopee (one row per order), Lazada (one row per fee line), TikTok Shop,
# and the seller's bank statement. Problems are planted on purpose so the payout tool has something to find.
# --------------------------------------------------------------------------

PLANTED = {
    "shopee_short_order": 7,                    # the 7th Shopee order is paid S$2.00 less than its fees explain
    "shopee_high_fee_order": 14,                # the 14th: fees are 35% of the sale
    "shopee_refund_order": 21,                  # the 21st: refunded, so a negative payout
    "shopee_missing_week": 3,                   # this week's withdrawal never reached the bank
    "lazada_short_statement": "LZ-2026-11-W3",  # the bank deposit is S$15.00 short
}


def _orders(rnd, prefix, count, start=date(2026, 11, 1)):
    for i in range(1, count + 1):
        day = start + timedelta(days=(i - 1) * 27 // count)
        yield f"{prefix}{day:%y%m%d}{i:05d}", day, round(rnd.uniform(18, 140), 2), i


def write_marketplace(out):
    rnd = random.Random(7)
    bank_in = []                                                   # (date, description, amount)

    # Shopee income report: title lines, then one row per order; payouts released 3-5 days later
    rows, by_day = [], {}
    for order, day, price, n in _orders(rnd, "SG", 28):
        voucher = -round(price * 0.05, 2) if rnd.random() < 0.3 else 0.0
        commission, service = -round(price * 0.06, 2), -round(price * 0.04, 2)
        transaction = -round(price * 0.02, 2)
        buyer_ship, actual_ship = 2.99, -round(rnd.choice([3.5, 4.2, 5.0]), 2)
        refund = 0.0
        if n == PLANTED["shopee_high_fee_order"]:
            price, voucher = 20.00, 0.0
            commission, service, transaction = -4.00, -2.00, -1.00
        if n == PLANTED["shopee_refund_order"]:
            refund = -price
        released = round(price + voucher + commission + service + transaction + buyer_ship + actual_ship + refund, 2)
        if n == PLANTED["shopee_short_order"]:
            released = round(released - 2.00, 2)
        paid = day + timedelta(days=rnd.choice([3, 4, 5]))
        rows.append([order, day.strftime("%Y-%m-%d"), paid.strftime("%Y-%m-%d"), price, voucher, commission,
                     service, transaction, buyer_ship, actual_ship, refund, released])
        by_day[paid] = round(by_day.get(paid, 0) + released, 2)
    header = ["Order ID", "Order Creation Date", "Payout Completed Date", "Original Product Price", "Seller Voucher",
              "Commission Fee", "Service Fee", "Transaction Fee", "Shipping Fee Paid by Buyer", "Actual Shipping Fee",
              "Refund Amount", "Total Released Amount"]
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Income"
    ws.append(["Shopee Income Report (SAMPLE, not real)"])
    ws.append(["Shop: Demo Kopi Store", "Period: 01 Nov 2026 - 30 Nov 2026"])
    ws.append([])
    ws.append(header)
    for r in sorted(rows, key=lambda r: r[2]):
        ws.append(r)
    wb.save(out / "shopee_income_2026_11.xlsx")
    # Shopee pays the seller balance out once a week (every Monday)
    week, weeks = 0, {}
    for paid in sorted(by_day):
        monday = paid + timedelta(days=(7 - paid.weekday()) % 7 or 7)
        weeks[monday] = round(weeks.get(monday, 0) + by_day[paid], 2)
    for week, (monday, amount) in enumerate(sorted(weeks.items()), start=1):
        if week != PLANTED["shopee_missing_week"]:
            bank_in.append((monday, "SHOPEE SINGAPORE PRIVATE LIMITED SELLER PAYOUT", amount))
    bank_in.append((date(2026, 11, 19), "SHOPEE SINGAPORE PRIVATE LIMITED", 512.30))   # no settlement record

    # Lazada transaction statement: one row per fee line, grouped into weekly statements
    lines = []
    statements = {}
    for order, day, price, n in _orders(rnd, "LZ", 16):
        week_no = min(4, (day.day - 1) // 7 + 1)
        statement = f"LZ-2026-11-W{week_no}"
        parts = [("Item Price Credit", price), ("Commission", -round(price * 0.05, 2)),
                 ("Payment Fee", -round(price * 0.02, 2)), ("Shipping Fee (Paid By Customer)", 1.99),
                 ("Shipping Fee Paid by Seller", -4.30)]
        if rnd.random() < 0.3:
            parts.append(("Promotional Charges Vouchers", -round(price * 0.08, 2)))
        for name, amount in parts:
            lines.append([day.strftime("%d %b %Y"), name, order, f"{amount:.2f}", "Released", statement])
            statements[statement] = round(statements.get(statement, 0) + amount, 2)
    with open(out / "lazada_transactions_2026_11.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Transaction Date", "Fee Name", "Order No.", "Amount", "Release Status", "Statement"])
        w.writerows(lines)
    for statement, amount in sorted(statements.items()):
        week_no = int(statement[-1])
        paid = date(2026, 11, 1) + timedelta(days=7 * week_no + 2)
        if statement == PLANTED["lazada_short_statement"]:
            amount = round(amount - 15.00, 2)
        bank_in.append((paid, "LAZADA SOUTH EAST ASIA PTE LTD", amount))

    # TikTok Shop settlements: one row per order or adjustment, paid out the next day
    with open(out / "tiktok_settlements_2026_11.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Order/adjustment ID", "Type", "Order settled time", "Total revenue", "TikTok Shop commission fee",
                    "Transaction fee", "Affiliate commission", "Shipping cost", "Refund amount",
                    "Total settlement amount"])
        daily = {}
        for order, day, price, n in _orders(rnd, "TT", 12):
            settled = day + timedelta(days=7)
            fees = [-round(price * 0.0428, 2), -round(price * 0.03, 2), -round(price * 0.1, 2) if rnd.random() < 0.4
                    else 0.0, -3.20]
            total = round(price + sum(fees), 2)
            w.writerow([order, "Order", settled.strftime("%Y/%m/%d"), price, *fees, 0.0, total])
            daily[settled] = round(daily.get(settled, 0) + total, 2)
        refund_day = date(2026, 11, 24)
        w.writerow(["TT-ADJ-0001", "Refund", refund_day.strftime("%Y/%m/%d"), 0.0, 0.0, 0.0, 0.0, 0.0, -25.90,
                    -25.90])
        daily[refund_day] = round(daily.get(refund_day, 0) - 25.90, 2)
    for settled, amount in sorted(daily.items()):
        if amount > 0:
            bank_in.append((settled + timedelta(days=1), "TIKTOK PTE LTD SETTLEMENT", amount))

    # The seller's bank statement: the deposits above plus everyday business spending
    spend = [(date(2026, 11, 2), "GIRO - SP SERVICES", -88.60), (date(2026, 11, 5), "NINJA VAN SINGAPORE", -64.00),
             (date(2026, 11, 12), "PAYNOW TRANSFER TO AH HUAT PACKAGING", -1200.00),
             (date(2026, 11, 20), "FAIRPRICE XTRA", -45.30), (date(2026, 11, 27), "SINGTEL MOBILE", -42.00)]
    with open(out / "seller_bank_2026_11.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Transaction Date", "Transaction Details", "Withdrawals", "Deposits"])
        for d, desc, amt in sorted(bank_in + spend):
            w.writerow([d.strftime("%d/%m/%Y"), desc, f"{-amt:,.2f}" if amt < 0 else "",
                        f"{amt:,.2f}" if amt > 0 else ""])


# --------------------------------------------------------------------------
# Supplier statements and a payables ledger (problems planted on purpose)
# --------------------------------------------------------------------------

def write_suppliers(out):
    ledger = [
        # date, supplier, invoice no, description, debit (payments), credit (invoices)
        ("2026-10-20", "Ah Huat Packaging Pte Ltd", "AH-1030", "Invoice - carton boxes", "", 1200.00),
        ("2026-11-03", "Ah Huat Packaging Pte Ltd", "AH-1038", "Invoice - bubble wrap", "", 860.00),
        ("2026-11-07", "Ah Huat Packaging Pte Ltd", "AH-1039", "Invoice - tape", "", 450.00),        # typo: really 405
        ("2026-11-10", "Ah Huat Packaging Pte Ltd", "AH-1040", "Invoice - mailers", "", 312.50),
        ("2026-11-11", "Ah Huat Packaging Pte Ltd", "AH-1040", "Invoice - mailers", "", 312.50),      # entered twice
        ("2026-11-12", "Ah Huat Packaging Pte Ltd", "AH1041", "Invoice - labels", "", 98.00),
        ("2026-11-15", "Ah Huat Packaging Pte Ltd", "PMT-5521", "Payment - PayNow", 1200.00, ""),
        ("2026-11-28", "Ah Huat Packaging Pte Ltd", "PMT-5602", "Payment - PayNow", 860.00, ""),  # not received yet
        ("2026-12-02", "Ah Huat Packaging Pte Ltd", "AH-1047", "Invoice - boxes", "", 150.00),   # after statement date
        ("2026-11-04", "Kopi King Supplies", "INV-2201", "Invoice - coffee beans", "", 640.00),
        ("2026-11-18", "Kopi King Supplies", "INV-2209", "Invoice - condensed milk", "", 220.00),
        ("2026-11-25", "Kopi King Supplies", "PAY-0099", "Payment - GIRO", 640.00, ""),
        ("2026-11-09", "Lim Brothers Trading", "LB/7781", "Invoice - cups", "", 330.00),
    ]
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Payables"
    ws.append(["Payables ledger - Demo Kopi Store (SAMPLE, not real)"])
    ws.append([])
    ws.append(["Date", "Supplier", "Invoice No", "Description", "Debit", "Credit"])
    for row in ledger:
        ws.append(list(row))
    wb.save(out / "payables_ledger_2026_11.xlsx")

    with open(out / "kopi_king_statement_nov2026.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Kopi King Supplies (SAMPLE)"])
        w.writerow(["Statement of Account for Demo Kopi Store", "", "", "30 Nov 2026"])
        w.writerow([])
        w.writerow(["Date", "Reference", "Type", "Amount"])
        w.writerows([["04/11/2026", "INV-2201", "Invoice", "640.00"], ["18/11/2026", "INV-2209", "Invoice", "220.00"],
                     ["25/11/2026", "PAY-0099", "Payment received", "640.00"],
                     ["27/11/2026", "CN-77", "Credit Note", "40.00"]])          # credit note missing from your books
    try:
        write_supplier_pdf(out)
    except ImportError:
        pass


def write_supplier_pdf(out):
    """Ah Huat Packaging's statement of account as a PDF (Date | Invoice No | Description | Debit | Credit | Balance)."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    lines = [("16/11/2026", "RCPT-889", "Payment received - thank you", None, 1200.00),
             ("03/11/2026", "AH-1038", "Bubble wrap", 860.00, None), ("07/11/2026", "AH-1039", "Packing tape", 405.00, None),
             ("10/11/2026", "AH-1040", "Mailer bags", 312.50, None), ("12/11/2026", "AH-01041", "Labels", 98.00, None),
             ("22/11/2026", "AH-1043", "Carton boxes", 275.00, None)]           # AH-1043 is not in your books
    lines.sort(key=lambda r: datetime.strptime(r[0], "%d/%m/%Y"))
    c = canvas.Canvas(str(out / "ah_huat_statement_nov2026.pdf"), pagesize=A4)
    y = 800
    for text, size in (("Ah Huat Packaging Pte Ltd", 14), ("STATEMENT OF ACCOUNT (SAMPLE, not real)", 11),
                       ("To: Demo Kopi Store        Statement date: 30/11/2026", 9)):
        c.setFont("Helvetica-Bold" if size > 9 else "Helvetica", size)
        c.drawString(40, y, text)
        y -= 20
    y -= 10
    xs = {"date": 40, "ref": 110, "desc": 190, "debit": 400, "credit": 470, "balance": 545}
    c.setFont("Helvetica-Bold", 9)
    for key, label in (("date", "Date"), ("ref", "Invoice No"), ("desc", "Description")):
        c.drawString(xs[key], y, label)
    for key, label in (("debit", "Debit"), ("credit", "Credit"), ("balance", "Balance")):
        c.drawRightString(xs[key], y, label)
    y -= 18
    c.setFont("Helvetica", 9)
    balance = 1200.00
    c.drawString(xs["date"], y, "01/11/2026")
    c.drawString(xs["desc"], y, "Balance brought forward")
    c.drawRightString(xs["balance"], y, f"{balance:,.2f}")
    y -= 15
    for d, ref, desc, debit, credit in lines:
        balance += (debit or 0) - (credit or 0)
        c.drawString(xs["date"], y, d)
        c.drawString(xs["ref"], y, ref)
        c.drawString(xs["desc"], y, desc)
        if debit:
            c.drawRightString(xs["debit"], y, f"{debit:,.2f}")
        if credit:
            c.drawRightString(xs["credit"], y, f"{credit:,.2f}")
        c.drawRightString(xs["balance"], y, f"{balance:,.2f}")
        y -= 15
    y -= 10
    c.setFont("Helvetica-Bold", 9)
    c.drawString(xs["desc"], y, "Closing balance")
    c.drawRightString(xs["balance"], y, f"{balance:,.2f}")
    c.setFont("Helvetica", 8)
    c.drawString(40, 40, "Please pay within 30 days. Page 1 of 1")
    c.save()


def make_all(out=DEFAULT_OUT):
    out = Path(out)
    out.mkdir(parents=True, exist_ok=True)
    tx = make_transactions()
    write_bank_a(tx, out)
    write_bank_b(tx, out)
    write_card_c(tx, out)
    write_budget(out)
    write_messy_sales(out)
    write_monthly_sales(out)
    write_messy_contacts(out)
    write_marketplace(out)
    write_suppliers(out)
    try:                                   # the sample PDFs need the optional 'reportlab' library
        write_pdf_account(tx, out)
        write_pdf_card(tx, out)
    except ImportError:
        print("(skipped the sample PDFs: pip install reportlab to create them)")
    return tx


if __name__ == "__main__":
    tx = make_all()
    print(f"Created fake sample files in {DEFAULT_OUT}/ ({len(tx)} fake bank transactions per statement)")
