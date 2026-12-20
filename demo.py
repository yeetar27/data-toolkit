"""`python toolkit.py demo`: runs every tool on fake data so you can see what each one does."""
import shutil
import tempfile
from pathlib import Path

import make_sample_data
from tools import clean, contacts, files, finance, merge, payout, supplier

HERE = Path(__file__).resolve().parent


class Args:
    """Tiny stand-in for parsed command-line options."""
    def __init__(self, **kw):
        self.__dict__.update(kw)


def banner(text):
    print(f"\n{'=' * 70}\n{text}\n{'=' * 70}")


def run_demo(out_dir="demo_output"):
    out = Path(out_dir)
    out.mkdir(exist_ok=True)
    data = out / "sample_data"
    data.mkdir(exist_ok=True)
    make_sample_data.make_all(data)

    banner("1/7  FINANCE: three bank statements -> one spending report with budget check")
    finance.run(Args(inputs=[str(data / "bank_a_single_amount.csv")], output=str(out / "finance_report.xlsx"),
                     rules=None, budget=str(data / "budget.csv"), currency="S$", month=None, map=None,
                     month_first=False, spend_sign="auto"))

    if (data / "bank_pdf_account.pdf").exists():
        try:
            import pdfplumber  # noqa: F401  (optional)
            print("\n--- the same finance tool on a PDF statement ---")
            finance.run(Args(inputs=[str(data / "bank_pdf_account.pdf")],
                             output=str(out / "finance_report_from_pdf.xlsx"), rules=None,
                             budget=str(data / "budget.csv"), currency="S$", month=None, map=None,
                             month_first=False, spend_sign="auto", year=None))
        except ImportError:
            print("\n(PDF demo skipped: pip install pdfplumber to enable PDF statements)")

    banner("2/7  CLEAN: a messy sales spreadsheet")
    clean.run(Args(input=str(data / "messy_sales.xlsx"), output=str(out / "sales_clean.xlsx"), sheet=None,
                   keep_duplicates=False, drop_missing="Qty", sort_by="Date", group_by="Category",
                   calc="Revenue=Unit Price*Qty",
                   month_first=False))

    banner("3/7  MERGE: three monthly files with differently-typed headers")
    merge.run(Args(inputs=[str(data / "sales_2026_*.csv")], folder=None, output=str(out / "sales_merged.xlsx"),
                   sheet=None, clean=True, group_by="Branch"))

    banner("4/7  CONTACTS: a messy customer list")
    contacts.run(Args(input=str(data / "messy_contacts.csv"), output=str(out / "contacts_clean.xlsx"),
                      sheet=None, country_code="65", also_csv=True))

    banner("5/7  PAYOUT: Shopee, Lazada and TikTok Shop payouts checked against the bank statement")
    payout.run(Args(inputs=[str(data / n) for n in ("shopee_income_2026_11.xlsx", "lazada_transactions_2026_11.csv",
                                                    "tiktok_settlements_2026_11.csv")],
                    bank=[str(data / "seller_bank_2026_11.csv")], output=str(out / "payout_report.xlsx"), high_fee=25))

    banner("6/7  SUPPLIER: a supplier's statement of account checked against your payables ledger")
    supplier.run(Args(statement=str(data / "kopi_king_statement_nov2026.csv"),
                      ledger=str(data / "payables_ledger_2026_11.xlsx"), supplier=None,
                      output=str(out / "supplier_report.xlsx")))

    banner("7/7  FILES: tidy a messy folder (preview, apply, then undo)")
    folder = make_sample_data.make_messy_folder(Path(tempfile.mkdtemp()) / "Downloads")
    base = dict(folder=str(folder), by="type", older_than=0, types=None, undo=False)
    files.run(Args(apply=False, **base))
    files.run(Args(apply=True, **base))
    files.run(Args(apply=False, **{**base, "undo": True}))
    shutil.rmtree(folder.parent, ignore_errors=True)

    banner("Done")
    print(f"Open the reports in the '{out}' folder:")
    for f in sorted(out.glob("*.xlsx")) + sorted(out.glob("*.csv")):
        print(f"  {f.name}")
