"""Data Toolkit: one command-line tool for the boring spreadsheet and file jobs.

    python toolkit.py finance statement.csv         bank statement -> categorised spending report
    python toolkit.py clean messy.xlsx              any messy spreadsheet -> clean data + profile
    python toolkit.py merge jan.csv feb.csv         combine many files into one
    python toolkit.py contacts people.csv           clean a customer/member list
    python toolkit.py files Downloads               tidy a messy folder (preview first, undo anytime)
    python toolkit.py watch                         automatic reports: save a statement in the inbox folder, done
    python toolkit.py payout shopee.xlsx --bank statement.pdf   check marketplace payouts reached your bank
    python toolkit.py supplier statement.pdf --ledger ledger.xlsx   check a supplier statement against your books
    python toolkit.py learn report.xlsx             save categories you typed in a report as rules
    python toolkit.py demo                          try everything on fake sample data

Add --help after any tool name for its options, e.g.  python toolkit.py finance --help
"""
import argparse
import sys

from tools import clean, contacts, files, finance, learn, merge, payout, supplier, watch

TOOLS = {
    "finance": (finance, "Bank/card statements -> categorised spending report with budget check"),
    "clean": (clean, "Clean any messy spreadsheet: dates, numbers, case, duplicates, with a full profile"),
    "merge": (merge, "Combine many CSV/Excel files (monthly, per branch) into one table"),
    "contacts": (contacts, "Clean a contact list: names, emails, phone numbers, duplicates"),
    "files": (files, "Tidy a messy folder into sub-folders (preview first, undo anytime)"),
    "payout": (payout, "Check Shopee / Lazada / TikTok Shop payouts against your bank statement"),
    "supplier": (supplier, "Check a supplier's statement of account against your payables ledger"),
    "learn": (learn, "Save the categories you typed into a report's Uncategorised sheet as rules"),
    "watch": (watch, "Automatic reports: save a statement in one folder and the report appears by itself"),
}


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="toolkit.py", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="tool", metavar="tool")
    for name, (module, text) in TOOLS.items():
        p = sub.add_parser(name, help=text, description=text)
        module.add_arguments(p)
        p.set_defaults(func=module.run)
    d = sub.add_parser("demo", help="Run every tool on fake sample data and save the results in demo_output/")
    d.set_defaults(func=None)

    args = parser.parse_args(argv)
    if not args.tool:
        parser.print_help()
        return 0
    if args.tool == "demo":
        import demo
        demo.run_demo()
        return 0
    args.func(args)
    return 0


if __name__ == "__main__":
    sys.exit(main())
