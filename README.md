# Data Toolkit

One toolkit for the boring finance and file jobs: turn bank statements into spending reports, check Shopee / Lazada / TikTok Shop payouts against the bank, reconcile supplier statements against your books, clean any messy spreadsheet, merge files, tidy contact lists and organise messy folders. Or just drop any file into one **Inbox** folder and it is sorted and reported for you.

Everything runs on your own computer. Nothing is uploaded anywhere.

![Spending report](docs/finance-report.png)

*All screenshots use the fake sample data in `sample_data/`, with problems planted on purpose.*

| Tool | What it does | Example |
|---|---|---|
| `finance` | Bank/card statements into a categorised monthly report, with budget check | `python toolkit.py finance statement.csv` |
| `clean` | Cleans **any** messy spreadsheet: dates, numbers, capitalisation, duplicates, plus a column profile | `python toolkit.py clean messy.xlsx` |
| `merge` | Combines many CSV/Excel files (one per month or branch) into one table | `python toolkit.py merge jan.csv feb.csv` |
| `payout` | Marketplace settlements (Shopee, Lazada, TikTok Shop) checked order by order and matched to your bank deposits | `python toolkit.py payout shopee.xlsx --bank statement.pdf` |
| `supplier` | A supplier's statement of account reconciled against your payables ledger | `python toolkit.py supplier statement.pdf --ledger ledger.xlsx` |
| `watch` | One Inbox folder: drop any file in, it is identified, sorted and turned into a report | `python toolkit.py watch` |
| `contacts` | Cleans a customer/member list: names, emails, phone numbers, duplicates | `python toolkit.py contacts people.csv` |
| `files` | Sorts a messy folder (like Downloads) into sub-folders, with preview and undo | `python toolkit.py files "C:\\Users\\You\\Downloads"` |
| `demo` | Runs every tool on fake sample data so you can see the results | `python toolkit.py demo` |

## Quick start

```bash
git clone https://github.com/yeetar27/data-toolkit.git
cd data-toolkit
pip install -r requirements.txt

python toolkit.py demo
```

Open the `demo_output` folder to see a finished report from each tool.

**Windows tip:** open the project folder in File Explorer, click the address bar, type `cmd` and press Enter. Then run the commands above. If `python` is not recognised, try `py` instead.

Every tool has its own options: `python toolkit.py finance --help`.

---

## finance: bank statements to spending report

```bash
python toolkit.py finance statement.csv
python toolkit.py finance sep.csv oct.csv nov.csv          # several statements, one report
python toolkit.py finance statement.csv --budget budget.csv
python toolkit.py finance statement.csv --month 2026-11
python toolkit.py finance statement.pdf                  # PDF statements too (see below)
```

- **Works with most banks without setup.** It finds the table inside the file (skipping account-info lines and footer totals) and recognises one signed Amount column, separate Debit/Credit columns, and card statements where purchases are positive.
- **Reads messy values:** `$1,200.50`, `(45.00)`, `12.30 DR`, and dates like `03/11/2026`, `3 Nov 2026`, `2026-11-03`.
- **Auto-categorises** with about 1,000 keyword rules (`rules/categories.csv`), focused on Singapore merchants. Specific merchants are checked before generic words.
- **Handles money correctly:** transfers between your own accounts and money moved into investments are not counted as spending; refunds reduce spending. PayNow payments to other people count as spending (category `Transfers Out`) unless a rule says they are your own accounts, and money you receive never reduces spending. Overlapping statements are counted once.
- **Budget check:** give it a file with lines like `Food & Dining,400` (monthly amounts) and get a Budget vs Actual sheet that shows what is over budget.
- **Flags possible duplicates instead of deleting them** (two identical coffees on one day can be real).

Report sheets: Summary, By Category, Budget vs Actual, Category by Month, Top Expenses, Uncategorised, Transactions, Notes.

**If your bank's file isn't detected**, say which columns to use:

```bash
python toolkit.py finance statement.csv --map "date=Txn Date,description=Details,amount=Amt"
python toolkit.py finance statement.csv --map "date=Date,description=Narrative,debit=Out,credit=In"
```

Other options: `--currency "$"`, `--month-first` (US-style dates), `--spend-sign positive` (if auto-detect guessed wrong).

### Customising categories

Create a file called `my_rules.csv` next to `toolkit.py`:

```
keyword,category
koufu,Lunch Club
my gym name,Fitness
```

Your rules are checked **before** the built-in ones and stay private (`my_*` is ignored by git). Matching ignores upper/lower case and looks for the keyword at the start of a word, so `rent` matches `RENT` but not `PARENTS`. The first matching line wins. Rules for `Income` and `Refund` only apply to money coming in, so `fiverr` can be income when you get paid and a business expense when you pay.

---


### Teach it new merchants without editing any file

Every report has an **Uncategorised** sheet listing merchants no rule matched, with a yellow **Your category** column:

1. Type a category next to each merchant (pick from the drop-down, or type `+Pets` to create a new category). Edit the **Keyword** column if the suggested piece of the name is wrong.
2. Save the report.
3. The watcher adds one line per merchant to `my_rules.csv` and rebuilds your reports, so those merchants are labelled from now on. Anything it cannot use (an unknown category, a keyword that is not in the description) is skipped with a message that says why, and nothing wrong is ever saved.

Not using the watcher? Run `python toolkit.py learn "path\to\report.xlsx"` for the same result.

### PDF statements

Many banks (DBS eStatements included) only give you a PDF. Install the one extra library, then use the PDF exactly like a CSV:

```bash
pip install -r requirements-pdf.txt        # or: pip install pdfplumber
python toolkit.py finance statement.pdf
python toolkit.py finance sep.pdf oct.pdf nov.pdf
```

- **No bank-specific code.** It finds the table header (Date / Description / Withdrawal / Deposit / Balance, or a single Amount column), places every number under its column, and joins descriptions that wrap onto a second line. If there is no header it reads lines like `03 NOV  KOUFU  5.60`.
- **It checks its own work.** When the PDF has a running balance it verifies every row against it and prints a WARNING if anything does not add up. Without a balance column, compare the totals with your statement.
- **Dates with no year** (`03 NOV`) take the year from the statement date. Use `--year 2026` if it guessed wrong.
- **Password-protected PDFs** ask for the password in the terminal (hidden, never saved, never put on the command line).
- **Scans and photos cannot be read**, only PDFs that contain real text, which is what banks produce.
- Layouts differ between banks. If one is misread, open an issue with a copy that has your name, account number and real amounts blanked out.

## payout: are your marketplace payouts all there?

```bash
python toolkit.py payout shopee_income.xlsx lazada_transactions.csv tiktok_settlements.csv --bank statement.pdf
```

Marketplaces pay one lump sum after taking commission, service and transaction fees, vouchers, shipping and refunds. This tool reads the settlement export from Seller Centre (one row per order, or one row per fee line) and:

- breaks every order into **sales, fees, discounts and vouchers, shipping and refunds**, and shows fees as a % of sales,
- checks each order's payout adds up, and flags **negative payouts** (refunds and clawbacks) and **unusually high fees** (`--high-fee 25` sets the %),
- matches every payout to a **bank deposit**, also when several days were paid out together as one weekly deposit,
- lists payouts that **never reached the bank**, deposits that were **short**, and marketplace deposits with **no settlement record**.

![Payout problems](docs/payout-check.png)

The `Problems` sheet is the to-do list. Try it with `sample_data/shopee_income_2026_11.xlsx`, `lazada_transactions_2026_11.csv`, `tiktok_settlements_2026_11.csv` and `seller_bank_2026_11.csv`, which contain planted problems. Export layouts change: if a file is not recognised the message says which columns were missing.

## supplier: does your supplier agree with your books?

```bash
python toolkit.py supplier supplier_statement.pdf --ledger payables_ledger.xlsx
```

![Supplier check](docs/supplier-check.png)

Lines up a supplier's statement of account (PDF, CSV or Excel) with your payables ledger, invoice by invoice:

- **matched**, including invoice numbers written differently (`AH-01041` vs `AH1041`) and payments with different references but the same amount and date,
- **amount differs** (a typo in your books, or a price the supplier changed),
- **on their statement but not in your books**, and **in your books but not on their statement** (payments in transit, credit notes not applied),
- **entered twice**,
- both balances, the difference, and how much of it the lines explain (ideally all of it).

The ledger can hold every supplier: the right one is picked from the invoice numbers or the name on the statement (`--supplier "Name"` to choose). Lines in your books dated after the statement date are left out, and a "balance brought forward" is compared against your older lines in one total.

## watch: one Inbox for every file

```bash
python toolkit.py watch
```

Leave this running and drop **any** file into the **Inbox** folder (inside the toolkit folder, next to `toolkit.py`). Within a few seconds it is identified and sorted:

| You drop in | What happens |
|---|---|
| Bank or card statement (PDF, CSV, Excel) | spending report in `Reports` |
| Shopee / Lazada / TikTok Shop settlement | payout check against the bank statements already filed |
| Supplier statement of account | checked against your newest payables ledger |
| Payables ledger | kept; waiting supplier statements are checked against it straight away |
| Contact list / any other spreadsheet | cleaned copy in `Reports` |
| Anything else (photo, document, zip, audio...) | filed by type: `Filed/Images`, `Filed/Documents`... |

- **Originals are sorted** into `Filed/<kind>` (`Filed/Bank statements`, `Filed/Supplier statements`...), or `Needs attention` with a `.problem.txt` note saying why. Nothing is ever deleted or overwritten.
- **Order does not matter.** A supplier statement that arrives before any ledger waits in `Waiting for ledger`. A new bank statement re-checks earlier payout reports; a new ledger re-checks earlier supplier reports.
- **It never touches half-downloaded files.** It waits until the file stops growing (`.crdownload` and other temporary files are ignored).
- **Edit `my_rules.csv` or `budget.csv` and your statement reports rebuild themselves.** If a report is open in Excel it waits until you close it.
- **Password-protected PDFs** ask for the password (hidden, never saved to disk; remembered in memory until you stop it).
- Upgrading from an older version: a `Statement Inbox` folder is renamed to `Inbox` and its `Done` files are sorted into `Filed` automatically.
- Options: `--folder "C:\some\folder"` to watch a different folder, `--no-open` to stop reports opening in Excel, `--once` to process what is there and stop.

**Without a black window:** run it with `--hidden` (the `Start automatic reports - no window.vbs` file does this). Messages go to `watch_window.log` in the Inbox, a pop-up appears if a file cannot be read, and a PDF password is asked for in a small pop-up. Stop it with `python toolkit.py watch --stop` (the `Stop automatic reports.bat` file).

The `.gitignore` blocks the Inbox and everything in it, so your files are never uploaded to GitHub.

## clean: any messy spreadsheet

```bash
python toolkit.py clean messy.xlsx
python toolkit.py clean messy.xlsx --calc "Revenue=Unit Price*Qty" --group-by Category
python toolkit.py clean messy.xlsx --drop-missing "Email,Name" --sort-by Date
```

No fixed column names. It works out whether each column holds dates, numbers or text, then:

- tidies extra spaces and removes blank rows and empty columns
- converts dates to one format and numbers (`$1.80`, `12 pcs`) to real numbers
- makes capitalisation consistent (`KOPI`, `kopi`, `Kopi` become one value)
- removes exact duplicate rows (they are listed on a **Removed Rows** sheet, not lost)
- leaves IDs, phone numbers and codes alone, so `0123` stays `0123`
- lists anything it could not read on a **Needs Review** sheet instead of guessing

Output sheets: Clean Data, Needs Review, Removed Rows, Column Profile, Quick Stats, Group Summary (optional), Cleaning Log. Summing prices makes no sense, so price-like columns are averaged in summaries; use `--calc` to build a Revenue column.

## merge: combine many files

```bash
python toolkit.py merge sales_*.csv -o all_sales.xlsx
python toolkit.py merge --folder monthly_reports --clean --group-by Branch
```

Columns are matched by name, ignoring capitalisation, spaces and underscores (`Unit Price`, `unit_price` and `UNIT PRICE` become one column). Each row keeps its **Source File**. A **Column Match** sheet shows which file is missing which column. Add `--clean` to run the cleaner on the merged result.

## contacts: clean a customer or member list

```bash
python toolkit.py contacts people.csv --also-csv
```

- Names tidied (`tan wei ming` becomes `Tan Wei Ming`), emails lower-cased and checked, common domain typos fixed (`gmial.com` to `gmail.com`)
- Singapore phone numbers standardised to `+65 9123 4567`; foreign or invalid numbers are kept as typed and flagged, never guessed
- People with the same email or phone are merged, and blanks are filled in from the duplicate
- A **Needs Review** sheet lists anything a human should check, with the original row number

## files: tidy a messy folder

```bash
python toolkit.py files "C:\Users\YourName\Downloads"            # preview only, nothing moves
python toolkit.py files "C:\Users\YourName\Downloads" --apply    # do it
python toolkit.py files "C:\Users\YourName\Downloads" --undo     # put everything back
python toolkit.py files ~/Downloads --by date --older-than 30      # Mac/Linux
```

Give the full path to the folder (on Windows, right-click the folder, then Copy as path).

Safe by design: previews first, never overwrites a file (clashes become `name (1).pdf`), skips half-finished downloads and hidden files, refuses system folders and your whole home folder, and logs every move so `--undo` restores the last run. `--by type` makes Images/, Documents/ ...; `--by date` makes 2026-11/; `--by type-date` does both. Edit `rules/file_types.csv` to change which extensions go where.

---

## Privacy

**Never commit real statements (CSV, Excel or PDF), contact lists or reports to GitHub.** The `.gitignore` blocks `*.csv`, `*.xlsx`, `*.pdf` and `my_*` everywhere except the fake files in `sample_data/` and `sample_output/`. Do not post screenshots that show real merchants, balances or names.

## Run the tests

```bash
pip install pytest
python -m pytest
```

175 automated tests check parsing, categorisation, and that the same transactions in three different bank layouts produce identical totals. They also check that every planted problem in the marketplace and supplier samples is found (and nothing else is flagged), that the Inbox sorts a mixed pile of files correctly in any order, PDF edge cases, duplicate handling, the file organiser's undo, and every command-line tool. Without the optional PDF libraries the PDF tests are skipped.

## Project structure

```
toolkit.py             the command-line entry point
tools/                 finance.py, payout.py, supplier.py, clean.py, merge.py, contacts.py, files.py, watch.py,
                       learn.py, pdfstatement.py, common.py
rules/                 categories.csv (about 1,000 keywords), file_types.csv
make_sample_data.py    creates fake sample data for every tool
sample_data/           fake input files
sample_output/         example reports
tests/                 automated tests
demo.py                what `toolkit.py demo` runs
```

## Limitations

- Amounts must use `.` as the decimal point (`1,234.50`), not European style.
- Categorisation is keyword-based, not AI. It is transparent and editable, but only knows the merchants in the rules files.
- Phone cleaning is built for Singapore numbers; other countries' numbers are kept as written and flagged.
- PDF statements are read with a generic layout detector, not bank-specific code, so unusual layouts may need a check. Scanned PDFs are not supported.
- Marketplace exports and supplier statements were built and tested against realistic sample layouts, not every real export. If a real file is not recognised, the message names the missing columns.
- Supplier statement PDFs are read from a table with Date, Invoice and Debit / Credit / Amount / Balance columns. Scanned statements are not supported.
- Wallet top-ups (PayLah, GrabPay) are treated as transfers; change this in `my_rules.csv` if you prefer.

## Ideas for next steps

- Optional AI-assisted categorisation for merchants no rule matches
- Recurring-payment detection (find forgotten subscriptions)
- Invoice and receipt reading
- More marketplace layouts (Amazon, Zalora, Qoo10) and more banks (OCBC, UOB)
- Journal entries and a trial balance from a statement

## License

MIT
