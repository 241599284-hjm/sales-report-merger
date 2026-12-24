# Sales Report Merger

![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)
![License: MIT](https://img.shields.io/badge/license-MIT-green)
![Version 0.1.0](https://img.shields.io/badge/version-0.1.0-informational)

A small Python automation tool that merges monthly sales CSV exports into one
formatted Excel report with summaries and a chart. This is a **portfolio
sample project** built with fictional data to demonstrate multi-file CSV
merging, aggregation, and Excel reporting with pandas and openpyxl.

## The problem it solves

Many small businesses export sales data one month at a time and then rebuild
the same summary spreadsheet by hand every month. This script takes all the
monthly files at once and produces the finished report — monthly, product, and
region breakdowns — in a single run.

## What it does

- Reads every `sales_YYYY-MM.csv` file in the data folder
- Tolerates the quirks of real exports: mixed date formats
  (`2026-11-15`, `11/15/2026`, `15 Nov 2026`, `2026/11/15`), currency
  symbols and thousands separators in prices (`"$1,249.00"`), stray
  whitespace, and inconsistent casing (` wireless mouse `, `NORTH`) in
  product / category / region
- Drops malformed rows and duplicate order IDs, and reports how many of each
  were removed (nothing disappears silently)
- Computes revenue per order and aggregates by month, product, and region.
  Orders are grouped by their actual `order_date`, not by file name, so a
  late-November order exported in the December file still lands in November
- Writes a formatted Excel workbook with a summary dashboard and a
  revenue-by-month bar chart

## Input / output

- **Input:** monthly CSV files named `sales_YYYY-MM.csv` with columns
  `order_id, order_date, product, category, region, quantity, unit_price`
  (see `sample_data/` — all data is fictional, Oct–Dec 2026, and deliberately
  includes the dirty shapes above: alternate date formats, `$`-prices, a
  duplicated order row, a November order in the December file, blank lines,
  `not-a-date` rows, a word quantity `two`, and missing values)
- **Output:** `output/sales_report.xlsx` with five sheets:
  - `Summary` — headline numbers plus the revenue-by-month chart
  - `Monthly Summary` — orders, units, revenue, average order value per month
  - `Product Summary` — revenue and revenue share per product
  - `Region Summary` — orders and revenue per region
  - `All Transactions` — the combined, cleaned transaction list

### Example run (bundled sample data)

Actual output of running the script on the bundled sample:

```console
$ python merge_sales_reports.py output/sales_report.xlsx
WARNING: Removed 1 duplicate order row(s) (same order_id exported more than once).
Merged 3 files, 337 orders (8 malformed rows dropped, 1 duplicate orders removed)
Total revenue: $130,118.99
Output: output/sales_report.xlsx
```

Monthly revenue in that report: Oct 2026 $29,450.40 (85 orders),
Nov 2026 $42,009.22 (111 orders), Dec 2026 $58,659.37 (141 orders).
Top product by revenue: Standing Desk.

## Run it with Python

```bash
pip install -r requirements.txt
python merge_sales_reports.py                   # uses the sample data
python merge_sales_reports.py my_report.xlsx    # custom output path
python merge_sales_reports.py --input-dir data/ # read sales_*.csv from data/
python merge_sales_reports.py --version
```

To use your own data, either replace the files in `sample_data/` with your
monthly exports (keep the `sales_YYYY-MM.csv` naming) or point `--input-dir`
at the folder that holds them.

### Parameters

| Argument | Default | Meaning |
| --- | --- | --- |
| `output` (positional, optional) | `output/sales_report.xlsx` | Excel report to write (parent folders are created) |
| `--input-dir FOLDER` | `sample_data/` next to the script/.exe, else the bundled samples | Folder containing `sales_YYYY-MM.csv` files |
| `--version` | — | Print the version and exit |

There is no config file; the expected column names are the
`REQUIRED_COLUMNS` constant at the top of `merge_sales_reports.py` if your
export uses different headers (rename them in the CSV, or adapt the
constant).

## Run it as a Windows .exe (no Python needed)

If a prebuilt `SalesReportMerger.exe` is provided (for example from the
GitHub Actions artifact or a release download), just double-click it:

- With no setup, it runs on the bundled sample data and writes
  `output/sales_report.xlsx` next to the .exe.
- To report on your own sales, create a `sample_data` folder next to the .exe
  and put your `sales_YYYY-MM.csv` files in it, then double-click again. Files
  next to the .exe always take priority over the bundled samples.
- If no data files are found at all, the program asks you to enter the folder
  path instead of crashing.
- The console window stays open when double-clicked so you can read the result
  or any error message.

## Build the .exe yourself (developers, Windows)

PyInstaller cannot cross-compile, so the .exe must be built on Windows:

- **Easiest:** double-click `build_exe.bat` (requires Python 3.10+). It
  installs dependencies and produces `dist\SalesReportMerger.exe`.
- **Manually:**
  ```bat
  pip install -r requirements.txt pyinstaller
  pyinstaller --clean --noconfirm merge_sales_reports.spec
  ```
- **GitHub Actions:** `.github/workflows/build-exe.yml` builds the .exe on a
  `windows-latest` runner and uploads it as a downloadable artifact. Note the
  workflow file must sit at the repository root, i.e. this project folder
  should be the root of its GitHub repository.

## Project structure

```
sales-report-merger/
├── merge_sales_reports.py    # the tool (single file)
├── sample_data/
│   ├── sales_2026-10.csv     # fictional monthly exports
│   ├── sales_2026-11.csv
│   └── sales_2026-12.csv
├── tests/
│   ├── conftest.py
│   └── test_merge_sales_reports.py
├── output/                   # generated report (git-ignored)
├── requirements.txt          # pandas, openpyxl
├── requirements-dev.txt      # + pytest, for running the tests
├── merge_sales_reports.spec  # PyInstaller config
├── build_exe.bat             # one-click Windows .exe build
├── .github/workflows/build-exe.yml
├── CHANGELOG.md
└── LICENSE                   # MIT
```

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest -q
```

The suite covers messy-format parsing (alternate dates, `$`/thousands
prices, casing variants), malformed-row and duplicate-order removal,
grouping by actual order date, summary totals/shares, missing-column and
empty-input errors, and an end-to-end run that checks the generated
workbook. Tests write only to temporary directories and never touch
`sample_data/`.

## FAQ / limitations

- **What counts as a malformed row?** Missing/unparseable date, quantity, or
  unit price; missing product or order ID; or a non-positive quantity.
  Dropped rows are counted in the console output and on the `Summary` sheet,
  but the rows themselves are not kept — fix them in the source export if
  they matter.
- **Returns/refunds (negative quantities)?** Not supported yet: they are
  treated as malformed and dropped. See the roadmap.
- **Duplicate order IDs:** the first occurrence wins, later copies are
  removed and counted — the usual case is the same order exported in two
  monthly files. If your system legitimately reuses order IDs across
  channels, this will undercount.
- **Currencies:** prices are assumed to be plain numbers in one currency;
  `$` signs and thousands commas are stripped. Other currency symbols or
  European decimal commas (`12,50`) are not parsed.
- **Ambiguous dates:** `11/15/2026` is read month-first (US style). A
  day-first export (`15/11/2026`) will parse, but `05/11/2026` would be
  read as May 11, not 5 November. ISO dates (`2026-11-15`) are safest.
- **Product name variants:** casing/whitespace variants are unified to the
  most common spelling, but genuinely different names (`Wireless Mouse` vs
  `Mouse, Wireless`) stay separate products.
- **Taxes, discounts, shipping:** revenue is simply `quantity × unit_price`;
  there is no handling of tax or discount columns.

## Roadmap

Not yet implemented — listed honestly rather than implied:

- [ ] Returns/refunds as negative-quantity rows in the summaries
- [ ] Keep dropped malformed rows on a separate "Rejected Rows" sheet
- [ ] Column-mapping config for exports with different header names
- [ ] Year-over-year comparison sheet when 13+ months are present
- [ ] Accept `.xlsx` monthly exports as well as CSV

## Tech

Python 3.10+, pandas, openpyxl (including native Excel charts). Single-file
.exe packaging via PyInstaller (`merge_sales_reports.spec`). MIT licensed —
see `LICENSE`.
