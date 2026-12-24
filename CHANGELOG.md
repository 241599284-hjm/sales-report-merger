# Changelog

All notable changes to this project are documented here. The format is
based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and
this project adheres to [Semantic Versioning](https://semver.org/).

## [0.1.0] - 2026-12-23

### Added

- Initial release: merge monthly `sales_YYYY-MM.csv` exports into one
  formatted Excel report (`Summary` dashboard with revenue-by-month
  chart, `Monthly Summary`, `Product Summary`, `Region Summary`,
  `All Transactions`).
- Tolerant parsing of real-world export quirks: mixed date formats
  (`2026-11-15`, `11/15/2026`, `15 Nov 2026`, `2026/11/15`), currency
  symbols and thousands separators in prices (`"$1,249.00"`), stray
  whitespace, and inconsistent casing in product/category/region.
- Malformed rows (bad date, non-numeric quantity/price, missing
  product or order ID) dropped and counted; duplicate `order_id` rows
  removed and counted. Nothing disappears silently.
- Orders grouped by their actual `order_date`, not by file name.
- Command-line interface with optional output path, `--input-dir`,
  and `--version`.
- Bundled fictional sample data (`sample_data/sales_2026-10.csv` …
  `sales_2026-12.csv`) demonstrating the dirty-data shapes above.
- Pytest test suite under `tests/`.
- Windows `.exe` packaging via PyInstaller
  (`merge_sales_reports.spec`, `build_exe.bat`, GitHub Actions
  workflow).
