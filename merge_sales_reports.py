"""Merge monthly sales CSV exports into one formatted Excel report.

What it does
------------
- Reads every sales_YYYY-MM.csv in the sample_data folder (or a folder
  given with --input-dir)
- Standardizes columns; tolerates mixed date formats
  (2026-11-15, 11/15/2026, 15 Nov 2026, 2026/11/15), currency symbols
  and thousands separators in prices ("$1,249.00"), stray whitespace
  and inconsistent casing in product / category / region
- Drops malformed rows and duplicate order IDs, counting both
  (nothing disappears silently)
- Builds monthly revenue, product, and region summaries with pandas.
  Orders are grouped by their actual order_date, not by file name, so
  a late-November order exported in the December file still lands in
  November.
- Writes a formatted .xlsx: Summary dashboard (with a bar chart),
  Monthly Summary, Product Summary, Region Summary, and the combined
  transaction-level data

Usage
-----
    python merge_sales_reports.py [output.xlsx] [--input-dir FOLDER]
    python merge_sales_reports.py --version

Defaults: sample_data/sales_*.csv -> output/sales_report.xlsx
"""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path

import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

__version__ = "0.1.0"

logger = logging.getLogger(__name__)


def _app_dir() -> Path:
    """Folder the program lives in (the .exe folder when frozen)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _resource_dir() -> Path:
    """Folder holding bundled files (PyInstaller one-file extraction dir)."""
    return Path(getattr(sys, "_MEIPASS", _app_dir()))


BASE_DIR = _app_dir()
REQUIRED_COLUMNS = ["order_id", "order_date", "product", "category",
                    "region", "quantity", "unit_price"]
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
MONEY = '"$"#,##0.00'


def default_input_files(input_dir: Path | None = None) -> list[Path]:
    """Find sales_*.csv files: explicit folder, else next to the program,
    then the bundled samples.

    If none are found (e.g. the .exe was moved on its own), ask the user
    for the folder containing the monthly CSV files.
    """
    if input_dir is not None:
        return sorted(Path(input_dir).glob("sales_*.csv"))
    for folder in (BASE_DIR / "sample_data", _resource_dir() / "sample_data"):
        files = sorted(folder.glob("sales_*.csv"))
        if files:
            return files
    entered = input("No sales_*.csv files found. Enter the folder "
                    "containing your monthly sales CSV files: ").strip().strip('"')
    return sorted(Path(entered).glob("sales_*.csv"))


def pause_if_double_clicked() -> None:
    """Keep the console open when run by double-clicking the .exe."""
    if getattr(sys, "frozen", False) and len(sys.argv) == 1:
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass


def _canonicalize(series: pd.Series) -> pd.Series:
    """Unify casing/whitespace variants of a text column.

    ``" wireless mouse "``, ``"Wireless Mouse"`` and ``"WIRELESS MOUSE"``
    all become the most common original spelling, so product names such
    as ``USB-C Hub`` are not mangled by naive title-casing.
    """
    cleaned = (series.astype("string").str.strip()
               .str.replace(r"\s+", " ", regex=True).fillna(""))
    key = cleaned.str.lower()
    def pick(variants: pd.Series) -> str:
        # Most common spelling wins; on a tie prefer mixed case over
        # ALL-CAPS / all-lowercase ("North" over "NORTH").
        counts = variants.value_counts()
        best = counts[counts == counts.max()].index
        mixed = [v for v in best if v != v.upper() and v != v.lower()]
        return mixed[0] if mixed else best[0].title()

    display = (pd.DataFrame({"key": key, "value": cleaned})
               .query("value != ''")
               .groupby("key")["value"]
               .agg(pick))
    return key.map(display).fillna("")


def load_sales(files: list[Path]) -> tuple[pd.DataFrame, int, int]:
    """Load and clean monthly sales CSVs.

    Returns ``(df, malformed_dropped, duplicates_removed)``. A row is
    malformed when its date, quantity, unit price, product or order ID
    is missing/unparseable, or its quantity is not positive. Later rows
    repeating an already-seen ``order_id`` (the same order exported in
    two monthly files) are removed as duplicates; the first copy wins.
    """
    if not files:
        raise ValueError("No sales CSV files given.")
    frames = []
    for f in files:
        frame = pd.read_csv(f, dtype=str, keep_default_na=False)
        frame.columns = [str(c).strip().lower() for c in frame.columns]
        missing = [c for c in REQUIRED_COLUMNS if c not in frame.columns]
        if missing:
            raise ValueError(
                f"{f.name} is missing required column(s): "
                + ", ".join(missing)
                + ". Expected columns: " + ", ".join(REQUIRED_COLUMNS))
        frames.append(frame[REQUIRED_COLUMNS])
    df = pd.concat(frames, ignore_index=True)

    for col in ["order_id", "product", "category", "region"]:
        df[col] = _canonicalize(df[col]) if col != "order_id" else (
            df[col].astype("string").str.strip().fillna(""))
    df["order_date"] = pd.to_datetime(df["order_date"].astype("string").str.strip(),
                                      errors="coerce", format="mixed")
    df["quantity"] = pd.to_numeric(
        df["quantity"].astype("string").str.strip().str.replace(",", "", regex=False),
        errors="coerce")
    df["unit_price"] = pd.to_numeric(
        df["unit_price"].astype("string").str.strip()
        .str.replace(r"[$,\s]", "", regex=True),
        errors="coerce")

    before = len(df)
    valid = (df["order_date"].notna() & df["quantity"].notna()
             & df["unit_price"].notna() & (df["quantity"] > 0)
             & (df["product"] != "") & (df["order_id"] != ""))
    df = df[valid].copy()
    malformed = before - len(df)

    before = len(df)
    df = df.drop_duplicates(subset=["order_id"], keep="first")
    duplicates = before - len(df)
    if duplicates:
        logger.warning("Removed %d duplicate order row(s) "
                       "(same order_id exported more than once).", duplicates)

    df["quantity"] = df["quantity"].astype(int)
    df["revenue"] = (df["quantity"] * df["unit_price"]).round(2)
    df["month"] = df["order_date"].dt.to_period("M").astype(str)
    df = df.sort_values("order_date").reset_index(drop=True)
    return df, malformed, duplicates


def summarize(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Aggregate cleaned sales by month, product and region."""
    if df.empty:
        raise ValueError("No valid sales rows to summarize — every row "
                         "was malformed or a duplicate.")
    monthly = (
        df.groupby("month")
        .agg(orders=("order_id", "count"), units=("quantity", "sum"),
             revenue=("revenue", "sum"))
        .reset_index()
        .rename(columns={"month": "Month", "orders": "Orders",
                         "units": "Units Sold", "revenue": "Revenue"})
    )
    monthly["Avg Order Value"] = (monthly["Revenue"] / monthly["Orders"]).round(2)

    product = (
        df.groupby("product")
        .agg(orders=("order_id", "count"), units=("quantity", "sum"),
             revenue=("revenue", "sum"))
        .reset_index()
        .rename(columns={"product": "Product", "orders": "Orders",
                         "units": "Units Sold", "revenue": "Revenue"})
        .sort_values("Revenue", ascending=False)
    )
    product["Revenue Share %"] = (product["Revenue"] / product["Revenue"].sum() * 100).round(1)

    region = (
        df.groupby("region")
        .agg(orders=("order_id", "count"), revenue=("revenue", "sum"))
        .reset_index()
        .rename(columns={"region": "Region", "orders": "Orders",
                         "revenue": "Revenue"})
        .sort_values("Revenue", ascending=False)
    )
    return {"monthly": monthly, "product": product, "region": region}


def style_sheet(ws, money_cols: list[int]) -> None:
    """Apply header styling, filters, column widths and money formats."""
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        width = max(len(str(c.value or "")) for c in col_cells) + 2
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width, 13), 40)
    for col in money_cols:
        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=col).number_format = MONEY


def write_workbook(df: pd.DataFrame, summaries: dict[str, pd.DataFrame],
                   dropped: int, duplicates: int, out_path: Path) -> None:
    """Write the summary dashboard, breakdowns and transactions to .xlsx."""
    detail = df[["order_id", "order_date", "product", "category", "region",
                 "quantity", "unit_price", "revenue"]].copy()
    detail.columns = ["Order ID", "Order Date", "Product", "Category",
                      "Region", "Quantity", "Unit Price", "Revenue"]
    detail["Order Date"] = detail["Order Date"].dt.date

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summaries["monthly"].to_excel(writer, sheet_name="Monthly Summary", index=False)
        summaries["product"].to_excel(writer, sheet_name="Product Summary", index=False)
        summaries["region"].to_excel(writer, sheet_name="Region Summary", index=False)
        detail.to_excel(writer, sheet_name="All Transactions", index=False)

        wb = writer.book
        style_sheet(wb["Monthly Summary"], money_cols=[4, 5])
        style_sheet(wb["Product Summary"], money_cols=[4])
        style_sheet(wb["Region Summary"], money_cols=[3])
        style_sheet(wb["All Transactions"], money_cols=[7, 8])

        # Dashboard sheet at the front with headline numbers + chart.
        ws = wb.create_sheet("Summary", 0)
        ws["A1"] = "Sales Report Summary"
        ws["A1"].font = Font(size=16, bold=True, color="1F4E79")
        stats = [
            ("Months covered", f"{summaries['monthly']['Month'].iloc[0]} to "
                               f"{summaries['monthly']['Month'].iloc[-1]}"),
            ("Total orders", len(df)),
            ("Total revenue", round(df["revenue"].sum(), 2)),
            ("Average order value", round(df["revenue"].mean(), 2)),
            ("Top product by revenue", summaries["product"]["Product"].iloc[0]),
            ("Malformed rows dropped while merging", dropped),
            ("Duplicate orders removed", duplicates),
        ]
        for i, (label, value) in enumerate(stats, start=3):
            ws.cell(row=i, column=1, value=label).font = Font(bold=True)
            cell = ws.cell(row=i, column=2, value=value)
            if "revenue" in label.lower() or "value" in label.lower():
                cell.number_format = MONEY
        ws.column_dimensions["A"].width = 38
        ws.column_dimensions["B"].width = 24

        chart = BarChart()
        chart.title = "Revenue by Month"
        chart.y_axis.title = "Revenue ($)"
        chart.x_axis.title = "Month"
        monthly_ws = wb["Monthly Summary"]
        data = Reference(monthly_ws, min_col=4, min_row=1,
                         max_row=monthly_ws.max_row)
        cats = Reference(monthly_ws, min_col=1, min_row=2,
                         max_row=monthly_ws.max_row)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.legend = None
        ws.add_chart(chart, "A10")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Parse command-line arguments (output path optional)."""
    parser = argparse.ArgumentParser(
        description="Merge monthly sales CSVs into a formatted Excel report.")
    parser.add_argument("output", nargs="?", type=Path,
                        help="output .xlsx (default: output/sales_report.xlsx)")
    parser.add_argument("--input-dir", type=Path, default=None,
                        help="folder containing sales_YYYY-MM.csv files "
                             "(default: sample_data next to the program)")
    parser.add_argument("--version", action="version",
                        version=f"%(prog)s {__version__}")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    logging.basicConfig(level=logging.WARNING,
                        format="%(levelname)s: %(message)s")
    args = parse_args(argv)
    out_path = args.output if args.output is not None else \
        BASE_DIR / "output" / "sales_report.xlsx"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    files = default_input_files(args.input_dir)
    if not files:
        raise SystemExit("No sales_*.csv files found. Put monthly files named "
                         "sales_YYYY-MM.csv in a sample_data folder next to "
                         "the program (or pass --input-dir) and run it again.")
    df, dropped, duplicates = load_sales(files)
    write_workbook(df, summarize(df), dropped, duplicates, out_path)

    print(f"Merged {len(files)} files, {len(df)} orders "
          f"({dropped} malformed rows dropped, "
          f"{duplicates} duplicate orders removed)")
    print(f"Total revenue: ${df['revenue'].sum():,.2f}")
    print(f"Output: {out_path}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:  # keep the error visible on double-click
        print(f"\nError: {exc}")
        pause_if_double_clicked()
        raise SystemExit(1)
    pause_if_double_clicked()
