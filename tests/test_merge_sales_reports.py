"""Tests for merge_sales_reports. No network; all files go to tmp_path."""

import pandas as pd
import pytest
from openpyxl import load_workbook

import merge_sales_reports as msr

HEADER = "order_id,order_date,product,category,region,quantity,unit_price\n"


def write_csv(tmp_path, name, body):
    path = tmp_path / name
    path.write_text(HEADER + body)
    return path


def test_load_sales_parses_messy_formats(tmp_path):
    f = write_csv(tmp_path, "sales_2026-11.csv",
                  'ORD-1,11/15/2026, wireless mouse ,electronics, north , 3 ,$29.99\n'
                  'ORD-2,15 Nov 2026,Wireless Mouse,Electronics,NORTH,1,29.99\n'
                  'ORD-3,2026/11/20,Standing Desk Bundle,Furniture,West,1,"$1,249.00"\n')
    df, malformed, duplicates = msr.load_sales([f])
    assert malformed == 0 and duplicates == 0
    assert len(df) == 3
    # Casing variants collapse to one product / region spelling.
    assert set(df[df["order_id"].isin(["ORD-1", "ORD-2"])]["product"]) == \
        {"Wireless Mouse"}
    assert set(df[df["order_id"].isin(["ORD-1", "ORD-2"])]["region"]) == {"North"}
    bundle = df[df["order_id"] == "ORD-3"].iloc[0]
    assert bundle["unit_price"] == 1249.00 and bundle["revenue"] == 1249.00
    assert set(df["month"]) == {"2026-11"}


def test_load_sales_drops_malformed_and_duplicates(tmp_path):
    oct_file = write_csv(tmp_path, "sales_2026-10.csv",
                         "ORD-1,2026-10-05,Desk Lamp,Home Office,South,2,34.99\n"
                         "ORD-2,not-a-date,Desk Lamp,Home Office,South,1,34.99\n"
                         "ORD-3,2026-10-06,Desk Lamp,Home Office,South,two,34.99\n"
                         "ORD-4,2026-10-07,Webcam HD,Electronics,North,1,\n")
    nov_file = write_csv(tmp_path, "sales_2026-11.csv",
                         # Same order exported again next month, plus a
                         # late-October order that lands in the Nov file.
                         "ORD-1,2026-10-05,Desk Lamp,Home Office,South,2,34.99\n"
                         "ORD-5,2026-10-31,Notebook Pack,Stationery,Central,2,12.5\n")
    df, malformed, duplicates = msr.load_sales([oct_file, nov_file])
    assert malformed == 3
    assert duplicates == 1
    assert list(df["order_id"]) == ["ORD-1", "ORD-5"]
    # Grouped by actual order_date, not by the file it arrived in.
    assert set(df["month"]) == {"2026-10"}


def test_summarize_totals_and_shares(tmp_path):
    f = write_csv(tmp_path, "sales_2026-10.csv",
                  "ORD-1,2026-10-05,Desk Lamp,Home Office,South,2,50.00\n"
                  "ORD-2,2026-10-06,Desk Lamp,Home Office,North,1,50.00\n"
                  "ORD-3,2026-11-01,Webcam HD,Electronics,North,1,50.00\n")
    df, _, _ = msr.load_sales([f])
    summaries = msr.summarize(df)
    monthly = summaries["monthly"].set_index("Month")
    assert monthly.loc["2026-10", "Revenue"] == 150.00
    assert monthly.loc["2026-10", "Avg Order Value"] == 75.00
    product = summaries["product"].set_index("Product")
    assert product.loc["Desk Lamp", "Revenue"] == 150.00
    assert product.loc["Desk Lamp", "Revenue Share %"] == 75.0
    region = summaries["region"].set_index("Region")
    assert region.loc["North", "Revenue"] == 100.00


def test_load_sales_no_files_raises():
    with pytest.raises(ValueError, match="No sales CSV files"):
        msr.load_sales([])


def test_load_sales_missing_column_raises(tmp_path):
    bad = tmp_path / "sales_2026-10.csv"
    bad.write_text("order_id,order_date\nORD-1,2026-10-05\n")
    with pytest.raises(ValueError, match="missing required column"):
        msr.load_sales([bad])


def test_summarize_all_malformed_raises(tmp_path):
    f = write_csv(tmp_path, "sales_2026-10.csv",
                  "ORD-1,not-a-date,Desk Lamp,Home Office,South,1,34.99\n")
    df, malformed, _ = msr.load_sales([f])
    assert df.empty and malformed == 1
    with pytest.raises(ValueError, match="No valid sales rows"):
        msr.summarize(df)


def test_main_end_to_end(tmp_path):
    data_dir = tmp_path / "data"
    data_dir.mkdir()
    (data_dir / "sales_2026-10.csv").write_text(
        HEADER + "ORD-1,2026-10-05,Desk Lamp,Home Office,South,2,$34.99\n")
    out = tmp_path / "report.xlsx"
    msr.main([str(out), "--input-dir", str(data_dir)])
    wb = load_workbook(out)
    assert wb.sheetnames == ["Summary", "Monthly Summary", "Product Summary",
                             "Region Summary", "All Transactions"]
    assert wb["All Transactions"].max_row == 2  # header + 1 order
    summary = pd.read_excel(out, sheet_name="Monthly Summary")
    assert summary.iloc[0]["Revenue"] == pytest.approx(69.98)
