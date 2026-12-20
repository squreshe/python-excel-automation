"""
Excel/CSV cleanup and summary report
------------------------------------
Merges several messy sales exports (CSV or Excel), cleans them and writes
one tidy Excel report with summary sheets.

Cleaning steps:
  - normalise column names (e.g. "Order Date " / "order_date" -> order_date)
  - trim whitespace and fix inconsistent text (" north", "NORTH" -> North)
  - parse dates in mixed formats
  - convert numbers stored as text ("1,234.50", "€ 99") to numbers
  - drop exact duplicate rows and rows missing required fields
  - log every fix in a "Data quality" sheet

Usage:
  python clean_and_report.py                       # uses sample_data_*.csv
  python clean_and_report.py "exports/*.xlsx" -o report.xlsx

Author: Saad Qureshi
License: MIT
"""
import argparse
import glob
import re
import sys
from pathlib import Path

import pandas as pd

REQUIRED = ["order_id", "order_date", "region", "product", "quantity", "unit_price"]

COLUMN_ALIASES = {
    "order_no": "order_id", "order_number": "order_id", "id": "order_id",
    "date": "order_date", "orderdate": "order_date",
    "area": "region",
    "item": "product", "product_name": "product",
    "qty": "quantity", "units": "quantity",
    "price": "unit_price", "unitprice": "unit_price",
}


def normalise_columns(df):
    cols = (df.columns.str.strip().str.lower()
            .str.replace(r"[^a-z0-9]+", "_", regex=True).str.strip("_"))
    df.columns = [COLUMN_ALIASES.get(c, c) for c in cols]
    return df


def to_number(series):
    cleaned = (series.astype(str)
               .str.replace(r"[^\d,.\-]", "", regex=True)   # drop currency, spaces
               .str.replace(",", "", regex=False))          # 1,234.50 -> 1234.50
    return pd.to_numeric(cleaned, errors="coerce")


DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y", "%Y/%m/%d"]


def parse_date(value):
    """Read a date in any of DATE_FORMATS. ISO (2026-01-05) is tried first,
    so it is never mistaken for day-first. Returns NaT if nothing matches."""
    if pd.isna(value):
        return pd.NaT
    text = str(value).strip()
    for fmt in DATE_FORMATS:
        try:
            return pd.to_datetime(text, format=fmt)
        except ValueError:
            continue
    return pd.NaT


def load_files(pattern):
    files = sorted(glob.glob(pattern))
    if not files:
        sys.exit(f"No files match: {pattern}")
    frames = []
    for f in files:
        df = pd.read_excel(f) if f.lower().endswith((".xlsx", ".xls")) else pd.read_csv(f)
        df = normalise_columns(df)
        df["source_file"] = Path(f).name
        frames.append(df)
        print(f"  loaded {Path(f).name}: {len(df)} rows")
    return pd.concat(frames, ignore_index=True)


def clean(df):
    log = []
    start = len(df)

    for col in ["region", "product"]:
        before = df[col].copy()
        df[col] = df[col].astype(str).str.strip().str.title()
        changed = int((before.astype(str) != df[col]).sum())
        if changed:
            log.append((col, "trimmed / fixed capitalisation", changed))

    df["order_id"] = df["order_id"].astype(str).str.strip().str.upper()

    raw_dates = df["order_date"].copy()
    df["order_date"] = df["order_date"].map(parse_date)
    bad_dates = int(df["order_date"].isna().sum() - raw_dates.isna().sum())
    if bad_dates:
        log.append(("order_date", "could not be read as a date", bad_dates))

    for col in ["quantity", "unit_price"]:
        was_text = int(pd.to_numeric(df[col], errors="coerce").isna().sum() - df[col].isna().sum())
        df[col] = to_number(df[col])
        if was_text:
            log.append((col, "numbers stored as text converted", was_text))

    missing = df[REQUIRED].isna().any(axis=1) | df["region"].isin(["Nan", ""]) | df["product"].isin(["Nan", ""])
    if missing.any():
        log.append(("all", "rows dropped: missing required value", int(missing.sum())))
    df = df[~missing]

    dupes = df.duplicated(subset=REQUIRED)
    if dupes.any():
        log.append(("all", "duplicate rows removed", int(dupes.sum())))
    df = df[~dupes].copy()

    df["quantity"] = df["quantity"].astype(int)
    df["revenue"] = (df["quantity"] * df["unit_price"]).round(2)
    df["month"] = df["order_date"].dt.to_period("M").astype(str)

    log.append(("all", "rows in", start))
    log.append(("all", "rows out", len(df)))
    return df.sort_values("order_date"), pd.DataFrame(log, columns=["column", "issue", "rows"])


def summarise(df):
    by_region = (df.groupby("region")
                 .agg(orders=("order_id", "nunique"), units=("quantity", "sum"), revenue=("revenue", "sum"))
                 .sort_values("revenue", ascending=False).reset_index())
    by_product = (df.groupby("product")
                  .agg(units=("quantity", "sum"), revenue=("revenue", "sum"), avg_price=("unit_price", "mean"))
                  .sort_values("revenue", ascending=False).round(2).reset_index())
    monthly = df.pivot_table(index="month", columns="region", values="revenue",
                             aggfunc="sum", fill_value=0).round(2)
    monthly["Total"] = monthly.sum(axis=1)
    return by_region, by_product, monthly.reset_index()


def write_report(path, sheets):
    with pd.ExcelWriter(path, engine="openpyxl") as xl:
        for name, data in sheets.items():
            data.to_excel(xl, sheet_name=name, index=False)
            ws = xl.sheets[name]
            ws.freeze_panes = "A2"
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(width + 2, 40)


def main():
    p = argparse.ArgumentParser(description="Merge, clean and summarise sales exports.")
    p.add_argument("pattern", nargs="?", default="sample_data_*.csv", help="file pattern, e.g. 'exports/*.xlsx'")
    p.add_argument("-o", "--output", default="sales_report.xlsx", help="output Excel file")
    args = p.parse_args()

    print("Loading files...")
    raw = load_files(args.pattern)
    data, log = clean(raw)
    by_region, by_product, monthly = summarise(data)

    write_report(args.output, {
        "Summary by region": by_region,
        "Summary by product": by_product,
        "Monthly revenue": monthly,
        "Clean data": data.assign(order_date=data["order_date"].dt.date),
        "Data quality": log,
    })
    print(log.to_string(index=False))
    print(f"\nReport written to {args.output} ({len(data)} clean rows)")


if __name__ == "__main__":
    main()
