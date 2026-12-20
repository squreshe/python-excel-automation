# Python Excel/CSV Automation: Merge, Clean & Report

A Python script that takes several **messy sales exports** (CSV or Excel), cleans them and produces **one tidy Excel report** with summary sheets. It replaces the copy-paste-and-fix routine many people do by hand every month.

## The problem

Monthly exports rarely match. In the sample files included here:

- each file has **different column names** (`Order ID` / `order_no` / `Order Number `)
- regions are written inconsistently (`NORTH`, ` north`, `North `)
- dates come in **three formats** (`2026-01-05`, `05/01/2026`, `5.1.2026`), plus one that isn't a date at all
- prices are stored as text, sometimes with a currency sign (`"€ 19.90"`)
- there are **duplicate rows** and rows with a missing region

## What the script does

1. Loads every file matching a pattern (CSV or Excel)
2. Maps different column names to one standard set
3. Trims and fixes text, parses all date formats (ISO first, so `2026-01-05` is never read as 1 May)
4. Converts numbers stored as text to real numbers
5. Drops duplicates and rows missing required values
6. Writes an Excel report with:

| Sheet | Contents |
|---|---|
| Summary by region | Orders, units and revenue per region |
| Summary by product | Units, revenue and average price per product |
| Monthly revenue | Revenue per month × region, with totals |
| Clean data | All cleaned rows, with the source file name |
| Data quality | What was fixed or removed, and how many rows |

Result on the sample data: **129 rows in → 120 clean rows out**, with 100 region fixes, 46 prices converted from text, 3 unreadable dates, 3 duplicates and 6 incomplete rows removed. An example output is included: `sales_report.xlsx`.

## How to run

```bash
pip install -r requirements.txt

# run on the included sample files
python clean_and_report.py

# run on your own files
python clean_and_report.py "exports/*.xlsx" -o monthly_report.xlsx
```

## Files

```
python-excel-automation/
├── clean_and_report.py        # the script
├── sample_data_2026-01.csv    # messy sample exports
├── sample_data_2026-02.csv
├── sample_data_2026-03.csv
├── sales_report.xlsx          # example output
├── requirements.txt
└── README.md
```

## Easy to adapt

Column aliases, required fields and date formats are defined at the top of the script, so it can be pointed at a different export layout in a few minutes.

## Need something like this for your files?

I write Python scripts that clean, merge and summarise Excel/CSV data, so a monthly chore becomes one command.

- Fiverr: https://www.fiverr.com/saadqureshi07

## License

MIT
