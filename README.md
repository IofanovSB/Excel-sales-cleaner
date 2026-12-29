# Excel Sales Cleaner & Summary Report

A Python script that cleans messy sales spreadsheets (`.xlsx`) and creates a formatted Excel report with two sheets: **Cleaned Data** and **Summary**.

## Features (`clean_report.py`)

- Drops completely empty rows.
- Trims spaces in `Manager` and normalizes `Product` names (trim and capitalize) **before** deduplication, so `"  monitor  "` and `"Monitor"` count as the same item.
- Removes full duplicate rows while keeping the first occurrence.
- Calculates line totals (`Total = Quantity * Price`).
- Builds a summary per manager (`Deals Count`, `Total Sales`) with a bold `Total` row.
- Styles both sheets with `openpyxl`: bold centered headers, `YYYY-MM-DD` date format, and `$#,##0.00` currency format.
- Looks up columns **by header name** instead of column index, so formatting still works if new columns are added.
- Auto-sizes columns based on formatted currency and date widths (minimum width `18` for currency columns to avoid `###` overflow on large amounts).

## Project Structure

- `clean_report.py`: main cleaning, aggregation, and Excel formatting script.
- `make_test_data.py`: generates the sample messy input file (`raw_sales.xlsx`: 12 sales, 1 empty row, 2 full duplicates, 2 messy product names).
- `raw_sales.xlsx`: sample messy input spreadsheet.
- `clean_report.xlsx`: formatted output report.
- `requirements.txt`: Python dependencies.

## Quick Start

```bash
pip install -r requirements.txt
python make_test_data.py
python clean_report.py
```

Expected console output on the sample dataset:

```text
Full duplicates removed: 2
Total sales: $2,837.00
```

## Tech Stack

- Python 3
- `pandas`
- `openpyxl`