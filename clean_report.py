"""Clean raw_sales.xlsx and generate the formatted clean_report.xlsx report."""

from datetime import date, datetime

import pandas as pd
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

SOURCE = "raw_sales.xlsx"
OUTPUT = "clean_report.xlsx"
MONEY_FORMAT = "$#,##0.00"
DATE_FORMAT = "YYYY-MM-DD"
# Minimum width so million-dollar amounts with "$" do not collapse into ###.
MIN_MONEY_WIDTH = 18


def normalize_product(value):
    """Trim surrounding spaces and capitalize the first letter."""
    if pd.isna(value):
        return value
    text = str(value).strip()
    if not text:
        return text
    return text[0].upper() + text[1:].lower()


def trim_text(value):
    """Trim surrounding spaces without changing internal casing."""
    if pd.isna(value):
        return value
    return str(value).strip()


def columns_by_header(worksheet):
    """Map column header text in row 1 to column indexes."""
    return {cell.value: cell.column for cell in worksheet[1] if cell.value}


def money_display_width(value):
    """Measure the formatted currency string width rather than the raw number."""
    if value is None:
        return 0
    try:
        number = float(value)
    except (TypeError, ValueError):
        return len(str(value)) + 2
    # Match the "$#,##0.00" format: currency sign, thousands separators, and cents.
    return len(f"${number:,.2f}") + 2


def autosize(worksheet, money_indexes, date_indexes):
    """Fit column widths to content with extra padding for currency and dates."""
    money_indexes = set(money_indexes)
    date_indexes = set(date_indexes)
    for column in worksheet.columns:
        col_idx = column[0].column
        letter = get_column_letter(col_idx)
        longest = 0
        for cell in column:
            if col_idx in money_indexes and cell.row > 1:
                longest = max(longest, money_display_width(cell.value))
            elif col_idx in date_indexes and cell.row > 1 and isinstance(cell.value, (datetime, date)):
                # Measure the displayed YYYY-MM-DD text (10 chars) instead of "YYYY-MM-DD 00:00:00".
                longest = max(longest, len(cell.value.strftime("%Y-%m-%d")))
            else:
                text = "" if cell.value is None else str(cell.value)
                longest = max(longest, len(text))
        width = longest + 4
        if col_idx in money_indexes:
            width = max(width, MIN_MONEY_WIDTH)
        worksheet.column_dimensions[letter].width = width


def style_sheet(worksheet, money_names, date_name=None, bold_last_row=False):
    """Apply bold headers, number/date formats, and auto column widths by header name."""
    header_font = Font(bold=True)
    header_alignment = Alignment(horizontal="center")
    for cell in worksheet[1]:
        cell.font = header_font
        cell.alignment = header_alignment

    columns = columns_by_header(worksheet)

    date_indexes = []
    if date_name in columns:
        col_idx = columns[date_name]
        date_indexes.append(col_idx)
        for cell in worksheet[get_column_letter(col_idx)][1:]:
            cell.number_format = DATE_FORMAT

    money_indexes = [columns[name] for name in money_names if name in columns]
    for column_index in money_indexes:
        for cell in worksheet[get_column_letter(column_index)][1:]:
            cell.number_format = MONEY_FORMAT

    if bold_last_row and worksheet.max_row > 1:
        for cell in worksheet[worksheet.max_row]:
            cell.font = Font(bold=True)

    autosize(worksheet, money_indexes, date_indexes)


def main():
    # Read the source spreadsheet with pandas default type inference.
    raw = pd.read_excel(SOURCE)

    # Drop completely empty rows (where every cell is empty).
    without_empty = raw.dropna(how="all").copy()

    # Normalize text before deduplication so "Monitor" and "  monitor  " match as duplicates.
    without_empty["Manager"] = without_empty["Manager"].map(trim_text)
    without_empty["Product"] = without_empty["Product"].map(normalize_product)

    # Remove full duplicates after normalization, keeping the first occurrence.
    cleaned = without_empty.drop_duplicates()
    removed_duplicates = len(without_empty) - len(cleaned)

    # Calculate line total.
    cleaned = cleaned.copy()
    cleaned["Total"] = cleaned["Quantity"] * cleaned["Price"]

    # Build summary: deal count and total sales per manager.
    summary = (
        cleaned.groupby("Manager", as_index=False)
        .agg(**{
            "Deals Count": ("Total", "count"),
            "Total Sales": ("Total", "sum"),
        })
        .sort_values("Manager")
    )
    total_sales = cleaned["Total"].sum()
    totals = pd.DataFrame(
        [{
            "Manager": "Total",
            "Deals Count": summary["Deals Count"].sum(),
            "Total Sales": total_sales,
        }]
    )
    summary = pd.concat([summary, totals], ignore_index=True)

    money_names = ("Price", "Total", "Total Sales")
    with pd.ExcelWriter(OUTPUT, engine="openpyxl") as writer:
        cleaned.to_excel(writer, sheet_name="Cleaned Data", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)

        style_sheet(
            writer.sheets["Cleaned Data"],
            money_names=money_names,
            date_name="Date",
        )
        style_sheet(
            writer.sheets["Summary"],
            money_names=money_names,
            bold_last_row=True,
        )

    print(f"Full duplicates removed: {removed_duplicates}")
    print(f"Total sales: ${total_sales:,.2f}")


if __name__ == "__main__":
    main()
