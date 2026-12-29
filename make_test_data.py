"""Generate a sample "dirty" sales Excel file (raw_sales.xlsx)."""

from datetime import date

import pandas as pd

OUTPUT = "raw_sales.xlsx"

# 12 regular sales, including 2 products with extra whitespace and lowercase text.
rows = [
    {"Date": date(2026, 1, 5), "Manager": "Ivanov", "Product": "Laptop", "Quantity": 1, "Price": 750},
    {"Date": date(2026, 1, 6), "Manager": "Petrova", "Product": "Keyboard", "Quantity": 2, "Price": 35},
    {"Date": date(2026, 1, 7), "Manager": "Sidorov", "Product": "Mouse", "Quantity": 3, "Price": 12},
    {"Date": date(2026, 1, 8), "Manager": "Ivanov", "Product": "  monitor  ", "Quantity": 2, "Price": 180},
    {"Date": date(2026, 1, 9), "Manager": "Petrova", "Product": "Headphones", "Quantity": 1, "Price": 45},
    {"Date": date(2026, 1, 10), "Manager": "Sidorov", "Product": "Printer", "Quantity": 1, "Price": 220},
    {"Date": date(2026, 1, 12), "Manager": "Ivanov", "Product": "  keyboard  ", "Quantity": 1, "Price": 35},
    {"Date": date(2026, 1, 13), "Manager": "Petrova", "Product": "Laptop", "Quantity": 1, "Price": 820},
    {"Date": date(2026, 1, 14), "Manager": "Sidorov", "Product": "Monitor", "Quantity": 1, "Price": 180},
    {"Date": date(2026, 1, 15), "Manager": "Petrova", "Product": "Mouse", "Quantity": 4, "Price": 9},
    {"Date": date(2026, 1, 16), "Manager": "Ivanov", "Product": "Headphones", "Quantity": 2, "Price": 45},
    {"Date": date(2026, 1, 17), "Manager": "Sidorov", "Product": "Printer", "Quantity": 1, "Price": 195},
]

df = pd.DataFrame(rows, columns=["Date", "Manager", "Product", "Quantity", "Price"])

# Completely empty row.
empty = pd.DataFrame([{col: None for col in df.columns}])

# Two full duplicates of existing rows.
duplicates = pd.DataFrame([rows[0], rows[2]], columns=df.columns)

# Total: 15 rows (12 sales + 1 empty row + 2 duplicates).
dirty = pd.concat([df.iloc[:6], empty, df.iloc[6:], duplicates], ignore_index=True)
dirty.to_excel(OUTPUT, index=False)

print(f"Created {OUTPUT}: {len(dirty)} rows.")
