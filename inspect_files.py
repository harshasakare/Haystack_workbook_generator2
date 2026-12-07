import pandas as pd
import openpyxl

BASE = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Git\Haystack_workbook_generator2"

# ── Discovery CSV ─────────────────────────────────────────────────────────────
try:
    df = pd.read_csv(BASE + r"\1785313658.csv", encoding="utf-8", low_memory=False)
except UnicodeDecodeError:
    df = pd.read_csv(BASE + r"\1785313658.csv", encoding="latin-1", low_memory=False)

print("=== DISCOVERY CSV ===")
print(f"Rows: {len(df)}  Cols: {len(df.columns)}")
print("Column names:", list(df.columns))
print()
print("--- First 3 rows (key columns) ---")
print(df.head(3).to_string())

print()
print("=== HAYSTACK WORKBOOK SHEETS ===")
wb = openpyxl.load_workbook(BASE + r"\US-DBR-TTCDB-404855.xlsx", data_only=True)
print("Sheets:", wb.sheetnames)

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    row_count = ws.max_row - 1
    print(f"\n--- Sheet: {sheet_name}  ({row_count} data rows) ---")
    print("Columns:", headers)
    # Print first 3 data rows
    for i, row in enumerate(ws.iter_rows(min_row=2, max_row=4, values_only=True)):
        print(f"  Row {i+1}:", list(row))
