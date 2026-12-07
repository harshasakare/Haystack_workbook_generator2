import openpyxl

BASE = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Git\Haystack_workbook_generator2"
wb = openpyxl.load_workbook(BASE + r"\US-DBR-TTCDB-404855.xlsx", data_only=True)

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    print(f"\n{'='*60}")
    print(f"Sheet: {sheet_name}  ({ws.max_row-1} data rows)")
    print(f"Columns: {headers}")
    print("--- First 3 data rows ---")
    for i, row in enumerate(ws.iter_rows(min_row=2, max_row=4, values_only=True), 1):
        print(f"  Row {i}: {list(row)}")
