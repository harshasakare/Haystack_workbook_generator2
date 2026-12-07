import openpyxl
import pandas as pd
from pathlib import Path

master_path = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Denali_Projects\3_10571\2\3\master_dictionary_trane_v2.xlsx"
flat_path = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Denali_Projects\3_10571\2\3\flat_Name_Convention.xlsx"

master_wb = openpyxl.load_workbook(master_path, data_only=True)
print("Master Dictionary Sheets:", master_wb.sheetnames)

for sname in master_wb.sheetnames:
    df = pd.DataFrame(master_wb[sname].values)
    df.columns = df.iloc[0]
    df = df[1:].copy()
    print(f"\n--- Master Dict Sheet: {sname} (rows: {len(df)}) ---")
    
    # Search for "Entering", "Leaving", "Heating HW Temp", "HOTWATERRETURN", "HOTWATERSUPPLY", "HeatingHotWaterTemperature"
    for term in ["Leaving", "Entering", "Heating HW Temp", "HeatingHotWaterTemperature", "RET_TEMP", "SUP_TEMP", "HOTWATERRETURNTEMP", "HOTWATERSUPPLYTEMP"]:
        matches = df[df.apply(lambda row: row.astype(str).str.contains(term, case=False).any(), axis=1)]
        if not matches.empty:
            print(f"\nMatches in '{sname}' for '{term}' ({len(matches)} rows):")
            print(matches.to_string())

flat_wb = openpyxl.load_workbook(flat_path, data_only=True)
print("\nFlat Name Convention Sheets:", flat_wb.sheetnames)
for sname in flat_wb.sheetnames:
    if sname.lower() in ['flat_name_convention', 'equipment master', 'unique points']:
        df = pd.DataFrame(flat_wb[sname].values)
        df.columns = df.iloc[0]
        df = df[1:].copy()
        print(f"\n--- Flat Sheet: {sname} (rows: {len(df)}) ---")
        for term in ["Boiler", "HOTWATER", "Entering", "Leaving", "RET_TEMP", "SUP_TEMP", "HeatingHotWaterTemperature"]:
            matches = df[df.apply(lambda row: row.astype(str).str.contains(term, case=False).any(), axis=1)]
            if not matches.empty:
                print(f"Matches in '{sname}' for '{term}': {len(matches)} rows")
                if len(matches) <= 10:
                    print(matches.to_string())
                else:
                    print(matches.head(5).to_string())
