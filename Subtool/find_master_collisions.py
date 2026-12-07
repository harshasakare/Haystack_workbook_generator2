import openpyxl
import pandas as pd

master_path = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Denali_Projects\3_10571\2\3\master_dictionary_trane_v2.xlsx"
master_wb = openpyxl.load_workbook(master_path, data_only=True)
mdf = pd.DataFrame(master_wb['master_dictionary_trane_v2'].values)
mdf.columns = mdf.iloc[0]
mdf = mdf[1:].copy()

print("Master Dict Unique asset_types:", mdf['asset_type'].unique())

# Look for collisions in master dict where the same key appears with different mapped_name
key_to_rows = {}
COL_CANDIDATES = [
    "tisDisplayName", "tisDisplayName_1", "tisDisplayName_2", "tisDisplayName_3",
    "TIS Name", "tis_name", "tisName",
    "targetKey", "targetKey_1", "targetKey_2", "target_key",
    "sourceKey", "source_key", "sourceDisplayName",
    "Primary Key", "primaryKey", "primary_key",
    "bbaiPointName", "bbai_point_name",
]

for idx, r in mdf.iterrows():
    atype = str(r.get('asset_type', '')).strip()
    mapp = str(r.get('mapped_name', '')).strip()
    for col in COL_CANDIDATES:
        if col in mdf.columns:
            val = str(r.get(col, '')).strip().lower()
            if val and val != 'nan' and val != 'none':
                key_to_rows.setdefault(val, []).append((idx, atype, col, mapp))

print("\n--- COLLISIONS IN MASTER DICT (Keys mapping to different mapped_name) ---")
conflict_count = 0
for k, rows in key_to_rows.items():
    mapps = set(r[3] for r in rows)
    if len(mapps) > 1:
        conflict_count += 1
        if conflict_count <= 25:
            print(f"\nKey: '{k}' -> maps to {mapps}")
            for r in rows:
                print(f"   Row {r[0]:3d} | asset_type: {r[1]:15s} | col: {r[2]:18s} | mapped_name: {r[3]}")

print(f"\nTotal conflicting keys: {conflict_count}")
