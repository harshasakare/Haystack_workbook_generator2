import sys
from pathlib import Path
root_dir = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root_dir))

import openpyxl
import pandas as pd
from utils.tag_builder import TagBuilder

master_path = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Denali_Projects\3_10571\2\3\master_dictionary_trane_v2.xlsx"
wb = openpyxl.load_workbook(master_path, data_only=True)
mdf = pd.DataFrame(wb['master_dictionary_trane_v2'].values)
mdf.columns = mdf.iloc[0]
mdf = mdf[1:].copy()

PRIMARY_COLS = [
    "tisDisplayName_1", "targetKey_1", "tisDisplayName", "targetKey",
    "Primary Key", "primaryKey", "primary_key", "mapped_name", "mappedName"
]
SECONDARY_COLS = [
    "tisDisplayName_2", "targetKey_2", "sourceKey", "source_key",
    "sourceDisplayName", "bbaiPointName", "bbai_point_name"
]
TERTIARY_COLS = [
    "tisDisplayName_3"
]

# Build asset-scoped and global lookup with column priority
asset_scoped_lookup = {}
global_lookup = {}

def normalize_asset(a):
    return TagBuilder._normalize_for_match(str(a)) if a else ""

# Pass 1: Primary columns (highest priority)
for _, row in mdf.iterrows():
    mapp = TagBuilder.safe_str(row.get("mapped_name", "") or row.get("mappedName", "") or row.get("Primary Key", ""))
    if not mapp:
        continue
    atype = normalize_asset(row.get("asset_type", ""))
    
    for col in PRIMARY_COLS:
        if col in mdf.columns:
            val = TagBuilder.safe_str(row.get(col, "")).lower().strip()
            if val and val != "nan" and val != "none":
                if atype:
                    asset_scoped_lookup.setdefault((atype, val), mapp)
                global_lookup.setdefault(val, mapp)

# Pass 2: Secondary columns
for _, row in mdf.iterrows():
    mapp = TagBuilder.safe_str(row.get("mapped_name", "") or row.get("mappedName", "") or row.get("Primary Key", ""))
    if not mapp:
        continue
    atype = normalize_asset(row.get("asset_type", ""))
    
    for col in SECONDARY_COLS:
        if col in mdf.columns:
            val = TagBuilder.safe_str(row.get(col, "")).lower().strip()
            if val and val != "nan" and val != "none":
                if atype:
                    asset_scoped_lookup.setdefault((atype, val), mapp)
                global_lookup.setdefault(val, mapp)

# Pass 3: Tertiary columns
for _, row in mdf.iterrows():
    mapp = TagBuilder.safe_str(row.get("mapped_name", "") or row.get("mappedName", "") or row.get("Primary Key", ""))
    if not mapp:
        continue
    atype = normalize_asset(row.get("asset_type", ""))
    
    for col in TERTIARY_COLS:
        if col in mdf.columns:
            val = TagBuilder.safe_str(row.get(col, "")).lower().strip()
            if val and val != "nan" and val != "none":
                if atype:
                    asset_scoped_lookup.setdefault((atype, val), mapp)
                global_lookup.setdefault(val, mapp)

print(f"Total asset-scoped entries: {len(asset_scoped_lookup)}")
print(f"Total global entries: {len(global_lookup)}")

# Test cases
test_cases = [
    ("boiler", "Heating HW Temp: Leaving"),
    ("boiler", "Heating HW Temp: Entering"),
    ("boiler", "HeatingHotWaterTemperatureLeaving"),
    ("boiler", "HeatingHotWaterTemperatureEntering"),
    ("hhws", "Heating HW Temp: Leaving"),
    ("hhws", "Heating HW Temp: Entering"),
    ("", "Heating HW Temp: Leaving"),
    ("", "Heating HW Temp: Entering"),
]

print("\n--- TEST RESULTS ---")
for atype, key in test_cases:
    norm_a = normalize_asset(atype)
    res_scoped = asset_scoped_lookup.get((norm_a, key.lower())) if norm_a else None
    res_global = global_lookup.get(key.lower())
    print(f"Asset: '{atype:8s}' | Key: '{key:35s}' -> Scoped: {str(res_scoped):10s} | Global: {str(res_global):10s}")
