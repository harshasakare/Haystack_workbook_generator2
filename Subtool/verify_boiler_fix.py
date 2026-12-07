import sys
from pathlib import Path
root_dir = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root_dir))

import openpyxl
import pandas as pd
from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from services.processing_service import ProcessingWorker

in_wb_path = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Denali_Projects\3_10571\2\3\CA-ANP-TTRCC-474069N.xlsx"
in_csv_path = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Denali_Projects\3_10571\2\3\1789566836.csv"
master_path = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Denali_Projects\3_10571\2\3\master_dictionary_trane_v2.xlsx"
flat_path = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Denali_Projects\3_10571\2\3\flat_Name_Convention.xlsx"

import tempfile
import shutil

temp_dir = Path(tempfile.gettempdir()) / "denali_test"
temp_dir.mkdir(parents=True, exist_ok=True)

# Copy files to temp
temp_wb = temp_dir / "CA-ANP-TTRCC-474069N.xlsx"
temp_csv = temp_dir / "1789566836.csv"
temp_master = temp_dir / "master_dictionary_trane_v2.xlsx"
temp_flat = temp_dir / "flat_Name_Convention.xlsx"

shutil.copy2(in_wb_path, temp_wb)
shutil.copy2(in_csv_path, temp_csv)
shutil.copy2(master_path, temp_master)
shutil.copy2(flat_path, temp_flat)

config = ProcessingConfig(
    haystack_workbook=temp_wb,
    discovery_csv=temp_csv,
    master_dictionary=temp_master,
    flat_name_convention=temp_flat,
    output_folder=root_dir / "Subtool",
    enable_point_rescue=True,
    enable_equip_rescue=True,
    enable_duplicate_detection=True,
    enable_fulltagset_correction=True,
    enable_fulltagset_column_correction=True,
)

worker = ProcessingWorker(config)
res = ProcessingResult()
worker._run_pipeline(res)

out_wb_path = root_dir / "Subtool" / "CA-ANP-TTRCC-474069N_CORRECTED.xlsx"
out_wb = openpyxl.load_workbook(out_wb_path, data_only=True)

rp_df = pd.DataFrame(out_wb['rescuedPoints'].values)
rp_df.columns = rp_df.iloc[0]
rp_df = rp_df[1:].copy()

print("\n=== BOILER POINTS IN RESCUEDPOINTS SHEET ===")
boiler_pts = rp_df[rp_df['dis'].astype(str).str.contains("BOILER", case=False)]
cols = ['id', 'dis', 'equipId', 'pointAddress', 'addressType', 'objectType', 'unit', 'ValidationNotes']
print(boiler_pts[cols].to_string())
