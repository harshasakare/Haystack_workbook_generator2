import sys, shutil
sys.path.insert(0, r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Git\Haystack_workbook_generator2")

import pandas as pd
from openpyxl import load_workbook

from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.pointlist_processor import PointListProcessor
from processors.unmapped_processor import UnmappedProcessor
from processors.equiplist_processor import EquipListProcessor

BASE = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Git\Haystack_workbook_generator2"
DICT_BASE = r"C:\Users\U300489\OneDrive - Trane Technologies\Documents\Denali_Projects\3_10571\2\OneDrive_1_16-9-2026"
TEST_WB = BASE + r"\_multi_um_check.xlsx"
shutil.copy(BASE + r"\US-DBR-TTCDB-404855.xlsx", TEST_WB)

wb = load_workbook(TEST_WB)

# Add 5 different equipment unmapped points to unmappedPointsList
um_ws = wb["unmappedPointsList"]
# Clear existing and add 5 rows
while um_ws.max_row > 1:
    um_ws.delete_rows(2)

test_equips = [
    ('VAV 2-18 City Manager / Ryan Office', 'VAV', "{'tisDisplayName': 'Communication State', 'targetKey': 'CommunicationState'}", ''),
    ('VAV 2-25 City Hall Lobby', 'VAV', "{'tisDisplayName': 'Communication State', 'targetKey': 'CommunicationState'}", ''),
    ('VAV 1-50', 'VAV', "{'tisDisplayName': 'Communication State', 'targetKey': 'CommunicationState'}", ''),
    ('VAV 2-01 Diamond Conference Room (C.M.)', 'VAV', "{'tisDisplayName': 'Communication State', 'targetKey': 'CommunicationState'}", ''),
    ('VAV 2-22 Community Services Open Office', 'VAV', "{'tisDisplayName': 'Communication State', 'targetKey': 'CommunicationState'}", ''),
]
for r in test_equips:
    um_ws.append(list(r))
wb.save(TEST_WB)

discovery_df = pd.read_csv(BASE + r"\1785313658.csv", low_memory=False)
str_cols = discovery_df.select_dtypes(include="object").columns
discovery_df[str_cols] = discovery_df[str_cols].apply(lambda c: c.str.strip())

xl = pd.ExcelFile(DICT_BASE + r"\master_dictionary_trane_v2.xlsx")
master_dfs = [xl.parse(sn) for sn in xl.sheet_names if sn != "Tags"]
flat_xl = pd.ExcelFile(DICT_BASE + r"\flat_Name_Convention.xlsx")
flat_df = flat_xl.parse("flat_Name_Convention")
equip_master_df = flat_xl.parse("Equipment Master")

config = ProcessingConfig()
result = ProcessingResult()
pl = PointListProcessor(config, result, wb, flat_df, discovery_df)
pl.process()
um = UnmappedProcessor(config, result, wb, master_dfs, discovery_df, flat_df, equip_master_df)
um.process()
wb.save(TEST_WB)

wb2 = load_workbook(TEST_WB, data_only=True)
ws_rp = wb2["rescuedPoints"]
headers = [c.value for c in next(ws_rp.iter_rows(min_row=1, max_row=1))]
idx = {h: i for i, h in enumerate(headers)}

with open(BASE + r"\_multi_um_check_out.txt", "w", encoding="utf-8") as f:
    f.write("rescuedPoints results for 5 different VAVs with 'Communication State':\n")
    for r in ws_rp.iter_rows(min_row=2, values_only=True):
        f.write(f"dis={r[idx['dis']]}  ctrl={r[idx['controllerId']]}  prop={r[idx['pointAddress']]}\n")
