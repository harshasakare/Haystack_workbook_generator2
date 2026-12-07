from openpyxl import load_workbook
import re

wb = load_workbook(r"US-DBR-TTCDB-404855.xlsx", data_only=True)
ws_eq = wb["equipList"]
ws_sp = wb["spaceList"]

space_by_id = {}
for r in ws_sp.iter_rows(min_row=2, values_only=True):
    if r[0] is not None:
        space_by_id[int(r[0])] = r[1]

print("Total spaceList rows:", len(space_by_id))
print()
print("equip.id | equip.dis            | spaceRef | space.dis")
for r in ws_eq.iter_rows(min_row=2, values_only=True):
    eid, dis, asset, etype, site, fts = r
    m = re.search(r"spaceRef:(\d+)", fts or "")
    sref = m.group(1) if m else None
    sp_dis = space_by_id.get(int(sref)) if sref else None
    print(f"{eid!s:8} | {dis!s:20} | {sref!s:8} | {sp_dis!s:30}")
