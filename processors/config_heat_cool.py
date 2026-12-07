"""
config_heat_cool.py — heating / cooling tags from the BMS configuration.

Equipment (not terminal units, not AIR_HEAT — those are handled in coil_refs)
whose heating or cooling tag is unknown gets it from its Discovery object:

1. 'Config:' settings, e.g. 'Config: Cool Type' = DX -> dxCool,
   'Config: Heat Type' = Gas -> gasHeat, Hot Water -> hotWaterHeat (+ the
   site's hotWaterPlantRef), Electric -> elecHeat, Steam -> steamHeat,
   None -> noHeat / noCool, Heat Pump -> heatPump.
2. Trane packaged unit model number ('Config: Unit Model Number'), first
   letter: Y = DX cooling + gas heat, W = heat pump, T = DX cooling (heat
   electric or none — not decided, flagged). Used only when no Config
   setting gives the answer.

Only unknown / missing tags are filled. A config value that disagrees with
a specific tag already on the row is flagged in ReviewNotes, never
overwritten. Changed cells light green.
"""
from __future__ import annotations

import re
from typing import Callable, Dict, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import Workbook

from config import EquipListCols, SheetNames
from processors.base_processor import BaseProcessor
from processors.unit_heater_reclass import _col, _equip_objects, _headers, _object_info
from utils.excel_formatter import CHANGED_FILL, YELLOW_FILL, highlight_cell
from utils.tag_builder import TagBuilder

HEAT_TAGS = {"hotwaterheat", "elecheat", "gasheat", "steamheat", "noheat", "unknownheating", "heatpump"}
COOL_TAGS = {"dxcool", "chilledwatercool", "nocool", "unknowncooling"}
_SKIP_CODE_RE = re.compile(r"^(VAV|FPB|CAV|AIR_HEAT|BBAI|HOT_W|CHILLED_W|COOL_W|BOILER|CHILLER|TANK|EXHAUST_FAN|RET_FAN)", re.I)

_COOL_CFG_RE = re.compile(r"(?i)\bcool(ing)?\s*(type|source|method)\b")
_HEAT_CFG_RE = re.compile(r"(?i)\b(primary\s*)?heat(ing)?\s*(type|source|method|fuel)\b")
_MODEL_RE = re.compile(r"(?i)unit model number|model number")


def _cool_from_text(v: str) -> Optional[str]:
    v = (v or "").strip().lower()
    if not v:
        return None
    if re.search(r"heat ?pump", v):
        return "heatPump"
    if re.search(r"\bdx\b|direct expansion|compressor", v):
        return "dxCool"
    if re.search(r"chilled|chw|hydronic|water", v):
        return "chilledWaterCool"
    if re.search(r"^(none|no cool|not installed|n/?a)", v):
        return "noCool"
    return None


def _heat_from_text(v: str) -> Optional[str]:
    v = (v or "").strip().lower()
    if not v:
        return None
    if re.search(r"heat ?pump", v):
        return "heatPump"
    if re.search(r"gas|natural|propane|furnace", v):
        return "gasHeat"
    if re.search(r"steam", v):
        return "steamHeat"
    if re.search(r"hot water|hydronic|\bhw\b|water", v):
        return "hotWaterHeat"
    if re.search(r"elec", v):
        return "elecHeat"
    if re.search(r"^(none|no heat|not installed|n/?a)", v):
        return "noHeat"
    return None


def _from_model(model: str) -> Tuple[Optional[str], Optional[str], str]:
    """(heat tag, cool tag, note) from a Trane packaged-unit model number."""
    m = (model or "").strip().upper()
    if not re.match(r"^[TYWD][A-Z]{2}\d{2,3}", m):
        return None, None, ""
    first = m[0]
    if first == "Y":
        return "gasHeat", "dxCool", f"model {m[:8]}: Y = DX cooling + gas heat"
    if first == "W":
        return "heatPump", "heatPump", f"model {m[:8]}: W = heat pump"
    if first == "T":
        return None, "dxCool", f"model {m[:8]}: T = DX cooling, heat electric or none — verify heating"
    return None, None, ""


def apply_config_heat_cool_tags(
    wb: Workbook,
    discovery_df: Optional[pd.DataFrame],
    log: Optional[Callable[[str], None]] = None,
) -> Dict[str, int]:
    stats = {"heat_set": 0, "cool_set": 0, "conflicts": 0, "from_model": 0}
    info = _object_info(discovery_df)
    if not info:
        return stats
    by_name = {re.sub(r"\s+", " ", str(d["name"])).strip().lower(): o for o, d in info.items()}
    objs = _equip_objects(wb, by_name)
    from processors.coil_refs import _site_hw_plant_ref
    hw_ref = _site_hw_plant_ref(wb)

    for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
        s = BaseProcessor._find_sheet(wb, sheet_name)
        if not s:
            continue
        ws = wb[s]; h = _headers(ws)
        id_c, dis_c, fts_c = _col(h, ["id"]), _col(h, EquipListCols.EQUIP_ALTS), _col(h, ["fullTagset", "fullTagSet"])
        if not (id_c and dis_c and fts_c):
            continue
        notes_c = h.get(EquipListCols.REVIEW_NOTES.lower())
        if not notes_c:
            notes_c = ws.max_column + 1
            ws.cell(row=1, column=notes_c, value=EquipListCols.REVIEW_NOTES)
        for r in range(2, ws.max_row + 1):
            dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value)
            if not dis or _SKIP_CODE_RE.match(dis):
                continue
            eid = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value)
            vals = [(t, v) for o in objs.get(eid, set()) for (t, v) in info.get(o, {}).get("vals", []) if v]
            if not vals:
                continue
            tags = TagBuilder.split_tags(TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value))
            key = lambda t: t.split(":", 1)[0].strip().lower()
            have_h = [t for t in tags if key(t) in HEAT_TAGS]
            have_c = [t for t in tags if key(t) in COOL_TAGS]
            notes: List[str] = []

            heat = cool = None; h_src = c_src = ""
            for t, v in vals:
                if not heat and _HEAT_CFG_RE.search(t) and not re.search(r"(?i)reheat", t):
                    heat = _heat_from_text(v); h_src = f"'{t} = {v}'" if heat else ""
                if not cool and _COOL_CFG_RE.search(t):
                    cool = _cool_from_text(v); c_src = f"'{t} = {v}'" if cool else ""
            if not heat or not cool:
                model = next((v for t, v in vals if _MODEL_RE.search(t)), "")
                mh, mc, mnote = _from_model(model)
                if mnote:
                    if not heat and mh:
                        heat, h_src = mh, mnote
                    if not cool and mc:
                        cool, c_src = mc, mnote
                    if mh is None and "verify heating" in mnote and not heat:
                        notes.append(mnote)

            changed = False
            for want, src, have, group, kind in ((heat, h_src, have_h, HEAT_TAGS, "heat"),
                                                 (cool, c_src, have_c, COOL_TAGS, "cool")):
                if not want:
                    continue
                specific = [t for t in have if key(t) not in ("unknownheating", "unknowncooling")]
                if specific:
                    if want.lower() not in {key(t) for t in specific}:
                        notes.append(f"BMS {src} suggests {want} but row has {', '.join(specific)} — verify in BMS")
                        stats["conflicts"] += 1
                    continue
                tags = [t for t in tags if key(t) not in group] + [want]
                if want == "hotWaterHeat" and hw_ref and not any(key(t) == "hotwaterplantref" for t in tags):
                    tags.append(f"hotWaterPlantRef:{hw_ref}")
                notes.append(f"{want} from BMS {src}")
                stats[f"{kind}_set"] += 1
                if "model" in src:
                    stats["from_model"] += 1
                changed = True
            if changed:
                ws.cell(row=r, column=fts_c, value=",".join(TagBuilder.dedupe_tags(tags)))
                highlight_cell(ws, r, fts_c, CHANGED_FILL)
            if notes:
                cell = ws.cell(row=r, column=notes_c)
                cell.value = TagBuilder.append_note(TagBuilder.safe_str(cell.value), "; ".join(notes))
    if log:
        log("  Heating/cooling from BMS config / model number: " + ", ".join(f"{k}={v}" for k, v in stats.items()))
    return stats
