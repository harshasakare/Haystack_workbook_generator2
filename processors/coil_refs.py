"""
coil_refs.py — coil Ref tags and terminal-unit reheat tags per Equipment Master.

1. hotCoilRef / chilledCoilRef are kept only on equipment whose BB code lists
   that tag in Equipment Master (flat_Name_Convention) — e.g. VAV lists
   hotCoilRef, FCU and AIR_HEAT do not. Elsewhere they're removed (noted).
   AIR_HEAT (unit heaters) always heat: noHeat / unknownHeating are replaced
   by hotWaterHeat + hotWaterPlantRef (the site's hot water plant Ref), or
   elecHeat / steamHeat when the BMS or plants say so. Units with no heating
   output point in the BMS are flagged monitor-only.
2. VAV / FPB / CAV reheat from Discovery: a heating point plus
   'Config: Reheat Type':
     * hydronic (hot water / steam water / modulating valve) -> hotWaterReheat
       (steamHeat when the site has only a steam plant), hot water plant Ref,
       and hotCoilRef to the hot water loop when the code lists hotCoilRef;
     * electric / staged -> elecReheat;
     * no heating point -> coolOnly (config saying otherwise is flagged).
   Point / config conflicts are flagged and the row's tags left as they are.
Runs after the EquipList stage; flag/notes in ReviewNotes, light-green fullTagset.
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

_HEAT_POINT_RE = re.compile(
    r"(?i)heat output|reheat (valve|output|command|stage)|heat(ing)? valve|hw valve|heat(ing)? (stage|command|cmd)|aux(iliary)? heat"
)
_HYDRONIC_RE = re.compile(r"(?i)hot water|steam|water|hydronic|valve")
_ELEC_RE = re.compile(r"(?i)elec|staged|stage \d")
_NONE_RE = re.compile(r"(?i)^\s*(none|no reheat|not used|n/?a)\s*$")
_REHEAT_TAGS = {"hotwaterreheat", "elecreheat", "steamheat", "coolonly", "elecheat", "hotwaterheat", "unknownheating"}
_TERMINAL_RE = re.compile(r"^(VAV|FPB|CAV)(?:_|$)", re.IGNORECASE)
_FLOW_POINT_RE = re.compile(r"(?i)air ?flow|\bcfm\b|velocity|flow (setpoint|sp)|flow sensor")


def _code(dis: str) -> str:
    return re.sub(r"(?:_\d+)+$", "", (dis or "").strip().upper())


def _em_tags(equip_master_df: Optional[pd.DataFrame]) -> Dict[str, Set[str]]:
    """{BB code: lower-case tags from its essential + informative columns}."""
    out: Dict[str, Set[str]] = {}
    if equip_master_df is None or equip_master_df.empty:
        return out
    cols = {c.lower(): c for c in equip_master_df.columns}
    ab = cols.get("bb equip abbreviation")
    tag_cols = [c for k, c in cols.items() if k.startswith("haystack essential") or k.startswith("haystack informative")]
    if not ab:
        return out
    for _, r in equip_master_df.iterrows():
        code = str(r[ab]).strip().upper()
        if not code or code == "NAN":
            continue
        tags = set()
        for c in tag_cols:
            tags |= {t.lower() for t in re.findall(r"[A-Za-z][A-Za-z0-9]*", str(r[c]))}
        out.setdefault(code, set()).update(tags)
    return out


def _water_targets(wb: Workbook) -> Tuple[str, str, str, List[str]]:
    """(hot water plant id, steam plant id, hot water loop id, notes) from equipList."""
    es = BaseProcessor._find_sheet(wb, SheetNames.EQUIP_LIST)
    if not es:
        return "", "", "", []
    df = BaseProcessor._ws_to_df(wb[es])
    dis_c = BaseProcessor._find_col(df, EquipListCols.EQUIP_ALTS)
    id_c = BaseProcessor._find_col(df, ["id", "Id", "ID"])
    type_c = BaseProcessor._find_col(df, ["equipment_type", "asset_type", "equipmentType"]) or ""
    idx = TagBuilder.build_water_system_index(df, dis_c, id_c, type_c)
    notes: List[str] = []
    hw = idx.get("hotWaterPlant", [])
    st = idx.get("steamPlant", [])
    loops = idx.get("hotWaterLoop", [])
    loop = ""
    if len(loops) == 1:
        loop = loops[0]
    elif loops:
        # prefer the primary loop
        fts_c = BaseProcessor._find_col(df, ["fullTagset", "fullTagSet"])
        prim = [TagBuilder.normalize_id(r[id_c]) for _, r in df.iterrows()
                if TagBuilder.normalize_id(r[id_c]) in loops and "plantprimaryloop" in str(r.get(fts_c, "")).lower()]
        if len(prim) == 1:
            loop = prim[0]
        else:
            notes.append(f"{len(loops)} hot water loops — hotCoilRef left without id, set the loop serving each unit")
    return (hw[0] if len(hw) == 1 else ""), (st[0] if len(st) == 1 else ""), loop, notes


_WATER_PUMP_RE = re.compile(r"^(HOT|CHILLED|COOL|COND|CONDENSER)_W(?:_SEC|_TER|_DOM)?_P$")
_BARE_LOOP_LEVEL = {"primaryloop", "secondaryloop", "tertiaryloop"}
_TANK_MEDIUM = {
    "TANK_HOT_W": ["hot", "water"],
    "TANK_CHILLED_W": ["chilled", "water"],
    "TANK_COOL_W": ["chilled", "water"],
}
_ELEC_HEAT_RE = re.compile(r"(?i)elec")
_AIR_HEAT_DROP = {"noheat", "unknownheating", "hotwaterheat", "elecheat", "steamheat"}


def _site_hw_plant_ref(wb: Workbook) -> str:
    """Most used hotWaterPlantRef id on the equipList (fallback when the plant index is ambiguous)."""
    es = BaseProcessor._find_sheet(wb, SheetNames.EQUIP_LIST)
    if not es:
        return ""
    ws = wb[es]; h = _headers(ws)
    fts_c = _col(h, ["fullTagset", "fullTagSet"])
    if not fts_c:
        return ""
    counts: Dict[str, int] = {}
    for r in range(2, ws.max_row + 1):
        for m in re.finditer(r"(?i)hotWaterPlantRef:([^,\s]+)", TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value)):
            counts[m.group(1)] = counts.get(m.group(1), 0) + 1
    return max(counts, key=counts.get) if counts else ""


def _air_heat_heating(tags: List[str], o_ids: Set[str], info: Dict[str, Dict[str, object]],
                      hw_ref: str, steam_plant: str, key) -> Tuple[List[str], List[str]]:
    """Unit heaters always heat: set the heating medium tag + plant Ref, drop noHeat.

    Electric when a point / config on the object says electric; steam when the
    site has only a steam plant; otherwise hot water (hotWaterHeat + hotWaterPlantRef).
    A unit with no heating output point in the BMS is flagged monitor-only.
    """
    notes: List[str] = []
    points = [p for o in o_ids for p in info.get(o, {}).get("points", [])]
    vals = [f"{t} {v}" for o in o_ids for (t, v) in info.get(o, {}).get("vals", [])
            if re.search(r"(?i)heat type|heating type|reheat type", t)]
    had = {key(t) for t in tags}
    new = [t for t in tags if key(t) not in _AIR_HEAT_DROP]
    if any(_ELEC_HEAT_RE.search(x) for x in points + vals):
        medium = "elecHeat"
        new = [t for t in new if key(t) not in ("hotwaterplantref", "steamplantref")]
    elif steam_plant and not hw_ref:
        medium = "steamHeat"
        new = [t for t in new if key(t) != "hotwaterplantref"]
        if not any(key(t) == "steamplantref" for t in new):
            new.append(f"steamPlantRef:{steam_plant}")
    else:
        medium = "hotWaterHeat"
        if not any(key(t) == "hotwaterplantref" for t in new):
            new.append(f"hotWaterPlantRef:{hw_ref}" if hw_ref else "hotWaterPlantRef")
            if not hw_ref:
                notes.append("no hot water plant id found — set hotWaterPlantRef")
    new.append(medium)
    if "noheat" in had:
        notes.append(f"noHeat removed — unit heater, {medium}")
    elif medium.lower() not in had:
        notes.append(f"{medium} added — unit heater")
    if o_ids and info and not any(_HEAT_POINT_RE.search(p) for p in points):
        notes.append("no heating output point in BMS (monitor only) — verify with drawings / controller program")
    return new, notes


def apply_coil_refs(
    wb: Workbook,
    discovery_df: Optional[pd.DataFrame],
    equip_master_df: Optional[pd.DataFrame],
    log: Optional[Callable[[str], None]] = None,
) -> Dict[str, int]:
    em = _em_tags(equip_master_df)
    info = _object_info(discovery_df)
    by_name = {re.sub(r"\s+", " ", str(d["name"])).strip().lower(): o for o, d in info.items()}
    objs = _equip_objects(wb, by_name) if info else {}
    hw_plant, steam_plant, hw_loop, loop_notes = _water_targets(wb)
    site_hw_ref = _site_hw_plant_ref(wb)
    stats = {"coil_ref_removed": 0, "air_heat_heating": 0, "waterside_fixed": 0, "reheat_hw": 0, "reheat_elec": 0,
             "cool_only": 0, "flagged": 0, "pressure_independent": 0, "pressure_dependent": 0}

    for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
        s = BaseProcessor._find_sheet(wb, sheet_name)
        if not s:
            continue
        ws = wb[s]; h = _headers(ws)
        id_c, dis_c, fts_c = _col(h, ["id"]), _col(h, EquipListCols.EQUIP_ALTS), _col(h, ["fullTagset", "fullTagSet"])
        notes_c = h.get(EquipListCols.REVIEW_NOTES.lower())
        if not (id_c and dis_c and fts_c):
            continue
        if not notes_c:
            notes_c = ws.max_column + 1
            ws.cell(row=1, column=notes_c, value=EquipListCols.REVIEW_NOTES)
        for r in range(2, ws.max_row + 1):
            dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value)
            code = _code(dis)
            if not code:
                continue
            allowed = em.get(code, set())
            tags = TagBuilder.split_tags(TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value))
            orig = list(tags)
            notes: List[str] = []

            def key(t: str) -> str:
                return t.split(":", 1)[0].strip().lower()

            # 1. coil refs only where Equipment Master lists them
            for ref in ("hotcoilref", "chilledcoilref"):
                if any(key(t) == ref for t in tags) and em and ref not in allowed:
                    tags = [t for t in tags if key(t) != ref]
                    notes.append(f"{ref.replace('coilref', 'CoilRef')} removed — not an Equipment Master tag for {code}")
                    stats["coil_ref_removed"] += 1
            # waterside (Waterside Mapping Guidelines): pumps carry no bare
            # loop-level tag; water tanks carry their medium + water tags
            if _WATER_PUMP_RE.match(code):
                bad = [t for t in tags if key(t) in _BARE_LOOP_LEVEL]
                if bad:
                    tags = [t for t in tags if key(t) not in _BARE_LOOP_LEVEL]
                    notes.append(f"{', '.join(bad)} removed — not a pump tag (Waterside Mapping Guidelines)")
                    stats["waterside_fixed"] += 1
            medium = _TANK_MEDIUM.get(code)
            if medium:
                have = {key(t) for t in tags}
                add = [t for t in medium if t.lower() not in have]
                if add:
                    tags = tags + add
                    notes.append(f"{', '.join(add)} added — water tank tags")
                    stats["waterside_fixed"] += 1
            if code == "AIR_HEAT":
                eid = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value)
                tags, n = _air_heat_heating(tags, objs.get(eid, set()), info, site_hw_ref or hw_plant,
                                            steam_plant, key)
                notes.extend(n)
                if n:
                    stats["air_heat_heating"] += 1

            # 2. terminal-unit reheat from Discovery
            if _TERMINAL_RE.match(dis) and info:
                eid = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value)
                o_ids = objs.get(eid, set())
                points = [p for o in o_ids for p in info.get(o, {}).get("points", [])]
                cfg = [v for o in o_ids for (t, v) in info.get(o, {}).get("vals", [])
                       if re.search(r"(?i)reheat type|heat type", t) and v]
                has_heat = any(_HEAT_POINT_RE.search(p) for p in points)
                c = cfg[0] if cfg else ""
                kind = ("none" if c and _NONE_RE.match(c) else
                        "elec" if c and _ELEC_RE.search(c) else
                        "hydronic" if c and _HYDRONIC_RE.search(c) else "")
                if points:
                    if has_heat and kind == "hydronic":
                        steam_only = bool(steam_plant) and not hw_plant
                        heat_tag = "steamHeat" if steam_only else "hotWaterReheat"
                        tags = [t for t in tags if key(t) not in _REHEAT_TAGS] + [heat_tag]
                        if steam_only:
                            if not any(key(t) == "steamplantref" for t in tags):
                                tags.append(f"steamPlantRef:{steam_plant}")
                        else:
                            if hw_plant and not any(key(t) == "hotwaterplantref" for t in tags):
                                tags.append(f"hotWaterPlantRef:{hw_plant}")
                            if "hotcoilref" in allowed and not any(key(t) == "hotcoilref" for t in tags):
                                tags.append(f"hotCoilRef:{hw_loop}" if hw_loop else "hotCoilRef")
                        notes.append(f"reheat from Discovery: heat point + 'Reheat Type = {c}' -> {heat_tag}"
                                     + ("" if hw_loop or steam_only or "hotcoilref" not in allowed else "; " + "; ".join(loop_notes)))
                        if re.search(r"(?i)steam", c) and not steam_only:
                            notes.append("config says steam/water — site has a hot water plant, taken as hot water; verify")
                        stats["reheat_hw"] += 1
                    elif has_heat and kind == "elec":
                        tags = [t for t in tags if key(t) not in _REHEAT_TAGS and key(t) != "hotcoilref"] + ["elecReheat"]
                        notes.append(f"reheat from Discovery: heat point + 'Reheat Type = {c}' -> elecReheat")
                        stats["reheat_elec"] += 1
                    elif not has_heat and (not c or kind == "none"):
                        if not any(key(t) == "coolonly" for t in tags):
                            tags = [t for t in tags if key(t) not in _REHEAT_TAGS and key(t) != "hotcoilref"] + ["coolOnly"]
                            notes.append("no heating point in Discovery -> coolOnly")
                            stats["cool_only"] += 1
                    elif not has_heat and kind in ("hydronic", "elec"):
                        notes.append(f"Config: Reheat Type = '{c}' but no heating point in Discovery — "
                                     "tags left as they are; verify (config may be a default)")
                        stats["flagged"] += 1
                    elif has_heat and not kind:
                        notes.append("heating point but no 'Reheat Type' config — reheat type not set; verify")
                        stats["flagged"] += 1

                    # balancing method from the BMS: an airflow measurement /
                    # flow setpoint means flow control (pressure independent);
                    # damper position only means pressure dependent
                    bal_keys = {"unknownbalancingmethod", "pressureindependent", "pressuredependent"}
                    have = [t for t in tags if key(t) in bal_keys]
                    if not have or any(key(t) == "unknownbalancingmethod" for t in have):
                        flow_pts = sorted({p for p in points if _FLOW_POINT_RE.search(p)})
                        bal = "pressureIndependent" if flow_pts else "pressureDependent"
                        tags = [t for t in tags if key(t) not in bal_keys] + [bal]
                        notes.append(
                            f"{bal} from BMS: airflow points {flow_pts[:3]}" if flow_pts else
                            f"{bal} from BMS: no airflow / flow setpoint point (damper position only); verify"
                        )
                        stats["pressure_independent" if flow_pts else "pressure_dependent"] += 1

            new = TagBuilder.dedupe_tags(tags)
            if new != orig:
                ws.cell(row=r, column=fts_c, value=",".join(new))
                highlight_cell(ws, r, fts_c, CHANGED_FILL)
            if notes:
                cell = ws.cell(row=r, column=notes_c)
                cell.value = TagBuilder.append_note(TagBuilder.safe_str(cell.value), "; ".join(notes))
    if log:
        log("  Coil refs / reheat: " + ", ".join(f"{k}={v}" for k, v in stats.items()))
    return stats
