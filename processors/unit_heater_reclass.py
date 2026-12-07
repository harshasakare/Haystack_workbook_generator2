"""
unit_heater_reclass.py — FCU rows that are really unit heaters -> AIR_HEAT.

Discovery often types fin tubes, cabinet unit heaters and convectors the same
as fan coils (e.g. all 'SCU'), so BBAI maps them as FCU. They're told apart by
their points, with the name as confirmation:

  * unit heater: no cooling point and no outdoor-air / ventilation point, and
    the name is not a unit ventilator (UV); the name has a heater token
    (FT, CU, CUH, CH, UH, fin tube, cabinet, convector, unit heater, radiator).
  * points say heater but the name has no heater token, or the name says
    heater but the points show cooling / outdoor air -> flagged, not renamed.

Only BB code FCU rows are considered (an AHU named 'Kitchen Fin Tube' with
cooling and an OA damper stays an AHU). A reclassified row keeps its id,
systemTag, spaceRef and hotWaterPlantRef; gets dis AIR_HEAT_NN, asset_type /
equipment_type 'UnitHeater' and the Equipment Master essential tags for
AIR_HEAT; FCU-only tags are dropped. pointList dis are renamed to match.
Runs right after the workbook is loaded, before point naming / rescue.

Also ``fix_constant_volume_ahus``: an AHU/RTU whose Discovery object reports
'Config: Supply Fan Speed Type' = constant gets constantVolume instead of
variableVolume (runs after the EquipList stage).
"""
from __future__ import annotations

import re
from typing import Callable, Dict, List, Optional, Set

import pandas as pd
from openpyxl import Workbook

from config import EquipListCols, PointListCols, SheetNames
from processors.base_processor import BaseProcessor
from utils.excel_formatter import CHANGED_FILL, YELLOW_FILL, highlight_cell
from utils.tag_builder import TagBuilder

_COOL_RE = re.compile(
    r"(?i)(?<!heat/)\bcool(?:ing)?\b(?!\s*mode)(?:\s*(?:output|valve|stage|demand|capacity|command|setpoint|sp|status|enable))?"
    r"|compressor|\bdx\b|chilled"
)
_OA_RE = re.compile(r"(?i)outdoor air|outside air|ventilation|economi|\boa damper|fresh air|mixed air")
_UV_RE = re.compile(r"(?i)(?<![a-z])uv(?![a-z])|unit vent")
_HEATER_RE = re.compile(
    r"(?i)(?<![a-z])(ft|cu|cuh|ch|uh)(?![a-z])|fin ?tube|cabinet|convector|unit ?heater|radiat|air curtain"
)
_DROP_TAGS = {"standalone", "fcu", "unknowncooling", "nocool", "hotwaterheat", "unknownheating"}
_DROP_TAG_KEYS = {"hotcoilref", "chilledcoilref"}
_FCU_CODE_RE = re.compile(r"^FCU(?:_|$)", re.IGNORECASE)


def _headers(ws) -> Dict[str, int]:
    return {str(c.value).strip().lower(): c.column for c in ws[1] if c.value is not None}


def _col(h: Dict[str, int], alts) -> Optional[int]:
    return next((h[a.lower()] for a in alts if a.lower() in h), None)


def _air_heat_tags(equip_master_df: Optional[pd.DataFrame]) -> List[str]:
    tags = ["hvac", "radiator", "radiantEquip", "equip"]
    if equip_master_df is None or equip_master_df.empty:
        return tags
    cols = {c.lower(): c for c in equip_master_df.columns}
    ab = cols.get("bb equip abbreviation")
    ess = next((c for k, c in cols.items() if k.startswith("haystack essential")), None)
    if not ab or not ess:
        return tags
    row = equip_master_df[equip_master_df[ab].astype(str).str.strip().str.upper() == "AIR_HEAT"]
    if row.empty:
        return tags
    found = [t.strip() for t in re.split(r"[,\s]+", str(row[ess].iloc[0])) if t.strip() and t.strip().lower() != "nan"]
    return found or tags


def _object_points(discovery_df: Optional[pd.DataFrame]):
    """{object id lower: [tisDisplayName, ...]}, {name lower: object id}, {object id: [(name, value)]}."""
    pts: Dict[str, List[str]] = {}
    by_name: Dict[str, str] = {}
    vals: Dict[str, List[tuple]] = {}
    if discovery_df is None or discovery_df.empty:
        return pts, by_name, vals
    c = {x.lower(): x for x in discovery_df.columns}
    id_c, nm_c, tis_c = c.get("equipmentid"), c.get("equipmentname"), c.get("tisdisplayname")
    cv_c = c.get("currentvalue")
    if not id_c or not tis_c:
        return pts, by_name, vals
    for _, r in discovery_df.iterrows():
        oid = TagBuilder.safe_str(r[id_c]).lower()
        if not oid:
            continue
        tis = TagBuilder.safe_str(r[tis_c])
        pts.setdefault(oid, []).append(tis)
        vals.setdefault(oid, []).append((tis, TagBuilder.safe_str(r[cv_c]) if cv_c else ""))
        if nm_c:
            by_name.setdefault(re.sub(r"\s+", " ", TagBuilder.safe_str(r[nm_c])).strip().lower(), oid)
    return pts, by_name, vals


def _equip_objects(wb: Workbook, by_name: Dict[str, str]) -> Dict[str, Set[str]]:
    """{equipList id: Discovery object ids} from controllerId, systemTag and pointList controllerIds."""
    out: Dict[str, Set[str]] = {}
    es = BaseProcessor._find_sheet(wb, SheetNames.EQUIP_LIST)
    if es:
        ws = wb[es]; h = _headers(ws)
        id_c = _col(h, ["id"]); ct_c = _col(h, ["controllerId"]); fts_c = _col(h, ["fullTagset", "fullTagSet"])
        for r in range(2, ws.max_row + 1):
            eid = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value) if id_c else ""
            if not eid:
                continue
            s = out.setdefault(eid, set())
            ctrl = TagBuilder.safe_str(ws.cell(row=r, column=ct_c).value).lower() if ct_c else ""
            if ctrl and ctrl != "none":
                s.add(ctrl)
            fts = TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value) if fts_c else ""
            m = re.search(r"systemTag:([^,]+)", fts)
            if m:
                oid = by_name.get(re.sub(r"\s+", " ", m.group(1)).strip().strip('"').lower())
                if oid:
                    s.add(oid)
    ps = BaseProcessor._find_sheet(wb, SheetNames.POINT_LIST)
    if ps:
        ws = wb[ps]; h = _headers(ws)
        eq_c = _col(h, ["equipId"]); ct_c = _col(h, ["controllerId"])
        if eq_c and ct_c:
            for r in range(2, ws.max_row + 1):
                eid = TagBuilder.normalize_id(ws.cell(row=r, column=eq_c).value)
                ctrl = TagBuilder.safe_str(ws.cell(row=r, column=ct_c).value).lower()
                if eid and ctrl:
                    out.setdefault(eid, set()).add(ctrl)
    return out


def reclassify_unit_heaters(
    wb: Workbook,
    discovery_df: Optional[pd.DataFrame],
    equip_master_df: Optional[pd.DataFrame] = None,
    log: Optional[Callable[[str], None]] = None,
) -> int:
    es = BaseProcessor._find_sheet(wb, SheetNames.EQUIP_LIST)
    if not es:
        return 0
    pts, by_name, _ = _object_points(discovery_df)
    if not pts:
        return 0
    objs = _equip_objects(wb, by_name)
    ws = wb[es]; h = _headers(ws)
    id_c, dis_c = _col(h, ["id"]), _col(h, EquipListCols.EQUIP_ALTS)
    at_c, et_c = _col(h, ["asset_type", "assetType"]), _col(h, ["equipment_type", "equipmentType"])
    fts_c = _col(h, ["fullTagset", "fullTagSet"])
    notes_c = h.get(EquipListCols.REVIEW_NOTES.lower())
    if not notes_c:
        notes_c = ws.max_column + 1
        ws.cell(row=1, column=notes_c, value=EquipListCols.REVIEW_NOTES)
    if not (id_c and dis_c and fts_c):
        return 0

    existing = {TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value).upper() for r in range(2, ws.max_row + 1)}
    next_n = 1
    for d in existing:
        m = re.match(r"^AIR_HEAT_(\d+)$", d)
        if m:
            next_n = max(next_n, int(m.group(1)) + 1)
    base_tags = _air_heat_tags(equip_master_df)

    renamed: Dict[str, str] = {}   # equip id -> new dis
    flagged = 0
    for r in range(2, ws.max_row + 1):
        dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value)
        if not _FCU_CODE_RE.match(dis):
            continue
        eid = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value)
        tags = TagBuilder.split_tags(TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value))
        sys_name = next((t.split(":", 1)[1] for t in tags if t.lower().startswith("systemtag:")), "")
        points = [p for o in objs.get(eid, set()) for p in pts.get(o, [])]
        if not points:
            continue
        has_cool = any(_COOL_RE.search(p) and "heat/cool" not in p.lower() for p in points)
        has_oa = any(_OA_RE.search(p) for p in points)
        is_uv = bool(_UV_RE.search(sys_name))
        heater_name = bool(_HEATER_RE.search(sys_name))
        heater_points = not has_cool and not has_oa
        note_cell = ws.cell(row=r, column=notes_c)
        if heater_points and heater_name and not is_uv:
            new = f"AIR_HEAT_{next_n:02d}"
            while new in existing:
                next_n += 1
                new = f"AIR_HEAT_{next_n:02d}"
            existing.add(new)
            next_n += 1
            keep = [t for t in tags
                    if t.strip().lower() not in _DROP_TAGS
                    and t.split(":", 1)[0].strip().lower() not in _DROP_TAG_KEYS]
            if not any(t.lower() == "hotwaterheat" for t in tags):
                keep = [t for t in keep if t.split(":", 1)[0].strip().lower() != "hotwaterplantref"]
            new_tags = TagBuilder.dedupe_tags(base_tags + keep)
            ws.cell(row=r, column=dis_c, value=new)
            ws.cell(row=r, column=fts_c, value=",".join(new_tags))
            if at_c:
                ws.cell(row=r, column=at_c, value="UnitHeater")
            if et_c:
                ws.cell(row=r, column=et_c, value="UnitHeater")
            highlight_cell(ws, r, dis_c, CHANGED_FILL)
            highlight_cell(ws, r, fts_c, CHANGED_FILL)
            note = (f"reclassified FCU -> unit heater: was '{dis}'; Discovery object '{sys_name}' has no cooling "
                    "and no outdoor-air point (heating / space temperature only) — AIR_HEAT / UnitHeater, "
                    "Equipment Master tags applied")
            if any(t.lower() == "noheat" for t in tags):
                note += "; noHeat — no heating point found either (sensor only?), verify"
            note_cell.value = TagBuilder.append_note(TagBuilder.safe_str(note_cell.value), note)
            renamed[eid] = new
            if eid:
                renamed[f"__old__{eid}"] = dis
        elif heater_points and not is_uv and not heater_name:
            note_cell.value = TagBuilder.append_note(
                TagBuilder.safe_str(note_cell.value),
                f"possible unit heater: no cooling / outdoor-air point, but name '{sys_name}' doesn't say heater — "
                "verify FCU vs AIR_HEAT",
            )
            flagged += 1
        elif heater_name and not is_uv and (has_cool or has_oa):
            note_cell.value = TagBuilder.append_note(
                TagBuilder.safe_str(note_cell.value),
                f"name '{sys_name}' suggests a heater but points show "
                f"{'cooling' if has_cool else ''}{' and ' if has_cool and has_oa else ''}{'outdoor air' if has_oa else ''}"
                " — kept FCU, verify",
            )
            flagged += 1

    # pointList dis: equipment segment follows the new name
    pts_renamed = 0
    ps = BaseProcessor._find_sheet(wb, SheetNames.POINT_LIST)
    if ps and renamed:
        pws = wb[ps]; ph = _headers(pws)
        eq_c, pdis_c = _col(ph, ["equipId"]), _col(ph, PointListCols.DIS_ALTS)
        if eq_c and pdis_c:
            for r in range(2, pws.max_row + 1):
                eid = TagBuilder.normalize_id(pws.cell(row=r, column=eq_c).value)
                new = renamed.get(eid)
                if not new:
                    continue
                old = renamed.get(f"__old__{eid}", "")
                d = TagBuilder.safe_str(pws.cell(row=r, column=pdis_c).value)
                parts = d.split("-")
                if old and old in parts:
                    parts[parts.index(old)] = new
                    pws.cell(row=r, column=pdis_c, value="-".join(parts))
                    pts_renamed += 1
    n = len([k for k in renamed if not k.startswith("__old__")])
    if log and (n or flagged):
        log(f"  Unit heaters: {n} FCU row(s) reclassified to AIR_HEAT ({pts_renamed} pointList dis renamed); "
            f"{flagged} flagged for review.")
    return n


# ── AHU vs RTU ───────────────────────────────────────────────────────────────
_RTU_NAME_RE = re.compile(r"(?i)(?<![a-z])(rtu|roof ?top)(?![a-z])")
_AHU_NAME_RE = re.compile(r"(?i)(?<![a-z])ahu(?![a-z])|air ?handl")
_UNIT_NUM_RE = re.compile(r"(?i)(?<![a-z])(?:rtu|ahu)\s*[-_ ]?\s*0*(\d+)")
_DX_POINT_RE = re.compile(r"(?i)compressor|(?<![a-z])comp\s*\d|condenser fan|refrigerant")
# Trane packaged rooftop model prefixes (Voyager/Precedent/Odyssey: TSC/TSJ/YSC/YHC/WSC/THC...,
# IntelliPak S_HG...) — a packaged-unit model number is rooftop evidence.
_PACKAGED_MODEL_RE = re.compile(r"^(?:[TYWD][A-Z]{2}\d{2,3}|S[A-Z]{2}[A-Z0-9]\d)", re.IGNORECASE)
_CODE_NUM_RE = re.compile(r"^(AHU|RTU)(?:_(\d+))?(?:_\d+)*$", re.IGNORECASE)


def _object_info(discovery_df: Optional[pd.DataFrame]) -> Dict[str, Dict[str, object]]:
    """{object id: {'name', 'src', 'points': [tis], 'vals': [(tis, value)]}}."""
    info: Dict[str, Dict[str, object]] = {}
    if discovery_df is None or discovery_df.empty:
        return info
    c = {x.lower(): x for x in discovery_df.columns}
    id_c, nm_c, tis_c = c.get("equipmentid"), c.get("equipmentname"), c.get("tisdisplayname")
    src_c, cv_c = c.get("sourceuri"), c.get("currentvalue")
    if not id_c or not tis_c:
        return info
    for _, r in discovery_df.iterrows():
        oid = TagBuilder.safe_str(r[id_c]).lower()
        if not oid:
            continue
        d = info.setdefault(oid, {"name": TagBuilder.safe_str(r[nm_c]) if nm_c else "",
                                  "src": TagBuilder.safe_str(r[src_c]) if src_c else "", "points": [], "vals": []})
        tis = TagBuilder.safe_str(r[tis_c])
        d["points"].append(tis)
        d["vals"].append((tis, TagBuilder.safe_str(r[cv_c]) if cv_c else ""))
    return info


def _dx_evidence(objs: Set[str], info: Dict[str, Dict[str, object]]) -> List[str]:
    """Reasons this unit is a packaged / DX rooftop unit (empty = none found)."""
    why: List[str] = []
    for o in objs:
        d = info.get(o)
        if not d:
            continue
        if any(_DX_POINT_RE.search(p) for p in d["points"]):
            why.append("compressor points")
        for t, v in d["vals"]:
            if re.search(r"(?i)cool type", t) and re.search(r"(?i)\bdx\b", v):
                why.append("Config: Cool Type = DX")
            if re.search(r"(?i)unit model number", t) and _PACKAGED_MODEL_RE.match(v.strip()):
                why.append(f"packaged-unit model {v.strip()[:8]}")
        if re.search(r"(?i)/rt/", str(d["src"])):
            why.append(f"rooftop sourceUri {d['src']}")
    return list(dict.fromkeys(why))


def reclassify_ahu_rtu(
    wb: Workbook, discovery_df: Optional[pd.DataFrame], log: Optional[Callable[[str], None]] = None
) -> int:
    """
    AHU / RTU naming from the unit itself: RTU when the BMS name says RTU or
    the object shows DX / packaged-rooftop evidence; AHU when the name says
    AHU and there's no such evidence. Number from the BMS name (AHU-4 ->
    AHU_04); a second unit with the same number gets _01; a unit with no
    number keeps its name unless its code changes or its number belongs to
    another unit, then it gets the next free number. Name vs. points
    conflicts are flagged, not renamed. Ids stay; pointList dis follow.
    """
    es = BaseProcessor._find_sheet(wb, SheetNames.EQUIP_LIST)
    info = _object_info(discovery_df)
    if not es or not info:
        return 0
    by_name = {re.sub(r"\s+", " ", str(d["name"])).strip().lower(): o for o, d in info.items()}
    objs = _equip_objects(wb, by_name)
    ws = wb[es]; h = _headers(ws)
    id_c, dis_c, fts_c = _col(h, ["id"]), _col(h, EquipListCols.EQUIP_ALTS), _col(h, ["fullTagset", "fullTagSet"])
    notes_c = h.get(EquipListCols.REVIEW_NOTES.lower())
    if not (id_c and dis_c and fts_c):
        return 0
    if not notes_c:
        notes_c = ws.max_column + 1
        ws.cell(row=1, column=notes_c, value=EquipListCols.REVIEW_NOTES)

    units = []  # (row, id, dis, code, cur_num, target_code, bms_num, sys_name, why)
    all_dis = {}
    for r in range(2, ws.max_row + 1):
        dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value).strip()
        all_dis[r] = dis.upper()
        m = _CODE_NUM_RE.match(dis)
        if not m:
            continue
        eid = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value)
        tags = TagBuilder.split_tags(TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value))
        sys_name = next((t.split(":", 1)[1].strip() for t in tags if t.lower().startswith("systemtag:")), "")
        name_rtu, name_ahu = bool(_RTU_NAME_RE.search(sys_name)), bool(_AHU_NAME_RE.search(sys_name))
        why = _dx_evidence(objs.get(eid, set()), info)
        code = m.group(1).upper()
        target = code
        if name_rtu and not name_ahu:
            target = "RTU"
        elif name_ahu and not name_rtu:
            if why:
                c = ws.cell(row=r, column=notes_c)
                c.value = TagBuilder.append_note(
                    TagBuilder.safe_str(c.value),
                    f"name '{sys_name}' says AHU but Discovery shows {', '.join(why)} — AHU with DX or a rooftop unit? verify",
                )
                target = code
            else:
                target = "AHU"
        elif not name_rtu and not name_ahu and why:
            target = "RTU"
        nm = _UNIT_NUM_RE.search(sys_name)
        bms = int(nm.group(1)) if nm else None
        units.append([r, eid, dis, code, int(m.group(2)) if m.group(2) else None, target, bms, sys_name, why])

    bms_used = {(u[5], u[6]) for u in units if u[6] is not None}
    def needs(u):
        r, eid, dis, code, cur, target, bms, _, _ = u
        if target != code:
            return True
        if bms is not None:
            return dis.upper() != f"{target}_{bms:02d}"
        return cur is not None and (target, cur) in bms_used
    changing = [u for u in units if needs(u)]
    taken = {all_dis[r] for r in all_dis if r not in {u[0] for u in changing}}

    def free(code, num):
        base = f"{code}_{num:02d}"
        if base not in taken:
            return base
        k = 1
        while f"{base}_{k:02d}" in taken:
            k += 1
        return f"{base}_{k:02d}"

    renamed: Dict[str, tuple] = {}
    for u in sorted(changing, key=lambda u: (u[6] is None, u[0])):
        r, eid, dis, code, cur, target, bms, sys_name, why = u
        if bms is not None:
            new = free(target, bms)
        else:
            hi = max([n for (c, n) in bms_used if c == target] + [0])
            n = hi + 1
            while f"{target}_{n:02d}" in taken:
                n += 1
            new = f"{target}_{n:02d}"
        taken.add(new)
        if new == dis.upper():
            continue
        ws.cell(row=r, column=dis_c, value=new)
        highlight_cell(ws, r, dis_c, CHANGED_FILL)
        reason = (f"BMS name '{sys_name}'" + (f" and {', '.join(why)}" if why else "")) if target != code else \
                 f"number from BMS name '{sys_name}'" if bms is not None else \
                 f"'{sys_name}' has no BMS number and {code}_{cur:02d} is another unit's number — next free number"
        c = ws.cell(row=r, column=notes_c)
        c.value = TagBuilder.append_note(TagBuilder.safe_str(c.value), f"renamed '{dis}' -> '{new}' ({reason})")
        renamed[eid] = (dis, new)

    pts_renamed = 0
    ps = BaseProcessor._find_sheet(wb, SheetNames.POINT_LIST)
    if ps and renamed:
        pws = wb[ps]; ph = _headers(pws)
        eq_c, pdis_c = _col(ph, ["equipId"]), _col(ph, PointListCols.DIS_ALTS)
        if eq_c and pdis_c:
            for r in range(2, pws.max_row + 1):
                eid = TagBuilder.normalize_id(pws.cell(row=r, column=eq_c).value)
                if eid not in renamed:
                    continue
                old, new = renamed[eid]
                parts = TagBuilder.safe_str(pws.cell(row=r, column=pdis_c).value).split("-")
                if old in parts:
                    parts[parts.index(old)] = new
                    pws.cell(row=r, column=pdis_c, value="-".join(parts))
                    pts_renamed += 1
    if log and renamed:
        log(f"  AHU/RTU naming: {len(renamed)} unit(s) renamed ({', '.join(f'{o}->{n}' for o, n in renamed.values())}); "
            f"{pts_renamed} pointList dis renamed.")
    return len(renamed)


def fix_ahu_rtu_tags(
    wb: Workbook, discovery_df: Optional[pd.DataFrame], log: Optional[Callable[[str], None]] = None
) -> int:
    """AHU rows with no DX / rooftop evidence: drop 'rooftop', dxCool -> unknownCooling (flagged)."""
    info = _object_info(discovery_df)
    if not info:
        return 0
    by_name = {re.sub(r"\s+", " ", str(d["name"])).strip().lower(): o for o, d in info.items()}
    objs = _equip_objects(wb, by_name)
    fixed = 0
    for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
        s = BaseProcessor._find_sheet(wb, sheet_name)
        if not s:
            continue
        ws = wb[s]; h = _headers(ws)
        id_c, dis_c, fts_c = _col(h, ["id"]), _col(h, EquipListCols.EQUIP_ALTS), _col(h, ["fullTagset", "fullTagSet"])
        notes_c = h.get(EquipListCols.REVIEW_NOTES.lower())
        if not (id_c and dis_c and fts_c and notes_c):
            continue
        for r in range(2, ws.max_row + 1):
            dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value).upper()
            if not re.match(r"^AHU(?:_|$)", dis):
                continue
            eid = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value)
            if _dx_evidence(objs.get(eid, set()), info):
                continue
            tags = TagBuilder.split_tags(TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value))
            low = [t.lower() for t in tags]
            if "rooftop" not in low and "dxcool" not in low:
                continue
            new = []
            for t in tags:
                if t.lower() == "rooftop":
                    continue
                new.append("unknownCooling" if t.lower() == "dxcool" else t)
            ws.cell(row=r, column=fts_c, value=",".join(TagBuilder.dedupe_tags(new)))
            highlight_cell(ws, r, fts_c, CHANGED_FILL)
            c = ws.cell(row=r, column=notes_c)
            c.value = TagBuilder.append_note(
                TagBuilder.safe_str(c.value),
                "AHU with no compressor / DX / rooftop evidence in Discovery: 'rooftop' removed, dxCool -> "
                "unknownCooling — set the real cooling tag (chilledWaterCool / dxCool) if known",
            )
            fixed += 1
    if log and fixed:
        log(f"  AHU tags: {fixed} row(s) rooftop removed / dxCool -> unknownCooling (no DX evidence).")
    return fixed


def fix_constant_volume_ahus(
    wb: Workbook, discovery_df: Optional[pd.DataFrame], log: Optional[Callable[[str], None]] = None
) -> int:
    """variableVolume -> constantVolume on AHU/RTU rows whose Discovery fan config says constant / 1 speed."""
    pts, by_name, vals = _object_points(discovery_df)
    if not vals:
        return 0
    objs = _equip_objects(wb, by_name)
    fixed = 0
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
            dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value).upper()
            if not re.match(r"^(AHU|RTU|MAU|DOAS)(?:_|$)", dis):
                continue
            eid = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value)
            cfg = [(t, v) for o in objs.get(eid, set()) for (t, v) in vals.get(o, []) if v]
            if any(re.search(r"(?i)single zone vav", t) and v.strip().lower() in ("yes", "true", "1") for t, v in cfg):
                continue
            speed = [v for t, v in cfg if re.search(r"(?i)supply fan speed type", t) and "constant" in v.lower()]
            speed += [v for t, v in cfg if re.search(r"(?i)supply fan type", t)
                      and re.search(r"(?i)^\s*(1|one|single)\s*speed|constant", v)]
            if not speed:
                continue
            tags = TagBuilder.split_tags(TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value))
            if not any(t.lower() == "variablevolume" for t in tags):
                continue
            tags = [("constantVolume" if t.lower() == "variablevolume" else t) for t in tags]
            ws.cell(row=r, column=fts_c, value=",".join(TagBuilder.dedupe_tags(tags)))
            highlight_cell(ws, r, fts_c, CHANGED_FILL)
            c = ws.cell(row=r, column=notes_c)
            c.value = TagBuilder.append_note(
                TagBuilder.safe_str(c.value),
                f"variableVolume -> constantVolume: Discovery supply fan config = '{speed[0]}'",
            )
            fixed += 1
    if log and fixed:
        log(f"  Constant-volume AHUs: {fixed} row(s) variableVolume -> constantVolume.")
    return fixed
