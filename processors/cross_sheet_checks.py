"""
cross_sheet_checks.py — consistency checks that need every sheet finished
(equipList, rescuedEquip, pointList, rescuedPoints), so they run after the
EquipList stage. Flag only: an orange cell plus a note; nothing is moved,
renamed or deleted.

1. ``flag_point_equipment_mismatches`` — each point's Discovery object
   (its ``controllerId``) is compared with the equipment its ``equipId``
   points to. Catches points left on the wrong row when equipList ids are
   renumbered (e.g. RF-02's points kept equipId 145 after 145 became
   HOT_WATER_PLANT).
2. ``flag_wrong_ref_targets`` — equipment Ref tags must point to equipment
   of the right kind: ahuRef -> an air handler (AHU/RTU/MAU/DOAS/ERV…),
   *WaterPlantRef -> a water plant, *LoopRef -> a water loop
   (Waterside Mapping Guidelines), and the id must exist.
"""
from __future__ import annotations

import re
from typing import Callable, Dict, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from config import EquipListCols, PointListCols, SheetNames
from processors.base_processor import BaseProcessor
from utils.excel_formatter import CHANGED_FILL, DUPLICATE_FILL, ORANGE_FILL, YELLOW_FILL, highlight_cell, highlight_row
from utils.tag_builder import TagBuilder

POINT_MISMATCH_FLAG = "EQUIP MISMATCH"
WRONG_REF_FLAG = "WRONG REF"
REMOVED_POINTS_SHEET = "removedPoints"


def append_removed_points(wb: Workbook, source_sheet: str, headers: List[str], rows: List[List]) -> int:
    """
    Keep a record of points removed from pointList / rescuedPoints: rows are
    appended to the 'removedPoints' sheet (created on first use) with the
    sheet they came from, so a removal can always be checked or undone.
    """
    if not rows:
        return 0
    if REMOVED_POINTS_SHEET in wb.sheetnames:
        ws = wb[REMOVED_POINTS_SHEET]
        existing = [c.value for c in ws[1]]
    else:
        ws = wb.create_sheet(REMOVED_POINTS_SHEET)
        existing = ["removedFrom"] + list(headers)
        ws.append(existing)
    for h in headers:
        if h not in existing:
            existing.append(h)
            ws.cell(row=1, column=len(existing), value=h)
    pos = {h: i for i, h in enumerate(existing)}
    for vals in rows:
        out = [None] * len(existing)
        out[pos["removedFrom"]] = source_sheet
        for h, v in zip(headers, vals):
            out[pos[h]] = v
        ws.append(out)
    return len(rows)


def _norm_name(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip().lower())


def _headers(ws: Worksheet) -> Dict[str, int]:
    """{header lower: 1-based column}."""
    out: Dict[str, int] = {}
    for c in ws[1]:
        if c.value is not None and str(c.value).strip():
            out.setdefault(str(c.value).strip().lower(), c.column)
    return out


def _col(h: Dict[str, int], alts) -> Optional[int]:
    for a in alts:
        if a.lower() in h:
            return h[a.lower()]
    return None


def _notes_col(ws: Worksheet, h: Dict[str, int], name: str) -> int:
    idx = h.get(name.lower())
    if not idx:
        idx = ws.max_column + 1
        ws.cell(row=1, column=idx, value=name)
        h[name.lower()] = idx
    return idx


def _add_note(ws: Worksheet, row: int, col: int, note: str) -> None:
    cur = TagBuilder.safe_str(ws.cell(row=row, column=col).value)
    if note not in cur:
        ws.cell(row=row, column=col, value=TagBuilder.append_note(cur, note))


_FTS_ALTS = ["fullTagset", "fullTagSet", "FullTagSet", "full_tag_set"]


class _Equip:
    __slots__ = ("id", "dis", "asset", "etype", "ctrls", "system_name", "fts", "sheet", "row")

    def __init__(self, **kw):
        for k, v in kw.items():
            setattr(self, k, v)

    def label(self) -> str:
        return f"{self.dis} (id {self.id})"


def _load_equipment(wb: Workbook) -> Dict[str, _Equip]:
    """equipList + rescuedEquip rows by normalized id (equipList wins on a clash)."""
    equips: Dict[str, _Equip] = {}
    for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
        sheet = BaseProcessor._find_sheet(wb, sheet_name)
        if not sheet:
            continue
        ws = wb[sheet]
        h = _headers(ws)
        id_c = _col(h, ["id", "Id", "ID"])
        dis_c = _col(h, EquipListCols.EQUIP_ALTS)
        if not id_c or not dis_c:
            continue
        at_c = _col(h, ["asset_type", "assetType"])
        et_c = _col(h, ["equipment_type", "equipmentType"])
        ctrl_c = _col(h, ["controllerId", "ControllerId", "controller_id"])
        fts_c = _col(h, _FTS_ALTS)
        for r in range(2, ws.max_row + 1):
            eid = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value)
            if not eid or eid in equips:
                continue
            fts = TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value) if fts_c else ""
            system_name = ""
            for t in TagBuilder.split_tags(fts):
                if t.strip().lower().startswith("systemtag:"):
                    system_name = t.split(":", 1)[1].strip().strip('"')
                    break
            ctrl_raw = TagBuilder.safe_str(ws.cell(row=r, column=ctrl_c).value).lower() if ctrl_c else ""
            equips[eid] = _Equip(
                id=eid,
                dis=TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value),
                asset=TagBuilder.safe_str(ws.cell(row=r, column=at_c).value) if at_c else "",
                etype=TagBuilder.safe_str(ws.cell(row=r, column=et_c).value) if et_c else "",
                ctrls={c for c in re.split(r"[,;\s]+", ctrl_raw) if c and c != "none"},
                system_name=system_name,
                fts=fts,
                sheet=sheet,
                row=r,
            )
    return equips


def _discovery_names(discovery_df: Optional[pd.DataFrame]) -> Dict[str, str]:
    """{Discovery equipmentId lower: equipmentName}."""
    if discovery_df is None or discovery_df.empty:
        return {}
    cols = {c.lower(): c for c in discovery_df.columns}
    id_c, name_c = cols.get("equipmentid"), cols.get("equipmentname")
    if not id_c or not name_c:
        return {}
    out: Dict[str, str] = {}
    for eid, name in zip(discovery_df[id_c].astype(str), discovery_df[name_c].astype(str)):
        eid = eid.strip().lower()
        if eid and eid != "nan" and eid not in out:
            out[eid] = name.strip()
    return out


def _owners_by_object(
    equips: Dict[str, _Equip], disc_names: Dict[str, str], namer=None,
) -> Tuple[Dict[str, Set[str]], Dict[str, Set[str]]]:
    """
    ``(owners, objects)``:
      owners[object id]  = equipment ids that object belongs to
      objects[equip id]  = Discovery object ids that equipment owns
    Evidence: the equipment's controllerId, its systemTag naming the
    Discovery object, and the namer's merged-duplicate / replacement /
    controller-view links.
    """
    by_name: Dict[str, Set[str]] = {}
    for oid, name in disc_names.items():
        by_name.setdefault(_norm_name(name), set()).add(oid)

    owners: Dict[str, Set[str]] = {}
    objects: Dict[str, Set[str]] = {}

    def link(oid: str, eid: str) -> None:
        if oid and eid:
            owners.setdefault(oid, set()).add(eid)
            objects.setdefault(eid, set()).add(oid)

    for e in equips.values():
        for oid in e.ctrls:
            link(oid, e.id)
        for oid in by_name.get(_norm_name(e.system_name), set()) if e.system_name else ():
            link(oid, e.id)
    if namer is not None:
        for oid in disc_names:
            for getter in ("linked_duplicate", "replacement_for"):
                fn = getattr(namer, getter, None)
                hit = fn(oid) if fn else None
                if hit:
                    link(oid, TagBuilder.normalize_id(hit[0]))
    return owners, objects


def flag_point_equipment_mismatches(
    wb: Workbook,
    discovery_df: Optional[pd.DataFrame],
    namer=None,
    log: Optional[Callable[[str], None]] = None,
) -> int:
    """
    Flags (orange equipId + dis, 'EQUIP MISMATCH' note) every pointList /
    rescuedPoints row whose equipId:
      * is not an equipList / rescuedEquip id at all, or
      * points to equipment that belongs to a DIFFERENT Discovery object
        than the point's own (its controllerId), while the point's object
        has its own equipment row.
    Rows marked 'not rescued' are skipped; points whose Discovery object has
    no equipment row of its own (e.g. point-group objects) are not judged.
    """
    equips = _load_equipment(wb)
    if not equips:
        return 0
    disc_names = _discovery_names(discovery_df)
    owners, objects = _owners_by_object(equips, disc_names, namer)

    flagged = 0
    for sheet_name in (SheetNames.POINT_LIST, SheetNames.RESCUED_POINTS):
        sheet = BaseProcessor._find_sheet(wb, sheet_name)
        if not sheet:
            continue
        ws = wb[sheet]
        h = _headers(ws)
        eq_c = _col(h, ["equipId", "EquipId", "equip_id"])
        ctrl_c = _col(h, ["controllerId", "ControllerId", "controller_id"])
        dis_c = _col(h, PointListCols.DIS_ALTS)
        if not eq_c or not ctrl_c:
            continue
        notes_c = _notes_col(ws, h, PointListCols.VALIDATION_NOTES)
        for r in range(2, ws.max_row + 1):
            note_now = TagBuilder.safe_str(ws.cell(row=r, column=notes_c).value)
            if note_now.lower().startswith("not rescued") or POINT_MISMATCH_FLAG in note_now:
                continue
            eqid = TagBuilder.normalize_id(ws.cell(row=r, column=eq_c).value)
            ctrl = TagBuilder.safe_str(ws.cell(row=r, column=ctrl_c).value).strip().lower()
            if not eqid or not ctrl:
                continue
            obj_name = disc_names.get(ctrl, ctrl)
            own = owners.get(ctrl, set())
            target = equips.get(eqid)
            if target is None:
                where = (
                    "; it belongs to " + ", ".join(equips[i].label() for i in sorted(own) if i in equips)
                    if own else ""
                )
                note = (
                    f"{POINT_MISMATCH_FLAG}: equipId {eqid} is not in equipList / rescuedEquip "
                    f"(Discovery object '{obj_name}'{where}) — set the correct equipId"
                )
            else:
                if not own or eqid in own:
                    continue
                target_objs = objects.get(eqid, set())
                dedicated_plant = TagBuilder.is_dedicated_plant_object(target.dis, target.etype) or \
                    target.asset.strip().lower() == "dummy"
                if not dedicated_plant and (not target_objs or ctrl in target_objs):
                    continue  # target owns no other object — can't tell, not judged
                right = ", ".join(equips[i].label() for i in sorted(own) if i in equips)
                note = (
                    f"{POINT_MISMATCH_FLAG}: point is from Discovery object '{obj_name}', which belongs to "
                    f"{right}, but equipId {eqid} is {target.dis}"
                    + (" (a dummy plant — no points allowed per Waterside Mapping Guidelines)" if dedicated_plant else "")
                    + " — move it to the right equipment (equipId and dis); equipList ids may have been renumbered"
                )
            _add_note(ws, r, notes_c, note)
            highlight_cell(ws, r, eq_c, ORANGE_FILL)
            if dis_c:
                highlight_cell(ws, r, dis_c, ORANGE_FILL)
            flagged += 1
    if log and flagged:
        log(f"  Point/equipment check: {flagged} point(s) flagged '{POINT_MISMATCH_FLAG}' (orange equipId + dis).")
    return flagged


DUPLICATE_DELETE_FLAG = "DELETE THIS ROW"
_OLD_OBJ_DUP_NOTE = "Duplicate — same point already on this equipment from its other Discovery object; candidate for deletion"


def mark_duplicate_points(
    wb: Workbook,
    discovery_df: Optional[pd.DataFrame],
    namer=None,
    log: Optional[Callable[[str], None]] = None,
) -> int:
    """
    The same point exported twice (e.g. a fan with two Discovery objects):
    rows of one sheet (pointList, rescuedPoints) with the same equipId, dis,
    objectType, pointAddress and addressType. One copy is kept, the others are
    marked for deletion (orange row + 'DELETE THIS ROW' note) — never deleted.

    Copy kept, in order: from a Discovery object the equipment owns (its
    controllerId / systemTag / namer link), then the object with more points
    on this equipment (full point set), then the lowest id. The kept copy gets
    a 'keep this copy' note and stays yellow ('Duplicate Point').
    """
    equips = _load_equipment(wb)
    disc_names = _discovery_names(discovery_df)
    owners, objects = _owners_by_object(equips, disc_names, namer)

    marked = 0
    for sheet_name in (SheetNames.POINT_LIST, SheetNames.RESCUED_POINTS):
        sheet = BaseProcessor._find_sheet(wb, sheet_name)
        if not sheet:
            continue
        ws = wb[sheet]
        h = _headers(ws)
        id_c = _col(h, ["id", "Id", "ID"])
        eq_c = _col(h, ["equipId", "EquipId", "equip_id"])
        dis_c = _col(h, PointListCols.DIS_ALTS)
        ctrl_c = _col(h, ["controllerId", "ControllerId", "controller_id"])
        ot_c = _col(h, ["objectType"])
        addr_c = _col(h, ["pointAddress", "PointAddress", "point_address"])
        at_c = _col(h, PointListCols.ADDRESS_TYPE_ALTS)
        if not (eq_c and dis_c and ctrl_c):
            continue
        notes_c = _notes_col(ws, h, PointListCols.VALIDATION_NOTES)

        def val(r, c):
            return TagBuilder.safe_str(ws.cell(row=r, column=c).value).strip() if c else ""

        groups: Dict[Tuple[str, ...], List[int]] = {}
        pts_per_obj: Dict[Tuple[str, str], int] = {}
        for r in range(2, ws.max_row + 1):
            if val(r, notes_c).lower().startswith("not rescued"):
                continue
            eqid = TagBuilder.normalize_id(ws.cell(row=r, column=eq_c).value)
            dis = val(r, dis_c)
            if not eqid or not dis:
                continue
            ctrl = val(r, ctrl_c).lower()
            pts_per_obj[(eqid, ctrl)] = pts_per_obj.get((eqid, ctrl), 0) + 1
            key = (eqid, dis, val(r, ot_c).upper(),
                   TagBuilder.normalize_id(ws.cell(row=r, column=addr_c).value) if addr_c else "",
                   val(r, at_c).lower())
            groups.setdefault(key, []).append(r)

        for key, rows in groups.items():
            eqid = key[0]
            # A copy from a Discovery object that belongs to ANOTHER equipment
            # is not a duplicate — it's a point on the wrong equipment (left
            # to the EQUIP MISMATCH check), so it's never marked for deletion.
            rows = [
                r for r in rows
                if not owners.get(val(r, ctrl_c).lower()) or eqid in owners.get(val(r, ctrl_c).lower(), set())
            ]
            if len(rows) < 2:
                continue
            own = objects.get(eqid, set())

            def rank(r):
                ctrl = val(r, ctrl_c).lower()
                try:
                    rid = float(val(r, id_c)) if id_c else r
                except ValueError:
                    rid = r
                return (0 if ctrl in own else 1, -pts_per_obj.get((eqid, ctrl), 0), rid)

            keep = min(rows, key=rank)
            keep_id = val(keep, id_c) or f"row {keep}"
            keep_ctrl = val(keep, ctrl_c).lower()
            keep_obj = disc_names.get(keep_ctrl, keep_ctrl)
            # kept copy: clear an earlier 'candidate for deletion' on it
            kn = val(keep, notes_c)
            if _OLD_OBJ_DUP_NOTE in kn or DUPLICATE_DELETE_FLAG in kn:
                kn = kn.replace("; " + _OLD_OBJ_DUP_NOTE, "").replace(_OLD_OBJ_DUP_NOTE, "")
                highlight_row(ws, keep, DUPLICATE_FILL)
                if "correct point name" in kn.lower() and dis_c:
                    highlight_cell(ws, keep, dis_c, ORANGE_FILL)
            others = [r for r in rows if r != keep]
            other_ids = ", ".join(val(r, id_c) or f"row {r}" for r in others)
            ws.cell(row=keep, column=notes_c, value=TagBuilder.append_note(
                kn, f"Duplicate Point — keep this copy (Discovery object '{keep_obj}'); duplicate(s) {other_ids} marked for deletion"
            ))
            for r in others:
                ctrl = val(r, ctrl_c).lower()
                _add_note(ws, r, notes_c, (
                    f"{DUPLICATE_DELETE_FLAG}: duplicate of id {keep_id} (same point on this equipment from "
                    f"another Discovery object '{disc_names.get(ctrl, ctrl)}'); keep id {keep_id} from "
                    f"'{keep_obj}' — candidate for deletion"
                ))
                highlight_row(ws, r, ORANGE_FILL)
                marked += 1
    if log and marked:
        log(f"  Duplicate points: {marked} copy(ies) marked '{DUPLICATE_DELETE_FLAG}' (orange row), one copy kept.")
    return marked


def fill_blank_curvals(
    wb: Workbook, discovery_df: Optional[pd.DataFrame], log: Optional[Callable[[str], None]] = None
) -> Tuple[int, int]:
    """
    pointList / rescuedPoints: a blank curVal is filled from the BMS — the
    Discovery currentValue of the same point (controllerId + pointAddress =
    equipmentId + propertyId). kind 'number' values are written as numbers.
    Returns (filled, still blank because the BMS value is blank too).
    """
    if discovery_df is None or discovery_df.empty:
        return 0, 0
    cols = {c.lower(): c for c in discovery_df.columns}
    e_c, p_c, v_c = cols.get("equipmentid"), cols.get("propertyid"), cols.get("currentvalue")
    if not (e_c and p_c and v_c):
        return 0, 0
    bms: Dict[Tuple[str, str], str] = {}
    for e, pid, v in zip(discovery_df[e_c], discovery_df[p_c], discovery_df[v_c]):
        key = (TagBuilder.safe_str(e).lower(), TagBuilder.normalize_id(pid))
        if key[0] and key[1] and key not in bms:
            bms[key] = TagBuilder.safe_str(v).strip()
    filled = left = 0
    for sheet_name in (SheetNames.POINT_LIST, SheetNames.RESCUED_POINTS):
        sheet = BaseProcessor._find_sheet(wb, sheet_name)
        if not sheet:
            continue
        ws = wb[sheet]
        h = _headers(ws)
        cv_c = _col(h, PointListCols.CUR_VAL_ALTS)
        ctrl_c = _col(h, ["controllerId", "ControllerId", "controller_id"])
        addr_c = _col(h, ["pointAddress", "PointAddress", "point_address"])
        kind_c = _col(h, PointListCols.KIND_ALTS)
        if not (cv_c and ctrl_c and addr_c):
            continue
        notes_c = _notes_col(ws, h, PointListCols.VALIDATION_NOTES)
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(row=r, column=cv_c)
            if TagBuilder.safe_str(cell.value).strip():
                continue
            ctrl = TagBuilder.safe_str(ws.cell(row=r, column=ctrl_c).value).lower()
            addr = TagBuilder.normalize_id(ws.cell(row=r, column=addr_c).value)
            val = bms.get((ctrl, addr), "")
            if not val:
                if ctrl and addr:
                    left += 1
                continue
            kind = TagBuilder.safe_str(ws.cell(row=r, column=kind_c).value).lower() if kind_c else ""
            out = val
            if kind == "number":
                try:
                    f = float(val)
                    out = int(f) if f.is_integer() else round(f, 4)
                except ValueError:
                    pass
            cell.value = out
            _add_note(ws, r, notes_c, "curVal from BMS (Discovery currentValue)")
            filled += 1
    if log and (filled or left):
        log(f"  curVal: {filled} blank value(s) filled from the BMS; {left} still blank (blank in the BMS too).")
    return filled, left


_NO_UNIT = {"", "nan", "none", "nounit", "unknown"}


def _bms_unit(tgt: str, src: str, context: str) -> Optional[str]:
    """Abbreviated unit from Discovery (target unit first, then source); None when the BMS has none."""
    from config import UnitAbbreviations
    for raw in (tgt, src):
        key = (raw or "").strip().lower()
        if key in _NO_UNIT:
            continue
        if key == "percent" and re.search(r"(?i)humid", context):
            return "PRH"
        return UnitAbbreviations.MAP.get(key, "?" + raw.strip())
    return None


def validate_units_and_address_types(
    wb: Workbook, discovery_df: Optional[pd.DataFrame], log: Optional[Callable[[str], None]] = None
) -> Dict[str, int]:
    """
    pointList / rescuedPoints, checked against the same BMS point in Discovery
    (controllerId + pointAddress = equipmentId + propertyId):
      * addressType must equal Discovery tisDisplayName -> corrected;
      * unit: bool / enumerate points are 'N'; number points take the Discovery
        unit (targetMeasureUnit, else sourceMeasureUnit) abbreviated with
        UnitAbbreviations ('percent' on a humidity point -> PRH). A different
        unit is corrected, and the unit segment at the end of dis follows;
      * dis unit segment != unit column (no Discovery unit) -> dis corrected.
    BMS unit not in the abbreviation table -> flagged only. Changed cells light green,
    note in ValidationNotes.
    """
    stats = {"address_type_fixed": 0, "unit_fixed": 0, "dis_unit_fixed": 0, "unit_flagged": 0, "no_bms_match": 0}
    if discovery_df is None or discovery_df.empty:
        return stats
    cols = {c.lower(): c for c in discovery_df.columns}
    e_c, p_c, t_c = cols.get("equipmentid"), cols.get("propertyid"), cols.get("tisdisplayname")
    tu_c, su_c = cols.get("targetmeasureunit"), cols.get("sourcemeasureunit")
    if not (e_c and p_c and t_c):
        return stats
    bms: Dict[Tuple[str, str], Tuple[str, str, str]] = {}
    for _, d in discovery_df.iterrows():
        key = (TagBuilder.safe_str(d[e_c]).lower(), TagBuilder.normalize_id(d[p_c]))
        if key[0] and key[1] and key not in bms:
            bms[key] = (TagBuilder.safe_str(d[t_c]).strip(),
                        TagBuilder.safe_str(d[tu_c]) if tu_c else "",
                        TagBuilder.safe_str(d[su_c]) if su_c else "")
    for sheet_name in (SheetNames.POINT_LIST, SheetNames.RESCUED_POINTS):
        sheet = BaseProcessor._find_sheet(wb, sheet_name)
        if not sheet:
            continue
        ws = wb[sheet]
        h = _headers(ws)
        dis_c = _col(h, PointListCols.DIS_ALTS)
        unit_c = _col(h, ["unit", "Unit", "units"])
        kind_c = _col(h, PointListCols.KIND_ALTS)
        at_c = _col(h, ["addressType", "AddressType", "address_type", "Address Type"])
        ctrl_c = _col(h, ["controllerId", "ControllerId", "controller_id"])
        addr_c = _col(h, ["pointAddress", "PointAddress", "point_address"])
        if not (ctrl_c and addr_c):
            continue
        notes_c = _notes_col(ws, h, PointListCols.VALIDATION_NOTES)
        for r in range(2, ws.max_row + 1):
            ctrl = TagBuilder.safe_str(ws.cell(row=r, column=ctrl_c).value).lower()
            addr = TagBuilder.normalize_id(ws.cell(row=r, column=addr_c).value)
            if not (ctrl and addr):
                continue
            d = bms.get((ctrl, addr))
            dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value) if dis_c else ""
            unit = TagBuilder.safe_str(ws.cell(row=r, column=unit_c).value).strip() if unit_c else ""
            if d is None:
                stats["no_bms_match"] += 1
            else:
                tis, tgt, src = d
                # addressType = the BMS point name
                if at_c and tis:
                    cur = TagBuilder.safe_str(ws.cell(row=r, column=at_c).value).strip()
                    if _norm_name(cur) != _norm_name(tis):
                        ws.cell(row=r, column=at_c, value=tis)
                        highlight_cell(ws, r, at_c, CHANGED_FILL)
                        _add_note(ws, r, notes_c, f"addressType '{cur}' -> '{tis}' (BMS point name)")
                        stats["address_type_fixed"] += 1
                # unit from the BMS
                if unit_c:
                    kind = TagBuilder.safe_str(ws.cell(row=r, column=kind_c).value).strip().lower() if kind_c else ""
                    if kind in ("bool", "enumerate"):
                        want: Optional[str] = "N"
                    else:
                        want = _bms_unit(tgt, src, f"{tis} {dis}")
                    if want and want.startswith("?"):
                        _add_note(ws, r, notes_c, f"BMS unit '{want[1:]}' not in the unit table — unit '{unit}' not verified")
                        stats["unit_flagged"] += 1
                    elif want and want.upper() != unit.upper():
                        ws.cell(row=r, column=unit_c, value=want)
                        highlight_cell(ws, r, unit_c, CHANGED_FILL)
                        used = tgt if (tgt or "").strip().lower() not in _NO_UNIT else src
                        why = kind if kind in ("bool", "enumerate") else f"BMS unit '{used}'"
                        _add_note(ws, r, notes_c, f"unit '{unit}' -> '{want}' ({why})")
                        stats["unit_fixed"] += 1
                        unit = want
            # unit segment at the end of dis follows the unit column
            if dis_c and unit and dis:
                parts = dis.split("-")
                if len(parts) >= 4 and parts[-1].upper() != unit.upper():
                    old = parts[-1]
                    parts[-1] = unit
                    ws.cell(row=r, column=dis_c, value="-".join(parts))
                    highlight_cell(ws, r, dis_c, CHANGED_FILL)
                    _add_note(ws, r, notes_c, f"dis unit '{old}' -> '{unit}' (matches unit column)")
                    stats["dis_unit_fixed"] += 1
    if log:
        log("  Units / addressType vs BMS: " + ", ".join(f"{k}={v}" for k, v in stats.items()))
    return stats


# ── Ref target rules ─────────────────────────────────────────────────────────
_AIR_HANDLER_RE = re.compile(r"(?<![A-Z])(AHU|RTU|MAU|DOAS|DOAU|ERV|HRV|HRU|AIR_?HANDL)", re.IGNORECASE)


def _is_air_handler(e: _Equip) -> bool:
    code = re.sub(r"(?:_\d+)+$", "", e.dis.strip())
    return bool(_AIR_HANDLER_RE.search(f"{code} {e.asset} {e.etype}"))


def _water_cats(e: _Equip) -> Set[str]:
    return TagBuilder.classify_water_system(e.dis, e.etype) | TagBuilder.classify_water_system(e.dis, e.asset)


_REF_RULES: Dict[str, Tuple[str, Callable[[_Equip], bool]]] = {
    "ahuref": ("an air handler (AHU/RTU/MAU/DOAS/ERV)", _is_air_handler),
    "hotwaterplantref": ("a hot water plant", lambda e: "hotWaterPlant" in _water_cats(e)),
    "chilledwaterplantref": ("a chilled water plant", lambda e: "chilledWaterPlant" in _water_cats(e)),
    "condenserwaterplantref": ("a condenser water plant", lambda e: "condenserWaterPlant" in _water_cats(e)),
    "hotloopref": ("a hot water loop", lambda e: "hotWaterLoop" in _water_cats(e)),
    "chilledloopref": ("a chilled water loop", lambda e: "chilledWaterLoop" in _water_cats(e)),
    "condenserloopref": ("a condenser water loop", lambda e: "condenserWaterLoop" in _water_cats(e)),
}


def flag_wrong_ref_targets(wb: Workbook, log: Optional[Callable[[str], None]] = None) -> int:
    """
    Flags (orange fullTagset + 'WRONG REF' ReviewNotes note) every
    equipList / rescuedEquip row with an ahuRef / plant Ref / loop Ref tag
    whose id does not exist or is not that kind of equipment (e.g. ahuRef:107
    where 107 is VAV_01). The correct parent is never guessed — confirm it
    from the BMS/drawings.
    """
    equips = _load_equipment(wb)
    if not equips:
        return 0
    flagged = 0
    for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
        sheet = BaseProcessor._find_sheet(wb, sheet_name)
        if not sheet:
            continue
        ws = wb[sheet]
        h = _headers(ws)
        id_c = _col(h, ["id", "Id", "ID"])
        fts_c = _col(h, _FTS_ALTS)
        if not id_c or not fts_c:
            continue
        notes_c = _notes_col(ws, h, EquipListCols.REVIEW_NOTES)
        for r in range(2, ws.max_row + 1):
            own_id = TagBuilder.normalize_id(ws.cell(row=r, column=id_c).value)
            problems: List[str] = []
            for t in TagBuilder.split_tags(TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value)):
                if ":" not in t:
                    continue
                key, val = t.split(":", 1)
                rule = _REF_RULES.get(key.strip().lower())
                ref_id = TagBuilder.normalize_id(val.strip().strip('"').lstrip("@"))
                if not rule or not ref_id:
                    continue
                kind, ok = rule
                target = equips.get(ref_id)
                if target is None:
                    problems.append(f"{t.strip()} points to id {ref_id}, which is not in equipList / rescuedEquip")
                elif ref_id == own_id:
                    problems.append(f"{t.strip()} points to this equipment itself")
                elif not ok(target):
                    problems.append(f"{t.strip()} points to {target.label()}, which is not {kind}")
            if problems:
                note = (
                    f"{WRONG_REF_FLAG}: " + "; ".join(problems)
                    + " — set the id of the equipment that really serves this unit (confirm from BMS/drawings, "
                    "do not assume an id); equipList ids may have been renumbered"
                )
                _add_note(ws, r, notes_c, note)
                highlight_cell(ws, r, fts_c, ORANGE_FILL)
                flagged += 1
    if log and flagged:
        log(f"  Ref target check: {flagged} equipment row(s) flagged '{WRONG_REF_FLAG}' (orange fullTagset).")
    return flagged
