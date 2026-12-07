"""
new_equip_namer.py — Single shared resolver for the canonical name assigned
to equipment discovered in Discovery CSV but missing an EquipList entry.

Both UnmappedProcessor (rescuedPoints' 'dis') and EquipListProcessor
(rescuedEquip's 'dis'/'ReviewNotes') previously computed this name
independently, each with its own sequence counter — for the same physical
equipment they were not guaranteed to agree on the assigned '<ABBREV>_<NN>'
number. Sharing one NewEquipNamer instance across both processors (wired up
in processing_service.py) makes the first resolve() call for a given
equipment decide the name, and every later call for that same equipment
(from either processor) return the identical cached result.
"""
from __future__ import annotations

import re
from typing import Dict, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import Workbook

from config import EquipListCols, FlatNameConvention
from processors.base_processor import BaseProcessor
from utils.tag_builder import TagBuilder


def get_equip_abbreviations(equip_master_df: pd.DataFrame) -> List[str]:
    """Return the 'BB Equip Abbreviation' values from Equipment Master."""
    if equip_master_df is None or equip_master_df.empty:
        return []
    col = BaseProcessor._find_col(equip_master_df, FlatNameConvention.EQUIP_TYPE_ALTS)
    if not col:
        return []
    raw = [
        TagBuilder.safe_str(v)
        for v in equip_master_df[col]
        if TagBuilder.safe_str(v)
    ]
    return TagBuilder.expand_equip_abbreviations(raw)


def get_existing_equip_dis_set(wb: Workbook, equip_sheet_name: str) -> Set[str]:
    """Lower-cased set of EquipList 'dis' values, used to seed name counters."""
    if not equip_sheet_name or equip_sheet_name not in wb.sheetnames:
        return set()
    df = BaseProcessor._ws_to_df(wb[equip_sheet_name])
    if df.empty:
        return set()
    dis_col = BaseProcessor._find_col(df, EquipListCols.EQUIP_ALTS)
    if not dis_col:
        return set()
    return {
        TagBuilder.safe_str(v).lower()
        for v in df[dis_col]
        if TagBuilder.safe_str(v)
    }


class NewEquipNamer:
    """
    Resolves a clean ``<ABBREV>_<NN>`` canonical name (or the raw Discovery
    equipmentName as a fallback, with a correction note) for equipment with
    no existing EquipList entry. Cached per equipment key so repeated calls
    for the same physical equipment — from either processor — agree.

    The ``<NN>`` suffix is taken from the equipment's OWN BMS/Discovery
    ``equipmentName`` number when one is present (e.g. ``'Boiler-02'`` ->
    ``BOILER_02``), so the generated name's numbering matches what's already
    labelled in the BMS — rather than an arbitrary sequence based on
    processing order, which could disagree with the BMS numbering (e.g. two
    equipment named 'Boiler-01'/'Boiler-02' getting assigned reversed
    '_01'/'_02' suffixes purely because of CSV row order).
    """

    # Matches a trailing "<word(s)><sep?><number>" with NO text after the
    # number — separator (space/underscore/hyphen) is OPTIONAL since BMS
    # names often glue the instance number directly onto the abbreviation
    # (e.g. 'CHWP2', 'VAV3') as well as separated ('Boiler-02', 'Pump 3').
    # Deliberately does NOT match names with trailing descriptive text
    # (e.g. 'VAV 2-18 City Manager / Ryan Office'), since that number is a
    # zone/box code, not the equipment's own BMS index. Safety against a
    # false split (e.g. an unrelated word that happens to end in digits) is
    # provided by the prefix-vs-abbreviation check in
    # ``_extract_bms_number``, not by this regex alone.
    _TRAILING_NUM_RE = re.compile(r"^\s*(.+?)[\s_-]*0*(\d+)\s*$")

    # BB codes representing a site-wide singleton system (one Chilled/
    # Condenser Water Plant, one Primary loop per side — a project only
    # ever has one of each, unlike multi-instance equipment such as pumps
    # or chillers) — these never get a '_NN' sequence suffix, just the bare
    # code. Compared via TagBuilder._normalize_for_match (strip non-alnum,
    # lowercase) so this matches regardless of the code's own underscores.
    # Project BBAI reference: primary loops are unnumbered (HOT_W, CHILLED_W, COOL_W).
    _NO_NUMBERING_CODES: Set[str] = {
        "chilledwaterplant", "hotwaterplant", "coolwaterplant",
        "chilledw", "hotw", "coolw",
    }

    # Trane controller model tokens that often END an equipment name (e.g.
    # 'HW Circulator Pump New Wing UC400', 'EF-4 Wing C EFs Symbio 500') —
    # their digits are a product model, never the equipment's instance number.
    _CONTROLLER_MODEL_SUFFIX_RE = re.compile(
        r"(?:(?<![a-z])(?:uc|sc|mp|pm)\s*\d{3,4}|symbio\s*\d{3,4}|tracer\s*\w*\s*\d{3,4})\s*-?\s*$",
        re.IGNORECASE,
    )


    # Known site-specific equipment-name -> BB code overrides, checked
    # BEFORE the generic PumpBank/LoadValve exclusion and token-overlap
    # matching. These are confirmed real equipment (not generic sub-
    # components) that share a type (PumpBank/LoadValve) with OTHER,
    # genuinely-unnamed equipment of the same type (e.g. 'HWS Pump Bank',
    # 'HW Valves - VAV 1-58' must still stay unmatched) — so rather than
    # loosening the general exclusion (risking reopening those earlier
    # false positives), these specific names are matched explicitly. The
    # optional capture group supplies the instance number directly when it
    # isn't in the usual TRAILING position (e.g. 'AHU-1 ... Valve' has its
    # number at the START, which ``_extract_bms_number`` can't see).
    _KNOWN_EQUIP_NAME_OVERRIDES: List[Tuple[re.Pattern, str]] = [
        (re.compile(r"^primary\s+chw\s+pump\s+bank$", re.IGNORECASE), "TANK_COOL_W"),
        (re.compile(r"^hot\s+water\s+pump\s+bank$", re.IGNORECASE), "TANK_HOT_W"),
        (re.compile(r"^ahu-?(\d+)\s+chilled\s+water\s+valve$", re.IGNORECASE), "BYPASS_VLV"),
        # Radiant floor heating — previously mismatched to a generic 'TANK'
        # code (shares no real equipment-type signal with an actual tank),
        # regardless of whatever PumpBank/HeatPumpBank-style type it carries.
        (re.compile(r"^in[\s-]?floor\s+heat\s+pump\s+bank(?:\s*\d+)?$", re.IGNORECASE), "SLAB"),
        # Transfer fan — moves air between spaces (not outdoor discharge),
        # mapped to the project's 'OUTFAN' BB code per user confirmation.
        (re.compile(r"^transfer\s+fan(?:\s*\d+)?$", re.IGNORECASE), "OUTFAN"),
    ]

    # Forced ``asset_type``/``equipment_type`` label for specific resolved BB
    # codes above, when Discovery's own raw equipmentType is wrong/generic
    # for that equipment (e.g. 'UH' equipment was resolving to asset_type
    # 'FCU'). Applied by the caller (equiplist_processor.py/
    # equip_sync_processor.py) AFTER the code itself is resolved — this dict
    # is keyed by bare BB code (no '_NN' suffix).
    _KNOWN_EQUIP_CODE_ASSET_TYPES: Dict[str, str] = {
        "SLAB": "SlabHeater",
        "OUTFAN": "OutFan",
        "AIR_HEAT": "UnitHeater",
        # Pump banks (Discovery 'PumpBank') -> asset type 'Tank'.
        "TANK_HOT_W": "Tank",
        "TANK_COOL_W": "Tank",
        # Water loops / pumps per the project BBAI reference rows.
        "HOT_W": "HHWS", "HOT_W_SEC": "HHWS", "HOT_W_TER": "HHWS",
        "CHILLED_W": "CHWS", "CHILLED_W_SEC": "CHWS", "CHILLED_W_TER": "CHWS",
        # Condenser water system = CDWS in flat_Name_Convention 'assetType'.
        "COOL_W": "CDWS", "COOL_W_SEC": "CDWS", "COOL_W_TER": "CDWS",
        "CONDITIONED_W": "CNWS", "CONDITIONED_W_SEC": "CNWS",
        "HOT_W_P": "Pump", "CHILLED_W_P": "Pump", "COOL_W_P": "Pump",
        "HOT_W_SEC_P": "Pump", "CHILLED_W_SEC_P": "Pump", "COOL_W_SEC_P": "Pump",
        # Return fans: Discovery types them a generic 'FAN'; project EquipList
        # rows use asset_type 'ReturnFans' / equipment_type 'RET'.
        "RET_FAN": "ReturnFans",
    }
    # Codes whose equipment_type differs from the asset_type above. Without an
    # entry here, both columns get the asset_type value.
    _KNOWN_EQUIP_CODE_EQUIPMENT_TYPES: Dict[str, str] = {
        "RET_FAN": "RET",
    }

    @classmethod
    def asset_type_override_for_code(cls, code: str) -> str:
        """Forced asset_type/equipment_type label for a resolved BB code, or '' when none."""
        return cls._KNOWN_EQUIP_CODE_ASSET_TYPES.get((code or "").strip().upper(), "")

    @classmethod
    def equipment_type_override_for_code(cls, code: str) -> str:
        """Forced equipment_type (when it differs from the asset_type override), or ''."""
        return cls._KNOWN_EQUIP_CODE_EQUIPMENT_TYPES.get((code or "").strip().upper(), "")

    # Fan instance number stated right after its role, e.g. 'RF-21',
    # 'UC400-4 RF-21 Cafeteria', 'RF-17Rms', 'Return Fan 2'. The controller
    # prefix ('UC400-4') is never read as the fan number.
    _FAN_NUMBER_RE = re.compile(
        r"(?:(?<![a-z])(?:rf|ef|sf)|(?:return|exhaust|supply)\s+fan)\s*[-_#]?\s*0*(\d+)",
        re.IGNORECASE,
    )

    def link_duplicate_fan_objects(
        self,
        discovery_objects: List[Tuple[str, str, str]],
        equip_rows: List[Tuple[str, str, str]],
    ) -> Dict[str, Tuple[str, str, str, str]]:
        """
        Some BMS exports expose one physical fan as TWO Discovery objects,
        e.g. 'RF-25 Gym HV-2' and 'UC400-5 RF-25 GYMNASIUM HV-2'. When
        EquipList already has that fan (e.g. RET_FAN_25, systemTag
        'RF-25 Gym HV-2'), the second object is not a new equipment: it is
        given the existing row's name, so its points are named for that row
        and EquipListProcessor attaches them to it instead of rescuing a
        duplicate equipment.

        *discovery_objects*: ``(equipmentId, equipmentType, equipmentName)``.
        *equip_rows*: EquipList ``(id, dis, fullTagset)``.

        A link is made only when nothing is ambiguous: the fan's role and
        number appear on exactly one EquipList row, exactly two Discovery
        objects carry that role and number, and one of them is the row's
        own object (its name equals the row's systemTag). Returns
        ``{second_object_id.lower(): (row_id, row_dis, second_name, own_name)}``.
        """
        fan_codes = {
            code.upper()
            for _, codes in TagBuilder._FAN_ROLE_TOKENS.values()
            for code in codes
        }
        rows_by_key: Dict[Tuple[str, int], List[Tuple[str, str, str]]] = {}
        for row_id, dis, tags in equip_rows:
            m = re.match(r"^([A-Za-z_]+?)_(\d+)$", (dis or "").strip())
            if not m or m.group(1).upper() not in fan_codes:
                continue
            st = re.search(r"systemTag:([^,]+)", tags or "", re.IGNORECASE)
            rows_by_key.setdefault((m.group(1).upper(), int(m.group(2))), []).append(
                (str(row_id), dis.strip(), st.group(1).strip() if st else "")
            )

        objs_by_key: Dict[Tuple[str, int], List[Tuple[str, str]]] = {}
        seen: Set[str] = set()
        for eid, etype, name in discovery_objects:
            eid_l = (eid or "").strip().lower()
            if not eid_l or eid_l in seen:
                continue
            seen.add(eid_l)
            if TagBuilder._normalize_for_match(etype) not in TagBuilder._GENERIC_FAN_TYPES:
                continue
            code = TagBuilder._fan_role_code(name, self._abbreviations)
            num = self._FAN_NUMBER_RE.search(name or "")
            if not code or not num:
                continue
            objs_by_key.setdefault((code.upper(), int(num.group(1))), []).append((eid_l, name.strip()))

        links: Dict[str, Tuple[str, str, str, str]] = {}
        for key, objs in objs_by_key.items():
            rows = rows_by_key.get(key, [])
            if len(rows) != 1 or len(objs) != 2:
                continue
            row_id, row_dis, system_tag = rows[0]
            own = [o for o in objs if system_tag and o[1].lower() == system_tag.lower()]
            if len(own) != 1:
                continue
            for eid_l, name in objs:
                if eid_l == own[0][0]:
                    continue
                self.set_fixed_name(eid_l, row_dis)
                links[eid_l] = (row_id, row_dis, name, own[0][1])
        self._linked_duplicates.update(links)
        return links

    def _preview_code_number(self, equipment_id: str, equipment_type: str, raw_name: str) -> Tuple[str, Optional[int]]:
        """BB code + own BMS number a Discovery object WOULD be named with (no number is assigned)."""
        code, num = self._match_known_equip_name_override(raw_name, equipment_type)
        if code:
            return code.upper(), num
        inferred = self.inferred_pump(equipment_id)
        if inferred and inferred.code:
            return inferred.code.upper(), inferred.number
        code = TagBuilder.match_equip_abbreviation(equipment_type, self._abbreviations, raw_name)
        if not code:
            return "", None
        return code.upper(), self._extract_bms_number(raw_name, code)

    def link_replacement_objects(
        self,
        discovery_objects: List[Tuple[str, str, str]],
        equip_rows: List[Tuple[str, str, str]],
        controllers_by_equip: Dict[str, Set[str]],
    ) -> Dict[str, Tuple[str, str, str, str]]:
        """
        An EquipList row whose PointList controllers are ALL gone from the
        Discovery CSV (equipment re-exported under new Discovery objects,
        e.g. 'Boiler 1' -> 'UC600-5 Boiler-1') is taken over by the one new,
        not-yet-mapped Discovery object with the same BB code and number:
        it keeps the row's name, its points go to that row, and the row gets
        the new controllerId — instead of a second 'BOILER_05' being rescued.

        Unnumbered (either side): linked only when the code is unique among
        both the orphaned rows and the candidate objects. Ambiguous -> no link.
        *controllers_by_equip*: ``{EquipList id: {controllerId}}`` from PointList.
        Returns ``{object id: (row_id, row_dis, object_name, old_controllers)}``.
        """
        disc_ids = {(e or "").strip().lower() for e, _, _ in discovery_objects if e}
        covered = {c for ctrls in controllers_by_equip.values() for c in ctrls}
        orphan: Dict[Tuple[str, Optional[int]], List[Tuple[str, str, str]]] = {}
        orphan_codes: Dict[str, int] = {}
        for row_id, dis, _tags in equip_rows:
            ctrls = controllers_by_equip.get(str(row_id), set())
            if not ctrls or ctrls & disc_ids:
                continue
            m = re.match(r"^([A-Za-z][A-Za-z_]*?)(?:_(\d+))?$", (dis or "").strip())
            if not m:
                continue
            code = m.group(1).upper()
            num = int(m.group(2)) if m.group(2) else None
            orphan.setdefault((code, num), []).append((str(row_id), dis.strip(), ", ".join(sorted(ctrls))))
            orphan_codes[code] = orphan_codes.get(code, 0) + 1
        if not orphan:
            return {}

        cands: Dict[Tuple[str, Optional[int]], List[Tuple[str, str]]] = {}
        cand_codes: Dict[str, int] = {}
        seen: Set[str] = set()
        for eid, etype, name in discovery_objects:
            eid_l = (eid or "").strip().lower()
            if not eid_l or eid_l in seen or eid_l in covered or eid_l in self._linked_duplicates:
                continue
            seen.add(eid_l)
            code, num = self._preview_code_number(eid_l, etype, name)
            if not code:
                continue
            cands.setdefault((code, num), []).append((eid_l, name.strip()))
            cand_codes[code] = cand_codes.get(code, 0) + 1

        links: Dict[str, Tuple[str, str, str, str]] = {}
        for (code, num), objs in cands.items():
            if len(objs) != 1:
                continue
            rows = orphan.get((code, num), [])
            if not rows and (num is None or (code, None) in orphan):
                # unnumbered on one side: only when the code is unique on both
                if orphan_codes.get(code) == 1 and cand_codes.get(code) == 1:
                    rows = next(v for (c, _n), v in orphan.items() if c == code)
            if len(rows) != 1:
                continue
            row_id, row_dis, old = rows[0]
            if any(link[0] == row_id for link in links.values()):
                continue
            eid_l, name = objs[0]
            self.set_fixed_name(eid_l, row_dis)
            links[eid_l] = (row_id, row_dis, name, old)
        self._replacements.update(links)
        return links

    def link_controller_views(
        self, discovery_df: "pd.DataFrame", controllers_by_equip: Dict[str, Set[str]]
    ) -> Dict[str, Tuple[str, str, str, str]]:
        """
        A Discovery object with no parent whose points are mostly the SAME
        BACnet points (sourceKey) as points of one equipment tree (e.g.
        'UC600-5 Boiler Control': 6 of its 7 points repeat points of
        'UC600-5 Heating Plant' / its boilers / pump bank) is a controller
        view of that equipment, not equipment of its own (no 'BOILER_03'):
        its points go to the row the tree's top object is linked to.
        Only when that top object is linked to an existing EquipList row.
        Returns ``{object id: (row_id, row_dis, object_name, top_object_name)}``.
        """
        if discovery_df is None or discovery_df.empty:
            return {}
        cols = discovery_df.columns
        if not all(c in cols for c in ("equipmentId", "equipmentName", "sourceKey")):
            return {}
        parent_col = "equipmentParentId" if "equipmentParentId" in cols else None
        info: Dict[str, Tuple[str, str]] = {}
        types: Dict[str, str] = {}
        keys_of: Dict[str, Set[str]] = {}
        objs_of_key: Dict[str, Set[str]] = {}
        type_col = "equipmentType" if "equipmentType" in cols else None
        for _, r in discovery_df.iterrows():
            eid = TagBuilder.safe_str(r["equipmentId"]).lower()
            if not eid:
                continue
            info.setdefault(eid, (TagBuilder.safe_str(r["equipmentName"]),
                                  TagBuilder.safe_str(r[parent_col]).lower() if parent_col else ""))
            if type_col:
                types.setdefault(eid, TagBuilder.safe_str(r[type_col]))
            sk = TagBuilder.safe_str(r["sourceKey"])
            if sk:
                keys_of.setdefault(eid, set()).add(sk)
                objs_of_key.setdefault(sk, set()).add(eid)

        linked: Dict[str, Tuple[str, str]] = {
            eid: (link[0], link[1])
            for eid, link in list(self._replacements.items()) + list(self._linked_duplicates.items())
        }

        covered = {c for ctrls in controllers_by_equip.values() for c in ctrls}

        def is_equipment(eid: str) -> bool:
            """A Discovery object that is (or will be rescued as) BB-coded equipment."""
            if eid in linked:
                return True
            name, _parent = info.get(eid, ("", ""))
            return bool(name) and bool(self._preview_code_number(eid, types.get(eid, ""), name)[0])

        def top(eid: str) -> str:
            """
            Equipment the points of *eid* belong to at the top of its parent
            chain: the highest object linked to an EquipList row, else the
            highest BB-coded object (rescued as new equipment); '' when none.
            """
            best_linked = eid if eid in linked else ""
            best_new = eid if is_equipment(eid) else ""
            hops = 0
            while info.get(eid, ("", ""))[1] in info and hops < 5:
                eid, hops = info[eid][1], hops + 1
                if eid in linked:
                    best_linked = eid
                elif is_equipment(eid):
                    best_new = eid
            return best_linked or best_new

        target_of_top = linked

        links: Dict[str, Tuple[str, str, str, str]] = {}
        for eid, (name, parent) in info.items():
            if parent or eid in covered or eid in self._replacements or eid in self._linked_duplicates:
                continue
            # BACnet points shared site-wide (e.g. 'CommunicationStatus') say nothing.
            keys = {k for k in keys_of.get(eid, set()) if len(objs_of_key.get(k, ())) <= self._CONTROLLER_VIEW_MAX_SHARE}
            if len(keys) < 2:
                continue
            tops: Dict[str, int] = {}
            for k in keys:
                for t in {top(o) for o in objs_of_key[k] if o != eid} - {""}:
                    tops[t] = tops.get(t, 0) + 1
            if not tops:
                continue
            best, hits = max(tops.items(), key=lambda kv: kv[1])
            if hits * 2 <= len(keys) or best == eid:
                continue
            detail = f"{info[best][0]} ({hits} of {len(keys)} points shared)"
            if best in target_of_top:
                row_id, row_dis = target_of_top[best]
                self.set_fixed_name(eid, row_dis)
                links[eid] = (row_id, row_dis, name, detail)
            else:
                # The equipment is new (rescued this run): same name as it,
                # points attached to its rescuedEquip row once that has an id.
                self.set_alias(eid, best, types.get(best, ""), info[best][0])
                self._view_aliases[eid] = (best, name, detail)
        self._replacements.update(links)
        self._controller_views.update(links)
        return links

    def view_alias(self, equipment_id: str) -> Optional[Tuple[str, str, str]]:
        """``(target Discovery id, view name, detail)`` when *equipment_id* is a controller view of NEW equipment."""
        return self._view_aliases.get((equipment_id or "").lower())

    # A sourceKey on more Discovery objects than this is a site-wide generic
    # point (e.g. 'CommunicationStatus' on every controller), not evidence.
    _CONTROLLER_VIEW_MAX_SHARE = 5

    def replacement_for(self, equipment_id: str) -> Optional[Tuple[str, str, str, str]]:
        """Link of a Discovery object to an existing EquipList row (replacement or controller view)."""
        return self._replacements.get((equipment_id or "").lower())

    def replacement_links(self) -> Dict[str, Tuple[str, str, str, str]]:
        """Re-exported objects only: ``{object id: (row_id, row_dis, object_name, old controller ids)}``."""
        return {k: v for k, v in self._replacements.items() if k not in self._controller_views}

    def replaced_rows(self) -> Dict[str, List[Tuple[str, str, str, bool]]]:
        """``{EquipList row id: [(object id, object name, detail, is_controller_view), …]}``."""
        out: Dict[str, List[Tuple[str, str, str, bool]]] = {}
        for eid, (row_id, _dis, name, detail) in self._replacements.items():
            out.setdefault(row_id, []).append((eid, name, detail, eid in self._controller_views))
        return out

    def linked_duplicate(self, equipment_id: str) -> Optional[Tuple[str, str, str, str]]:
        """``(row_id, row_dis, this_name, own_name)`` when *equipment_id* was linked to an existing row."""
        return self._linked_duplicates.get((equipment_id or "").lower())

    # Known equipmentType -> BB code overrides, matched BEFORE the name-regex
    # table above. Unlike the name table (arbitrary/project-specific raw
    # names, e.g. 'Primary CHW Pump Bank'), 'ElectricMeter' is a generic,
    # interchangeable equipment TYPE shared by every meter on a site (e.g.
    # raw name 'CH2_Monitor400') — any equipment of this type resolves to
    # 'ELEC_METER_<NN>' regardless of its raw display name.
    # 'CP' is normally too overloaded to auto-expand generically (Condensate
    # Pump/Control Point/Chiller Plant — see the token-matcher's own
    # deliberate omission of a 'cp' HVAC-abbreviation entry), but this
    # project's real Discovery data confirmed (reported twice) 'CP' always
    # means Central/Chiller Plant here, and the generic Equipment Master has
    # no distinct plant-level code (only 'CHILLED_W'), which was colliding
    # 'Central Plant' and 'CHW Distribution Loop' into the same CHILLED_W_NN
    # numbering sequence. This override gives 'CP' its own distinct code so
    # it no longer shares a bucket with genuine 'CHILLED_W' equipment (e.g.
    # the Distribution Loop, which still correctly resolves to CHILLED_W via
    # the generic token matcher, unaffected by this change).
    _KNOWN_EQUIP_TYPE_OVERRIDES: Dict[str, str] = {
        "electricmeter": "ELEC_METER",
        "cp": "CHILLED_WATER_PLANT",
        # Project-specific: here 'CWS' names the chilled water system/loop
        # itself (same physical loop as a 'DL'-typed Distribution Loop
        # equipment), NOT the generic "condenser water system" meaning
        # TagBuilder._HVAC_ABBREV_EXPANSIONS["cws"] uses elsewhere for
        # fuzzy pump-name matching (that dict entry is untouched — this
        # override only fires for an exact equipmentType match, checked
        # before any generic matching runs). See
        # EquipListProcessor._merge_dl_cws_chilled_w_duplicates for the
        # accompanying merge of a DL+CWS pair into one equipment row.
        "cws": "CHILLED_W",
        # Project-specific: equipmentType 'HP' (Heat Pump) is really this
        # site's hot-water-loop equipment, not a generic Equipment Master
        # 'HP' code — any equipment typed 'HP' resolves to 'HOT_W_<NN>'.
        "hp": "HOT_W",
        # Unit Heater — was resolving via the generic matcher to 'FCU'
        # (shares no real equipment-type signal with a true unit heater).
        "uh": "AIR_HEAT",
    }

    @classmethod
    def _match_known_equip_name_override(
        cls, raw_name: str, equipment_type: str = ""
    ) -> Tuple[str, Optional[int]]:
        """Returns ``(code, explicit_number_or_None)`` — ('', None) when no override matches."""
        type_norm = TagBuilder._normalize_for_match(equipment_type)
        if type_norm in cls._KNOWN_EQUIP_TYPE_OVERRIDES:
            return cls._KNOWN_EQUIP_TYPE_OVERRIDES[type_norm], None
        name = (raw_name or "").strip()
        for pattern, code in cls._KNOWN_EQUIP_NAME_OVERRIDES:
            m = pattern.match(name)
            if m:
                num = int(m.group(1)) if m.groups() else None
                return code, num
        return "", None

    def __init__(self, abbreviations: List[str], existing_equip_dis: Set[str]) -> None:
        self._abbreviations = abbreviations
        self._existing_equip_dis = existing_equip_dis
        self._used_numbers: Dict[str, Set[int]] = {}
        # Numbers a NOT-YET-PROCESSED equipment's own raw name already
        # indicates it needs (populated via ``preseed_bms_numbers``) — kept
        # out of reach of fallback/sequential numbering so processing ORDER
        # can never cause a later equipment to lose its own real BMS number
        # to an earlier, unrelated equipment's arbitrary next-available pick.
        self._reserved_numbers: Dict[str, Set[int]] = {}
        self._cache: Dict[str, Tuple[str, str]] = {}
        # Generic Discovery pumps / pump banks mapped to BBAI waterside codes
        # (see utils.pump_side_inference) — {equipmentId.lower(): PumpInference}.
        self._inferred_pumps: Dict[str, "PumpInference"] = {}
        # Point-group objects tied to another equipment (see
        # utils.point_group_planner): fixed existing name / alias to another id.
        self._fixed_names: Dict[str, str] = {}
        self._aliases: Dict[str, Tuple[str, str, str]] = {}
        # Second Discovery object of an equipment already in EquipList (see
        # ``link_duplicate_fan_objects``) — {equipmentId.lower(): link}.
        self._linked_duplicates: Dict[str, Tuple[str, str, str, str]] = {}
        # Discovery objects taking over an existing EquipList row whose own
        # Discovery object is gone, or controller views of such equipment —
        # {equipmentId.lower(): (row_id, row_dis, object_name, detail)}.
        self._replacements: Dict[str, Tuple[str, str, str, str]] = {}
        self._controller_views: Dict[str, Tuple[str, str, str, str]] = {}
        # Controller views of NEW equipment: {view id: (target id, view name, detail)}
        self._view_aliases: Dict[str, Tuple[str, str, str]] = {}

    def set_inferred_pump_mapping(self, mapping: Dict[str, "PumpInference"]) -> None:
        """Register pump/pump-bank inferences; their own numbers are reserved up front."""
        self._inferred_pumps = {k.lower(): v for k, v in (mapping or {}).items()}
        for inf in self._inferred_pumps.values():
            if inf.code and inf.number is not None:
                self._reserved_numbers.setdefault(inf.code, set()).add(inf.number)

    @property
    def abbreviations(self) -> List[str]:
        return self._abbreviations

    def assigned_names(self) -> Set[str]:
        """Lower-cased names already handed out by ``resolve()`` (e.g. to rescuedPoints)."""
        return {name.lower() for name, _ in self._cache.values() if name}

    def register_existing_dis(self, names) -> None:
        """
        Mark names added to EquipList after this namer was created (e.g.
        dummy waterside systems like 'HOT_W_01') as taken, so later
        numbering never hands out the same '<CODE>_<NN>' again.
        """
        for raw in names or ():
            name = (raw or "").strip().lower()
            if not name or name in self._existing_equip_dis:
                continue
            self._existing_equip_dis.add(name)
            for abbrev, used in self._used_numbers.items():
                m = re.match(rf"^{re.escape(abbrev)}_(\d+)$", name, re.IGNORECASE)
                if m:
                    used.add(int(m.group(1)))

    def inferred_pump(self, equipment_id: str) -> Optional["PumpInference"]:
        """The registered pump/pump-bank inference for a Discovery equipmentId, if any."""
        return self._inferred_pumps.get((equipment_id or "").lower())

    def preseed_bms_numbers(self, candidates: List[Tuple[str, str]]) -> None:
        """
        Pre-scan ``(equipment_type, raw_name)`` pairs (e.g. every unique
        Discovery CSV equipment) to find every number an equipment's OWN
        name already claims, before any ``resolve()`` call has run. Without
        this, fallback/sequential numbering for an EARLIER-processed
        equipment with no extractable number could greedily take a slot
        that a LATER-processed equipment's own name rightfully needs (e.g.
        'Primary CHWP 1'/'Primary CHWP2' losing '_01'/'_02' to unrelated
        pumps processed first) purely due to iteration order.
        """
        for equipment_type, raw_name in candidates:
            override_abbrev, override_num = self._match_known_equip_name_override(raw_name, equipment_type)
            if override_abbrev:
                if override_num is not None:
                    self._reserved_numbers.setdefault(override_abbrev, set()).add(override_num)
                continue
            abbrev = TagBuilder.match_equip_abbreviation(equipment_type, self._abbreviations, raw_name)
            if not abbrev:
                continue
            bms_num = self._extract_bms_number(raw_name, abbrev)
            if bms_num is not None:
                self._reserved_numbers.setdefault(abbrev, set()).add(bms_num)

    @classmethod
    def _extract_bms_number(cls, raw_name: str, abbrev: str) -> Optional[int]:
        """
        Return the equipment's own trailing BMS number (e.g. 2 from
        'Boiler-02') only when the text BEFORE that number is recognizably
        the SAME abbreviation already matched — either an exact normalized
        match ('Boiler' == 'BOILER'), or a known HVAC-shorthand expansion of
        it (e.g. 'Primary CHWP' vs. 'CHILLED_W_P', via the same
        token-overlap used to pick the abbreviation in the first place).
        By this point ``match_equip_abbreviation`` has already confirmed
        this equipment IS that type — this only decides whether its own
        trailing number is a usable BMS instance number, never guessed from
        unrelated/descriptive names.
        """
        if not raw_name or cls._CONTROLLER_MODEL_SUFFIX_RE.search(raw_name):
            return None
        m = cls._TRAILING_NUM_RE.match(raw_name)
        if not m:
            return None
        prefix = m.group(1)
        if TagBuilder._normalize_for_match(prefix) != TagBuilder._normalize_for_match(abbrev):
            abbrev_tokens = TagBuilder._expand_bb_code_tokens(abbrev)
            prefix_tokens = TagBuilder._expand_candidate_tokens(prefix)
            if not abbrev_tokens or not abbrev_tokens.issubset(prefix_tokens):
                return None
        try:
            return int(m.group(2))
        except ValueError:
            return None

    def set_fixed_name(self, equipment_id: str, name: str) -> None:
        """Always resolve *equipment_id* to the existing equip *name* (no new number)."""
        if equipment_id and name:
            self._fixed_names[equipment_id.lower()] = name

    def set_alias(self, equipment_id: str, target_id: str, target_type: str, target_name: str) -> None:
        """
        Resolve *equipment_id* exactly like *target_id* (e.g. two Discovery
        point-group objects for the same physical pump share one name).
        """
        if equipment_id and target_id and equipment_id.lower() != target_id.lower():
            self._aliases[equipment_id.lower()] = (target_id, target_type, target_name)

    def resolve(self, equipment_id: str, equipment_type: str, raw_name: str) -> Tuple[str, str]:
        """Returns ``(name, correction_note)`` — note is '' when a clean abbreviation matched."""
        cache_key = (equipment_id or raw_name).lower()
        if cache_key in self._fixed_names:
            return self._fixed_names[cache_key], ""
        if cache_key in self._aliases:
            return self.resolve(*self._aliases[cache_key])
        if cache_key in self._cache:
            return self._cache[cache_key]

        override_abbrev, override_num = self._match_known_equip_name_override(raw_name, equipment_type)
        if override_abbrev:
            result = self._assign_number(override_abbrev, raw_name, explicit_number=override_num)
            self._cache[cache_key] = result
            return result

        # Generic waterside pump / pump bank with an inferred water side
        # (e.g. 'CRK-1 Pump-1' -> HOT_W_P_01, 'CRK-1 Pump Bank 1-2' -> HOT_W_01).
        inferred = self.inferred_pump(equipment_id)
        if inferred and inferred.code:
            result = self._assign_number(inferred.code, raw_name, explicit_number=inferred.number)
            self._cache[cache_key] = result
            return result

        abbrev = TagBuilder.match_equip_abbreviation(equipment_type, self._abbreviations, raw_name)
        if not abbrev:
            note = (
                f"No BB Equip Abbreviation match found for equipment type "
                f"'{equipment_type or '(blank)'}' — used raw Discovery equipmentName."
            )
            if inferred and inferred.note:
                note += f" {inferred.note[0].upper()}{inferred.note[1:]}."
            result = (raw_name, note)
            self._cache[cache_key] = result
            return result

        result = self._assign_number(abbrev, raw_name)
        self._cache[cache_key] = result
        return result

    def resolve_known_abbrev(
        self, equipment_id: str, abbrev: str, raw_name: str, explicit_number: Optional[int] = None
    ) -> Tuple[str, str]:
        """
        Like ``resolve()``, but for callers that already determined the
        exact correct abbreviation themselves (e.g. via a bespoke matcher)
        — skips ``match_equip_abbreviation`` entirely, avoiding false
        substring-containment collisions between abbreviations that share a
        common root (e.g. 'COOL_W_P' vs. 'COOL_W_PLANT').
        """
        cache_key = (equipment_id or raw_name).lower()
        if cache_key in self._cache:
            return self._cache[cache_key]
        result = self._assign_number(abbrev, raw_name, explicit_number=explicit_number)
        self._cache[cache_key] = result
        return result

    def _assign_number(
        self, abbrev: str, raw_name: str, explicit_number: Optional[int] = None
    ) -> Tuple[str, str]:
        """
        Shared numbering logic for ``resolve()``/``resolve_known_abbrev()``.
        ``explicit_number``, when given (e.g. from a known-equip-name override
        whose number is embedded at the START of the name, like 'AHU-1 ...'),
        takes priority over ``_extract_bms_number``'s trailing-number scan.
        """
        if TagBuilder._normalize_for_match(abbrev) in self._NO_NUMBERING_CODES:
            note = ""
            if abbrev.lower() in self._existing_equip_dis:
                note = f"another equipment is already named '{abbrev}' — verify this isn't a duplicate."
            return abbrev, note

        if abbrev not in self._used_numbers:
            pattern = re.compile(rf"^{re.escape(abbrev)}_(\d+)", re.IGNORECASE)
            used: Set[int] = set()
            for dis_val in self._existing_equip_dis:
                m = pattern.match(dis_val)
                if m:
                    used.add(int(m.group(1)))
            self._used_numbers[abbrev] = used

        used = self._used_numbers[abbrev]
        reserved = self._reserved_numbers.get(abbrev, set())
        bms_num = explicit_number if explicit_number is not None else self._extract_bms_number(raw_name, abbrev)
        note = ""
        if bms_num is not None and bms_num not in used:
            number = bms_num
        else:
            # Skip numbers reserved by some other, not-yet-processed
            # equipment's own name (see ``preseed_bms_numbers``).
            number = max(used, default=0) + 1
            while number in used or number in reserved:
                number += 1
            if bms_num is not None:
                note = (
                    f"BMS equipment number {bms_num} (from '{raw_name}') already "
                    "in use — assigned next available number instead."
                )

        used.add(number)
        reserved.discard(number)
        name = f"{abbrev}_{number:02d}"
        return name, note
