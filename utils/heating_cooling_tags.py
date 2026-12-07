"""
heating_cooling_tags.py — Identifies the heating / cooling Haystack tags each
piece of airside equipment requires and merges them into its ``fullTagSet``.

Evidence used (nothing is guessed from the equipment name alone):

  * the equipment's own points  — PointList / rescuedPoints / discoveryPoints
    rows whose ``equipId`` is the equipment row id, plus the Discovery CSV
    points whose ``equipmentId`` is the row's ``controllerId``;
  * companion Discovery equipment — e.g. a ``LoadValve`` equipment named
    ``HW Valves - VAV 1-58`` is a hot-water reheat valve for ``VAV 1-58``;
  * the rest of the site — is there a boiler / hot-water source or a chiller /
    chilled-water source, and which tag spelling do sibling rows already use;
  * Equipment Master — used (when supplied) only to pick between equivalent tag
    spellings (``hotWaterReheat`` vs ``hotWaterHeat`` ...), never as a reason
    to add a tag on its own.

Behaviour:

  * Adds the missing heating / cooling tag. The only tags ever REMOVED are
    'absence' tags disproved by the unit's own points: ``noHeat`` / ``coolOnly``
    when a heat output / reheat valve point exists, ``noCool`` when a
    compressor / chilled water point exists (a generic 'Cool Output %' alone
    is only flagged — unit ventilators may cool with outdoor air only).
  * A requirement already covered by a valid tag is left alone.
  * A name saying 'Heat Only' with a cooling tag present is flagged.
  * When the file does not make heating / cooling clear (heating exists but
    no point names its source, cooling point with no compressor / chilled
    water point, or no heating / cooling evidence at all), ``unknownHeating``
    / ``unknownCooling`` is added and the candidate tags are listed in
    ReviewNotes. Unverified template tags (e.g. ``gasHeat`` with no gas point
    on an HHWS site) are replaced by the unknown tag. On re-run, an unknown
    tag (or an older ``[a, b]`` choice) is replaced once evidence resolves it.
  * When an existing heating/cooling KIND tag contradicts strong evidence
    (e.g. ``elecHeat`` on a VAV that has a hot-water valve) the tag is left
    untouched and a ReviewNotes flag is written; the fullTagSet cell is
    highlighted orange.
  * Output is action-first, in a ``HeatCoolReview`` column:
        OK:     tags changed from clear point evidence — nothing to do
        VERIFY: an inferred tag was added — confirm it
        ACTION:   pick the real tag (unknownHeating / unknownCooling)
        CONFLICT: an existing tag contradicts the evidence
    followed by the tag diff (``−removed +added``). Every assessed row gets a
    coloured review cell — green (OK / resolved / no change needed), pink
    (VERIFY), orange (ACTION), red (CONFLICT) — so an all-green column means
    nothing is left to do. A changed fullTagSet cell gets the same colour.
    VERIFY persists across runs until the user clears the review cell
    (= confirmed); ACTION / CONFLICT are re-checked every run and turn green
    ("OK: resolved") once fixed. Full evidence is a hover comment on the
    fullTagSet cell (not in ReviewNotes).
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Callable, Dict, Iterable, List, Optional, Set, Tuple

import pandas as pd
from openpyxl.worksheet.worksheet import Worksheet

from config import DiscoveryCols, EquipListCols, FlatNameConvention, SheetNames
from processors.base_processor import BaseProcessor
from openpyxl.comments import Comment

from utils.excel_formatter import (
    LIGHT_GREEN_FILL,
    ORANGE_FILL,
    RED_FILL,
    VERIFY_FILL,
    build_bracket_rich_text,
    highlight_cell,
)
from utils.tag_builder import TagBuilder

_EQUIP_SHEETS = (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP)
_POINT_SHEETS = (SheetNames.POINT_LIST, SheetNames.RESCUED_POINTS, SheetNames.DISCOVERY_POINTS)

_FTS_ALTS = ["fullTagSet", "FullTagSet", "fullTagset", "Fulltagset", "full_tag_set", "tags", "Tags"]
_TYPE_ALTS = ["equipment_type", "asset_type", "equipmentType"]
_CTRL_ALTS = ["controllerId", "ControllerId", "controller_id"]
_ID_ALTS = ["id", "Id", "ID"]

# ─── Equipment families ──────────────────────────────────────────────────────
FAM_VAV = "vav"
FAM_AHU = "ahu"
FAM_UH = "uh"      # unit heater: heating only

_VAV_TOKENS = {"vav", "fpvav", "fpb", "cav", "vvt", "sdvav"}
_AHU_TOKENS = {"ahu", "rtu", "mau", "mua", "doas", "oau", "fcu", "erv", "hrv", "uv", "scu", "bcu"}
_TERMINAL_TOKENS = {"fcu", "uv", "scu", "bcu"}
_UH_TOKENS = {"uh", "cuh", "unitheater"}
_FAMILY_MASTER_KEYS = {
    FAM_VAV: ("vav",),
    FAM_AHU: ("ahu", "rtu", "mau", "fcu"),
    FAM_UH: ("uh", "unitheater", "air_heat"),
}

# ─── Tag vocabulary ──────────────────────────────────────────────────────────
# concept -> spellings, in the order used when nothing else decides.
_SPELLINGS: Dict[str, Tuple[str, ...]] = {
    "hw":    ("hotWaterHeat", "hotWaterReheat"),
    "elec":  ("elecHeat", "elecReheat"),
    "steam": ("steamHeat", "steamReheat"),
    "gas":   ("gasHeat",),
    "dx":    ("dxCool",),
    "chw":   ("chilledWaterCool",),
}
_HEAT_CONCEPTS = ("hw", "elec", "gas", "steam")
_COOL_CONCEPTS = ("dx", "chw")

_TAG_TO_CONCEPT: Dict[str, str] = {
    sp.lower(): concept for concept, sps in _SPELLINGS.items() for sp in sps
}
_COOLING_SATISFIED = set(_TAG_TO_CONCEPT) & {s.lower() for c in _COOL_CONCEPTS for s in _SPELLINGS[c]}
_COOLING_SATISFIED |= {"nocool", "evaporativecool"}
_HEATING_SATISFIED = {s.lower() for c in _HEAT_CONCEPTS for s in _SPELLINGS[c]}
_HEATING_SATISFIED |= {"coolonly", "noheat", "heatpump", "hotwaterreheat", "elecreheat", "steamreheat"}

# ─── Evidence patterns (applied to normalised text, see ``_norm``) ───────────
_CLEAN_RE = re.compile(r"heat\s*cool|cool\s*heat|heating\s*cooling|cooling\s*heating|reheat\s*type")
_HW_RE = re.compile(
    r"\bhw\b|\bhws\b|\bhwr\b|hot\s*water|\bhot w\b|(?:heat(?:ing)?|htg|reheat(?:ing)?)\s*(?:valve|vlv|coil)"
)
_ELEC_RE = re.compile(r"\belec")
_GAS_RE = re.compile(r"\bgas\b|furnace|burner")
_STEAM_RE = re.compile(r"\bsteam")
_HEAT_WEAK_RE = re.compile(
    r"(?:heat(?:ing)?|htg|reheat(?:ing)?)\s*(?:pos|mod|sts|stage|stg|output|enable|capacity|command|cmd|request|status|primary|secondary)"
    r"|aux(?:iliary)?\s*heat|heat\s*out"
)
_LOCAL_HEAT_RE = re.compile(r"local\s*heat")
_COOL_ACT_RE = re.compile(
    r"cool(?:ing)?\s*(?:pos|mod|sts|stage|stg|output|enable|capacity|valve|vlv|coil|command|cmd|status|type)"
    r"|\bclg\s*(?:pos|stage|stg|valve|vlv|coil|output|enable)"
    r"|compressor|refrigerant|\bckt\b|\bdx\b|\bchw|chilled"
)
_DX_RE = re.compile(r"\bdx\b|compressor|refrigerant|\bckt\b|cool(?:ing)?\s*(?:stage|stg)|\bevap")
_CHW_RE = re.compile(r"\bchw|chilled|(?:cool(?:ing)?|clg)\s*(?:valve|vlv|coil)")

_HW_SOURCE_RE = re.compile(r"boiler|hot\s*water|\bhw\b|\bhws\b|\bhwp\b|\bhot w\b")
_CHW_SOURCE_RE = re.compile(r"chiller|chilled|\bchw|\bchwp\b")
_ROOFTOP_RE = re.compile(r"\brtu\b|rooftop")
_HEAT_ONLY_RE = re.compile(r"\bheat(?:ing)? only\b")
# Hot water SYSTEM equipment (HHWS loop / hot water plant / boiler)
_HW_SYSTEM_RE = re.compile(
    r"^hot w(?: (?:sec|ter|dom))?(?: \d+)?$|^hot water plant|\bhhws\b|\bboiler\b|hw boiler plant|hot water plant"
)
_VALVE_EQUIP_TYPE_RE = re.compile(r"valve|coil|heat|cool")


def _norm(text: object) -> str:
    """Lower-case, punctuation-to-space, whitespace-collapsed."""
    s = TagBuilder.safe_str(text).lower()
    s = re.sub(r"[_\-/:()%.,\[\]]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _clean(text: object) -> str:
    return _CLEAN_RE.sub(" ", _norm(text))


def _tokens(text: object) -> Set[str]:
    return {t for t in re.split(r"[^a-z0-9]+", TagBuilder.safe_str(text).lower()) if t}


@dataclass
class _Scan:
    """What a set of point / equipment names says about heating and cooling."""
    flags: Set[str] = field(default_factory=set)
    snippets: Dict[str, str] = field(default_factory=dict)

    def hit(self, flag: str, original: str) -> None:
        self.flags.add(flag)
        self.snippets.setdefault(flag, original)

    def has(self, flag: str) -> bool:
        return flag in self.flags


def _scan_texts(texts: Iterable[str], family: str) -> _Scan:
    scan = _Scan()
    for original in texts:
        t = _clean(original)
        if not t:
            continue
        if _HW_RE.search(t):
            scan.hit("hw", original)
        if _ELEC_RE.search(t):
            scan.hit("elec", original)
        if _GAS_RE.search(t):
            scan.hit("gas", original)
        if _STEAM_RE.search(t):
            scan.hit("steam", original)
        if _HEAT_WEAK_RE.search(t) or (family == FAM_VAV and _LOCAL_HEAT_RE.search(t)):
            scan.hit("heat_weak", original)
        if _COOL_ACT_RE.search(t):
            scan.hit("cool", original)
        if _DX_RE.search(t):
            scan.hit("dx", original)
        if _CHW_RE.search(t):
            scan.hit("chw", original)
    return scan


def _existing_kinds(tags: List[str]) -> Tuple[Set[str], Set[str]]:
    """``(heat_kinds, cool_kinds)`` already stated by plain (non-ref) tags."""
    heat: Set[str] = set()
    cool: Set[str] = set()
    for tag in tags:
        tl = tag.strip().lower()
        if not tl or ":" in tl or tl.endswith("ref") or tl.startswith("["):
            continue
        if tl == "coolonly":
            heat.add("none")
            continue
        concept = _TAG_TO_CONCEPT.get(tl)
        if concept in _HEAT_CONCEPTS:
            heat.add(concept)
        elif concept in _COOL_CONCEPTS:
            cool.add(concept)
    return heat, cool


UNKNOWN_HEAT = "unknownHeating"
UNKNOWN_COOL = "unknownCooling"

# Short, action-first review column (detail goes to a hover comment)
REVIEW_COL = "HeatCoolReview"
# Persistent markers: once present in the review cell, that side is never
# changed again by this step (the user's tag choice is final).
_HEAT_CONFIRMED = "heating confirmed by user"
_COOL_CONFIRMED = "cooling confirmed by user"
STATUS_OK = "OK"          # changed from clear point evidence — nothing to do
STATUS_VERIFY = "VERIFY"  # inferred tag added — confirm it is right
STATUS_ACTION = "ACTION"  # pick the real tag (unknownHeating / unknownCooling)
STATUS_CONFLICT = "CONFLICT"  # an existing tag contradicts the evidence
_STATUS_RANK = {STATUS_OK: 0, STATUS_VERIFY: 1, STATUS_ACTION: 2, STATUS_CONFLICT: 3}
_STATUS_FILL = {
    STATUS_OK: LIGHT_GREEN_FILL,   # resolved / nothing to do
    STATUS_VERIFY: VERIFY_FILL,    # inferred — confirm
    STATUS_ACTION: ORANGE_FILL,    # decide the tag
    STATUS_CONFLICT: RED_FILL,     # existing tag contradicts evidence
}


def _summarize(actions: List[Tuple[str, str]], diff: str) -> Tuple[str, str]:
    """
    One-line review text, e.g.
    ``ACTION: choose heating — hotWaterHeat / gasHeat / elecHeat | −gasHeat +unknownHeating``.
    Returns ``("", "")`` when there is nothing to report.
    """
    if not actions and not diff:
        return "", ""
    status = STATUS_OK
    for level, _ in actions:
        if _STATUS_RANK[level] > _STATUS_RANK[status]:
            status = level
    todo = [t for lvl, t in actions if lvl != STATUS_OK and t]
    # OK markers (e.g. 'heating confirmed by user') are always kept in the text
    # so they persist across runs, even when other items are still open.
    ok_marks = [t for lvl, t in actions if lvl == STATUS_OK and t]
    items = list(dict.fromkeys(todo + ok_marks))
    head = f"{status}: " + ("; ".join(items) if items else "tags updated from point evidence")
    return (f"{head} | {diff}" if diff else head), status


def _placeholder_kind(tag: str) -> str:
    """
    'heat' / 'cool' if *tag* is an unresolved placeholder — unknownHeating /
    unknownCooling, or a '[a, b]' choice of heating / cooling tags left by an
    earlier version of this step — else ''.
    """
    tl = tag.strip().lower()
    if tl == UNKNOWN_HEAT.lower():
        return "heat"
    if tl == UNKNOWN_COOL.lower():
        return "cool"
    if tl.startswith("[") and tl.endswith("]"):
        members = {m.strip() for m in tl.strip("[]").split(",")}
        concepts = {_TAG_TO_CONCEPT.get(m) for m in members}
        if concepts & set(_HEAT_CONCEPTS):
            return "heat"
        if concepts & set(_COOL_CONCEPTS):
            return "cool"
    return ""


def _requirement_met(tags: List[str], satisfied: Set[str]) -> bool:
    """True if any tag (or any member of a ``[a, b]`` placeholder) is in *satisfied*."""
    for tag in tags:
        tl = tag.strip().lower()
        if tl.startswith("["):
            members = {m.strip().lower() for m in tl.strip("[]").split(",")}
            if members & satisfied:
                return True
        elif tl in satisfied:
            return True
    return False


@dataclass
class _Row:
    """One equipment row plus everything known about it."""
    sheet: str
    idx: int
    dis: str
    family: str
    eq_id: str
    ctrl: str
    tags: List[str]
    points: List[str] = field(default_factory=list)
    companions: List[str] = field(default_factory=list)
    rooftop: bool = False
    terminal: bool = False   # fan coil / unit ventilator / blower coil
    heat_only: bool = False  # name says 'Heat Only'
    prev_review: str = ""    # HeatCoolReview value from the previous run


class HeatingCoolingTagger:
    """See module docstring. ``run()`` edits *wb* in place and returns #rows changed."""

    def __init__(
        self,
        wb,
        discovery_df: Optional[pd.DataFrame] = None,
        equip_master_df: Optional[pd.DataFrame] = None,
        log: Optional[Callable[[str], None]] = None,
    ) -> None:
        self._wb = wb
        self._disc = discovery_df if discovery_df is not None else pd.DataFrame()
        self._master = equip_master_df if equip_master_df is not None else pd.DataFrame()
        self._log = log or (lambda _msg: None)
        self._find_col = BaseProcessor._find_col
        self._find_sheet = BaseProcessor._find_sheet
        self._ws_to_df = BaseProcessor._ws_to_df

    # ─────────────────────────────────────────────────────────────────────────
    # Evidence loading
    # ─────────────────────────────────────────────────────────────────────────

    def _workbook_points_by_equip(self) -> Dict[str, List[str]]:
        """``{equipId: [point dis, ...]}`` across all point-level sheets."""
        out: Dict[str, List[str]] = {}
        for sheet_name in _POINT_SHEETS:
            actual = self._find_sheet(self._wb, sheet_name)
            if not actual:
                continue
            df = self._ws_to_df(self._wb[actual])
            if df.empty:
                continue
            eid_col = self._find_col(df, ["equipId", "equipID", "EquipId", "equip_id"])
            name_cols = [c for c in (
                self._find_col(df, ["dis", "Dis"]),
                self._find_col(df, ["pointDisName", "pointName"]),
            ) if c]
            if not eid_col or not name_cols:
                continue
            for _, r in df.iterrows():
                eid = TagBuilder.normalize_id(r.get(eid_col, ""))
                if not eid:
                    continue
                for c in name_cols:
                    v = TagBuilder.safe_str(r.get(c, ""))
                    if v:
                        out.setdefault(eid, []).append(v)
        return out

    def _load_discovery(self):
        """
        Returns ``(points_by_equip, equip_info)``:
          * ``points_by_equip``: ``{equipmentId.lower(): [point texts]}``
          * ``equip_info``: ``{equipmentId.lower(): (name, type, parent_id.lower())}``
        """
        points: Dict[str, List[str]] = {}
        info: Dict[str, Tuple[str, str, str]] = {}
        df = self._disc
        if df is None or df.empty:
            return points, info
        eid_col = self._find_col(df, [DiscoveryCols.EQUIP_ID, "equipmentId", "EquipmentId", "equipment_id"])
        if not eid_col:
            return points, info
        name_col = self._find_col(df, [DiscoveryCols.EQUIP_NAME, "equipName"])
        type_col = self._find_col(df, [DiscoveryCols.EQUIP_TYPE, "EquipmentType", "equipment_type"])
        parent_col = self._find_col(df, ["equipmentParentId", "EquipmentParentId", "parentId"])
        pt_cols = [c for c in (
            self._find_col(df, ["tisDisplayName", "metadata_tisDisplayName"]),
            self._find_col(df, ["sourceDisplayName"]),
            self._find_col(df, [DiscoveryCols.BBAI_NAME, "bbaiPointName"]),
        ) if c]
        for _, r in df.iterrows():
            eid = TagBuilder.safe_str(r.get(eid_col, "")).lower()
            if not eid:
                continue
            if eid not in info:
                info[eid] = (
                    TagBuilder.safe_str(r.get(name_col, "")) if name_col else "",
                    TagBuilder.safe_str(r.get(type_col, "")) if type_col else "",
                    TagBuilder.safe_str(r.get(parent_col, "")).lower() if parent_col else "",
                )
            bucket = points.setdefault(eid, [])
            for c in pt_cols:
                v = TagBuilder.safe_str(r.get(c, ""))
                if v and v not in bucket:
                    bucket.append(v)
        return points, info

    @staticmethod
    def _valve_equipment(
        info: Dict[str, Tuple[str, str, str]],
    ) -> List[Tuple[str, str, str]]:
        """
        ``[(equipmentId, parent_id, target_name_norm)]`` for every Discovery
        equipment that is valve/coil-like (type or name says so). *target* is
        the text after ``' - '`` in names like ``'HW Valves - VAV 1-58'``.
        """
        out: List[Tuple[str, str, str]] = []
        for eid, (name, etype, parent) in info.items():
            if not (_VALVE_EQUIP_TYPE_RE.search(_norm(etype)) or re.search(r"valves?\b", _norm(name))):
                continue
            m = re.match(r"^(.+?)\s+-\s+(.+)$", TagBuilder.safe_str(name))
            out.append((eid, parent, _norm(m.group(2)) if m else ""))
        return out

    @staticmethod
    def _companion_ids(
        ctrl: str, info: Dict[str, Tuple[str, str, str]],
        valves: List[Tuple[str, str, str]],
    ) -> List[str]:
        """
        Valve/coil companions of the Discovery equipment *ctrl*: either a
        child (``equipmentParentId == ctrl``) or a
        ``'<X> Valves - <this equipment's name>'`` equipment.
        """
        me = info.get(ctrl)
        if not me:
            return []
        my_name = _norm(me[0])
        found: List[str] = []
        for eid, parent, target in valves:
            if eid == ctrl:
                continue
            if parent == ctrl:
                found.append(eid)
            elif target and my_name and (
                target == my_name
                or target.startswith(my_name + " ")
                or my_name.startswith(target + " ")
            ):
                found.append(eid)
        return found

    # ─────────────────────────────────────────────────────────────────────────
    # Classification helpers
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _family(dis: str, etype: str, disc_name: str) -> str:
        toks = _tokens(f"{dis} {etype} {disc_name}")
        compact = re.sub(r"[^a-z]", "", f"{dis} {etype}".lower())
        if toks & _VAV_TOKENS or any(t.startswith("vav") for t in toks):
            return FAM_VAV
        if toks & _UH_TOKENS or "unitheater" in compact or compact.startswith("airheat"):
            return FAM_UH
        if toks & _AHU_TOKENS:
            return FAM_AHU
        return ""

    def _master_tokens(self, family: str) -> Set[str]:
        """Lower-cased tag tokens Equipment Master lists for this family."""
        if self._master.empty:
            return set()
        type_col = self._find_col(self._master, FlatNameConvention.EQUIP_TYPE_ALTS)
        if not type_col:
            return set()
        cols = [c for c in (
            FlatNameConvention.EQUIP_TAGS_COL, FlatNameConvention.EQUIP_INFORMATIVE_TAGS_COL,
        ) if c in self._master.columns]
        keys = _FAMILY_MASTER_KEYS[family]
        out: Set[str] = set()
        for _, r in self._master.iterrows():
            etype = TagBuilder.safe_str(r.get(type_col, "")).lower()
            if not any(etype == k or etype.startswith(k + "_") for k in keys):
                continue
            for c in cols:
                for tok in re.split(r"[,\[\]\s]+", TagBuilder.safe_str(r.get(c, ""))):
                    if tok:
                        out.add(tok.lower())
        return out

    def _pick_spelling(
        self, concept: str, family: str, usage: Dict[str, int], master: Set[str],
    ) -> str:
        """Site's own spelling > Equipment Master > family default."""
        options = list(_SPELLINGS[concept])
        if family == FAM_VAV:
            options = sorted(options, key=lambda s: 0 if s.endswith("Reheat") else 1)
        best = max(options, key=lambda s: usage.get(s.lower(), 0))
        if usage.get(best.lower(), 0) > 0:
            return best
        for s in options:
            if s.lower() in master:
                return s
        return options[0]

    # ─────────────────────────────────────────────────────────────────────────
    # Main entry
    # ─────────────────────────────────────────────────────────────────────────

    def run(self) -> int:
        wb_points = self._workbook_points_by_equip()
        disc_points, disc_info = self._load_discovery()
        valves = self._valve_equipment(disc_info)

        rows: List[_Row] = []
        loaded: Dict[str, Tuple[Worksheet, pd.DataFrame, str, str]] = {}
        site_text: List[str] = []
        hw_system_names: List[str] = []   # HHWS loop / hot water plant / boiler rows

        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(self._wb, sheet_name)
            if not actual:
                continue
            ws = self._wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            if not dis_col:
                continue
            type_col = self._find_col(df, _TYPE_ALTS)
            ctrl_col = self._find_col(df, _CTRL_ALTS)
            id_col = self._find_col(df, _ID_ALTS)
            fts_col = self._find_col(df, _FTS_ALTS)
            if not fts_col:
                fts_col = "fullTagSet"
                df[fts_col] = ""
            corr_col = self._find_col(df, [EquipListCols.REVIEW_NOTES])
            if not corr_col:
                corr_col = EquipListCols.REVIEW_NOTES
                df[corr_col] = ""
            df[fts_col] = df[fts_col].astype(object)
            df[corr_col] = df[corr_col].astype(object)
            loaded[actual] = (ws, df, fts_col, corr_col)

            for idx in df.index:
                dis = TagBuilder.safe_str(df.at[idx, dis_col])
                if not dis:
                    continue
                etype = TagBuilder.safe_str(df.at[idx, type_col]) if type_col else ""
                ctrl = TagBuilder.safe_str(df.at[idx, ctrl_col]).lower() if ctrl_col else ""
                eq_id = TagBuilder.normalize_id(df.at[idx, id_col]) if id_col else ""
                disc_name = disc_info.get(ctrl, ("", "", ""))[0] if ctrl else ""
                site_text.append(f"{dis} {etype} {disc_name}")
                raw_tags_l = {t.strip().lower() for t in TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))}
                if _HW_SYSTEM_RE.search(_norm(f"{dis} {etype}")) or "hotwaterplant" in raw_tags_l:
                    hw_system_names.append(f"{dis}" + (f" id {eq_id}" if eq_id else ""))
                family = self._family(dis, etype, disc_name)
                if not family:
                    continue
                tags = TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
                row = _Row(
                    sheet=actual, idx=int(idx), dis=dis, family=family,
                    eq_id=eq_id, ctrl=ctrl, tags=tags,
                )
                row.points = list(wb_points.get(eq_id, [])) if eq_id else []
                if ctrl:
                    row.points += disc_points.get(ctrl, [])
                    for cid in self._companion_ids(ctrl, disc_info, valves):
                        cname = disc_info[cid][0]
                        row.companions.append(cname)
                        row.companions += disc_points.get(cid, [])
                row.rooftop = bool(
                    _ROOFTOP_RE.search(_norm(f"{dis} {etype} {disc_name}"))
                    or any(t.strip().lower() == "rooftop" for t in tags)
                )
                # Name text incl. systemTag:<original Discovery name>
                name_text = _norm(" ".join(
                    [dis, etype, disc_name]
                    + [t.split(":", 1)[1] for t in tags if t.lower().startswith("systemtag:")]
                ))
                row.heat_only = bool(_HEAT_ONLY_RE.search(name_text))
                review_col = self._find_col(df, [REVIEW_COL])
                row.prev_review = TagBuilder.safe_str(df.at[idx, review_col]) if review_col else ""
                row.terminal = bool(_tokens(f"{dis} {etype} {disc_name}") & _TERMINAL_TOKENS) or bool(
                    re.search(r"\buv\b", name_text)
                )
                rows.append(row)

        if not rows:
            self._log("  Heating/cooling tags: no VAV / AHU / RTU / FCU / unit-heater equipment found.")
            return 0

        # Site-wide context (whole site, incl. Discovery equipment with no row yet)
        for name, etype, _ in disc_info.values():
            site_text.append(f"{name} {etype}")
        site_norm = [_norm(t) for t in site_text]
        has_hw_source = any(_HW_SOURCE_RE.search(t) for t in site_norm)
        has_chw_source = any(_CHW_SOURCE_RE.search(t) for t in site_norm)
        hw_system = ", ".join(hw_system_names[:4])
        if not hw_system:
            disc_hw = [
                name for name, etype, _ in disc_info.values()
                if _HW_SYSTEM_RE.search(_norm(f"{name} {etype}"))
            ]
            hw_system = ", ".join(f"Discovery '{n}'" for n in disc_hw[:3])

        scans: Dict[Tuple[str, int], _Scan] = {}
        for row in rows:
            scans[(row.sheet, row.idx)] = _scan_texts(row.points + row.companions, row.family)
        site_has_hw_valves = any(
            scans[(r.sheet, r.idx)].has("hw") for r in rows if r.family == FAM_VAV
        )

        usage: Dict[str, Dict[str, int]] = {f: {} for f in _FAMILY_MASTER_KEYS}
        for row in rows:
            for tag in row.tags:
                tl = tag.strip().lower()
                if tl in _TAG_TO_CONCEPT:
                    usage[row.family][tl] = usage[row.family].get(tl, 0) + 1
        master = {f: self._master_tokens(f) for f in _FAMILY_MASTER_KEYS}

        changed: Dict[str, Set[int]] = {s: set() for s in loaded}
        conflicts: Dict[str, Set[int]] = {s: set() for s in loaded}
        new_tags_by_row: Dict[Tuple[str, int], List[str]] = {}
        remove_by_row: Dict[Tuple[str, int], Set[str]] = {}
        detail_by_row: Dict[Tuple[str, int], List[str]] = {}
        actions_by_row: Dict[Tuple[str, int], List[Tuple[str, str]]] = {}
        assessed: Dict[str, Set[int]] = {s: set() for s in loaded}

        for row in rows:
            scan = scans[(row.sheet, row.idx)]
            proposals, removals, notes, conflict_notes, actions = self._decide(
                row, scan, has_hw_source, has_chw_source, site_has_hw_valves,
                usage[row.family], master[row.family], hw_system,
            )
            key = (row.sheet, row.idx)
            assessed[row.sheet].add(row.idx)
            detail_by_row[key] = notes + conflict_notes
            actions_by_row[key] = actions
            if proposals or removals:
                new_tags_by_row[key] = proposals
                remove_by_row[key] = {t.strip().lower() for t in removals}
                changed[row.sheet].add(row.idx)

        counts = {s: 0 for s in _STATUS_RANK}
        for sheet_name, (ws, df, fts_col, _corr_col) in loaded.items():
            if not assessed[sheet_name]:
                continue
            headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
            fts_idx = self._ensure_header(ws, headers, fts_col)
            review_idx = self._ensure_header(ws, headers, REVIEW_COL)
            for idx in sorted(assessed[sheet_name]):
                key = (sheet_name, idx)
                ws_row = idx + 2
                fts_cell = ws.cell(row=ws_row, column=fts_idx)
                review_cell = ws.cell(row=ws_row, column=review_idx)
                is_changed = idx in changed[sheet_name]
                diff = ""
                if is_changed:
                    old = TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
                    drop = remove_by_row.get(key, set())
                    kept = [t for t in old if t.strip().lower() not in drop]
                    merged = TagBuilder.dedupe_tags(kept + new_tags_by_row[key])
                    text = ",".join(merged)
                    fts_cell.value = (
                        build_bracket_rich_text(text, bracket_color="FFD700") if "[" in text else text
                    )
                    old_l = {t.strip().lower() for t in old}
                    new_l = {t.strip().lower() for t in merged}
                    diff = " ".join(
                        [f"−{t}" for t in old if t.strip().lower() not in new_l]
                        + [f"+{t}" for t in merged if t.strip().lower() not in old_l]
                    )

                summary, status = _summarize(actions_by_row[key], diff)
                if not summary:
                    # Nothing new this run. ACTION / CONFLICT are re-checked every
                    # run, so if one was there before it is now resolved. A VERIFY
                    # stays until the user clears the cell (= confirmed).
                    prev = TagBuilder.safe_str(review_cell.value)
                    if prev.startswith(STATUS_VERIFY):
                        summary, status = prev, STATUS_VERIFY
                    elif prev.startswith((STATUS_ACTION, STATUS_CONFLICT)):
                        summary, status = f"{STATUS_OK}: resolved", STATUS_OK
                    elif prev.startswith(STATUS_OK):
                        summary, status = prev, STATUS_OK
                    else:
                        summary, status = f"{STATUS_OK}: no change needed", STATUS_OK
                review_cell.value = summary
                counts[status] += 1
                fill = _STATUS_FILL[status]
                highlight_cell(ws, ws_row, review_idx, fill)
                if is_changed:
                    highlight_cell(ws, ws_row, fts_idx, fill)
                detail = detail_by_row.get(key) or []
                if status == STATUS_OK and not detail and fts_cell.comment:
                    fts_cell.comment = None  # resolved — old evidence no longer applies
                if detail:
                    comment = Comment(
                        "Heating/cooling evidence:\n• " + "\n• ".join(detail), "Haystack Validator"
                    )
                    comment.width, comment.height = 520, min(60 + 45 * len(detail), 600)
                    fts_cell.comment = comment

        self._log(
            f"  Heating/cooling tags: {len(rows)} equipment row(s) assessed — "
            f"{counts[STATUS_OK]} OK (green), "
            f"{counts[STATUS_VERIFY]} VERIFY (pink), "
            f"{counts[STATUS_ACTION]} ACTION (orange), "
            f"{counts[STATUS_CONFLICT]} CONFLICT (red). "
            f"See the '{REVIEW_COL}' column; hover the fullTagSet cell for evidence."
        )
        return sum(len(c) for c in changed.values())

    @staticmethod
    def _ensure_header(ws: Worksheet, headers: list, name: str) -> int:
        """1-based column index of *name*, appending a header cell if absent."""
        if name in headers:
            return headers.index(name) + 1
        headers.append(name)
        col = len(headers)
        ws.cell(row=1, column=col, value=name)
        return col

    # ─────────────────────────────────────────────────────────────────────────
    # Per-row decision
    # ─────────────────────────────────────────────────────────────────────────

    def _decide(
        self, row: _Row, scan: _Scan, has_hw_source: bool, has_chw_source: bool,
        site_has_hw_valves: bool, usage: Dict[str, int], master: Set[str],
        hw_system: str = "",
    ) -> Tuple[List[str], List[str], List[str], List[str]]:
        """Returns ``(tags_to_add, tags_to_remove, notes, conflict_notes)`` for one row."""
        add: List[str] = []
        remove: List[str] = []
        notes: List[str] = []
        conflicts: List[str] = []

        def spell(concept: str) -> str:
            return self._pick_spelling(concept, row.family, usage, master)

        def ev(flag: str) -> str:
            return scan.snippets.get(flag, "")

        strong_heat = [c for c in _HEAT_CONCEPTS if scan.has(c)]
        weak_heat = scan.has("heat_weak")
        strong_cool = {c for c in _COOL_CONCEPTS if scan.has(c)}

        actions: List[Tuple[str, str]] = []

        def act(level: str, text: str) -> None:
            actions.append((level, text))

        def unknown(which: str, why: str, candidates: List[str]) -> None:
            """Evidence unclear → add unknownHeating / unknownCooling (never a guess)."""
            tag = UNKNOWN_HEAT if which == "heat" else UNKNOWN_COOL
            if tag in add:
                return
            side = "heating" if which == "heat" else "cooling"
            act(STATUS_ACTION,
                f"replace {tag} with the real {side} tag"
                + (f" ({' / '.join(candidates)})" if candidates else " (confirm from BMS / drawings)"))
            add.append(tag)
            cand = f"; candidates: {', '.join(candidates)}" if candidates else ""
            notes.append(f"added {tag} — {why}{cand}")

        # ── Placeholders from earlier runs (unknownHeating / unknownCooling or
        #    a '[a, b]' choice) are set aside and re-decided from the evidence ──
        tags = list(row.tags)
        heat_ph = [t for t in tags if _placeholder_kind(t) == "heat"]
        cool_ph = [t for t in tags if _placeholder_kind(t) == "cool"]
        tags = [t for t in tags if not _placeholder_kind(t)]

        # ── User decisions are final: if the previous run asked to replace
        #    unknownHeating / unknownCooling and the user has done so (or a
        #    previous run already recorded it), that side is never changed again.
        prev = row.prev_review.lower()
        heat_confirmed = not heat_ph and (
            UNKNOWN_HEAT.lower() in prev or _HEAT_CONFIRMED.lower() in prev
        )
        cool_confirmed = not cool_ph and (
            UNKNOWN_COOL.lower() in prev or _COOL_CONFIRMED.lower() in prev
        )
        if heat_confirmed:
            act(STATUS_OK, _HEAT_CONFIRMED)
        if cool_confirmed:
            act(STATUS_OK, _COOL_CONFIRMED)

        # ── 'Absence' tags (noHeat / coolOnly / noCool) disproved by the unit's
        #    own points are REPLACED — a unit with a heat output point cannot be
        #    'noHeat'. Only actuator-level evidence counts; a generic 'Cool
        #    Output %' alone does not disprove noCool on a terminal unit (unit
        #    ventilators often "cool" with outdoor air only).
        lower = {t.strip().lower(): t for t in tags}
        if (strong_heat or weak_heat) and not heat_confirmed:
            src = ev(strong_heat[0]) if strong_heat else ev("heat_weak")
            for neg in ("noheat", "coolonly"):
                if neg in lower:
                    remove.append(lower[neg])
                    notes.append(f"removed '{lower[neg]}' — contradicted by heating point '{src}'")
        if row.family == FAM_AHU and "nocool" in lower and not row.heat_only and not cool_confirmed:
            if strong_cool:
                kind = sorted(strong_cool)[0]
                remove.append(lower["nocool"])
                notes.append(f"removed '{lower['nocool']}' — contradicted by cooling point '{ev(kind)}'")
            elif scan.has("cool"):
                remove.append(lower["nocool"])
                notes.append(f"removed '{lower['nocool']}' — cooling point '{ev('cool')}' exists")
                unknown(
                    "cool",
                    "no compressor / DX / chilled water point, so the cooling type is unclear "
                    "(may be outdoor-air economizer cooling only)",
                    [spell("dx"), spell("chw"), "noCool"],
                )
        removed = {t.strip().lower() for t in remove}
        tags = [t for t in tags if t.strip().lower() not in removed]

        have_heat, have_cool = _existing_kinds(tags)
        heat_met = _requirement_met(tags, _HEATING_SATISFIED)
        cool_met = _requirement_met(tags, _COOLING_SATISFIED)

        # ── Cooling (VAV cooling is inherent; coolOnly is handled under heating) ──
        if cool_confirmed:
            pass  # user already decided cooling for this unit
        elif row.family == FAM_AHU and row.heat_only:
            if have_cool:
                act(STATUS_CONFLICT,
                    f"name says Heat Only — remove {', '.join(sorted(spell(k) for k in have_cool))} "
                    "if the unit has no cooling")
                conflicts.append(
                    f"heating/cooling check: equipment name says heat only but cooling tag(s) "
                    f"{sorted(spell(k) for k in have_cool)} present"
                    + ("" if strong_cool else " and no compressor / chilled water point found")
                    + " — verify; not changed"
                )
        elif row.family == FAM_AHU:
            if strong_cool and have_cool and not (strong_cool & have_cool) and len(strong_cool) == 1:
                kind = next(iter(strong_cool))
                act(STATUS_CONFLICT,
                    f"points indicate {spell(kind)} — check existing "
                    f"{', '.join(sorted(spell(k) for k in have_cool))}")
                conflicts.append(
                    f"heating/cooling check: existing {sorted(have_cool)} cooling tag conflicts with point "
                    f"'{ev(kind)}' — expected {spell(kind)}; not changed, verify"
                )
            elif not cool_met and scan.has("cool"):
                if scan.has("dx") and not scan.has("chw"):
                    add.append(spell("dx"))
                    notes.append(f"added {spell('dx')} (cooling evidence '{ev('dx')}')")
                elif scan.has("chw") and not scan.has("dx"):
                    add.append(spell("chw"))
                    notes.append(f"added {spell('chw')} (cooling evidence '{ev('chw')}')")
                elif row.terminal and not row.rooftop:
                    unknown(
                        "cool",
                        f"cooling point '{ev('cool')}' found but no compressor / DX / chilled water point, "
                        "so the cooling type is unclear (may be outdoor-air economizer cooling only)",
                        [spell("dx"), spell("chw"), "noCool"],
                    )
                elif row.rooftop or not has_chw_source:
                    add.append(spell("dx"))
                    why = "rooftop unit" if row.rooftop else "no chiller / chilled water source on site"
                    act(STATUS_VERIFY, f"confirm {spell('dx')} ({why})")
                    notes.append(
                        f"added {spell('dx')} inferred from cooling point '{ev('cool')}' + {why} — verify"
                    )
                else:
                    unknown(
                        "cool",
                        f"cooling point '{ev('cool')}' found but type unclear (chilled water source "
                        "exists on site)",
                        [spell("chw"), spell("dx")],
                    )
            elif not cool_met and not scan.has("cool"):
                unknown(
                    "cool",
                    f"no cooling tag and no cooling point among {len(row.points)} point(s) checked",
                    [spell("dx"), spell("chw"), "noCool"],
                )

        # ── Heating ──
        # Heating kind the evidence supports, if any:
        #   * exactly one kind named by the unit's own points / companions, or
        #   * AHU/RTU/UV/FCU with heat actuator points, no gas/electric/steam
        #     point, on a site that HAS a hot water system (HHWS loop / hot
        #     water plant / boiler) — that unit is a load on the HHWS.
        #   Terminal units (FCU / UV) on an HHWS site → hotWaterHeat (likely).
        #   AHU / RTU on an HHWS site → [hotWaterHeat, gasHeat, elecHeat] for a
        #   manual pick: packaged / rooftop units with staged heat are usually
        #   gas or electric, so hot water is only a possibility, not a finding.
        target_kind = ""
        target_why = ""
        hhws_choice = ""
        if len(strong_heat) == 1:
            target_kind = strong_heat[0]
            target_why = f"heating evidence '{ev(target_kind)}'"
        elif not strong_heat and weak_heat and row.family == FAM_AHU and hw_system:
            if row.terminal and not row.rooftop:
                target_kind = "hw"
                target_why = (
                    f"heat point '{ev('heat_weak')}' with no gas/electric heat point, and the site has a "
                    f"hot water system ({hw_system}) — terminal unit likely a load on HHWS, verify "
                    "(could be electric)"
                )
            else:
                hhws_choice = "yes"
                target_why = (
                    f"heat point '{ev('heat_weak')}' found but no point names the heat source "
                    f"(no hot water valve/coil, gas or electric point); site has a hot water system "
                    f"({hw_system}) so hot water is possible"
                )

        if heat_confirmed:
            pass  # user already decided heating for this unit
        elif hhws_choice:
            heat_tags = [t for t in tags if _TAG_TO_CONCEPT.get(t.strip().lower()) in _HEAT_CONCEPTS]
            backed = any(scan.has(_TAG_TO_CONCEPT[t.strip().lower()]) for t in heat_tags)
            if not backed and not (heat_met and not heat_tags):
                # Existing heating tag(s) (e.g. template 'gasHeat') have no
                # point behind them: replace with unknownHeating.
                remove.extend(heat_tags)
                if heat_tags:
                    notes.append(f"removed unverified {heat_tags} — no point supports it")
                unknown("heat", target_why, [spell(k) for k in ("hw", "gas", "elec")])
        elif have_heat and "none" not in have_heat:
            if target_kind and target_kind not in have_heat:
                supported = {k for k in have_heat if scan.has(k)}
                if supported:
                    act(STATUS_CONFLICT,
                        f"points indicate {spell(target_kind)} — check existing "
                        f"{', '.join(sorted(spell(k) for k in have_heat))}")
                    conflicts.append(
                        f"heating/cooling check: existing heating tag(s) {sorted(spell(k) for k in have_heat)} "
                        f"vs {target_why} — expected {spell(target_kind)}; not changed, verify"
                    )
                else:
                    # Existing kind tag has no point evidence at all (template
                    # default) while the evidence supports another kind: replace.
                    for t in tags:
                        if _TAG_TO_CONCEPT.get(t.strip().lower()) in have_heat:
                            remove.append(t)
                    old = sorted(spell(k) for k in have_heat)
                    if not strong_heat:  # inferred from site, not named by a point
                        act(STATUS_VERIFY, f"confirm {spell(target_kind)} (assumed from site hot water system)")
                    add.append(spell(target_kind))
                    notes.append(
                        f"replaced {old} with {spell(target_kind)} — no point supports {old}; {target_why}"
                    )
        elif not heat_met and target_kind == "hw" and not strong_heat:
            act(STATUS_VERIFY, f"confirm {spell('hw')} (assumed from site hot water system; could be electric)")
            add.append(spell("hw"))
            notes.append(f"added {spell('hw')} — {target_why}")
        elif not heat_met:
            if len(strong_heat) == 1:
                kind = strong_heat[0]
                add.append(spell(kind))
                notes.append(f"added {spell(kind)} (heating evidence '{ev(kind)}')")
            elif len(strong_heat) > 1:
                unknown(
                    "heat",
                    f"multiple heating kinds indicated ({', '.join(ev(k) for k in strong_heat)})",
                    [spell(k) for k in strong_heat],
                )
            elif weak_heat:
                self._decide_weak_heat(
                    row, scan, has_hw_source, site_has_hw_valves, spell, add, notes, unknown, act,
                )
            elif row.family == FAM_VAV and len(row.points) >= 3:
                act(STATUS_VERIFY, "confirm coolOnly (no reheat point found)")
                add.append("coolOnly")
                notes.append(
                    f"added coolOnly: {len(row.points)} point(s)/companions checked, none show reheat "
                    "(no heat output, local heat limit or hot-water valve) — verify"
                )
            else:
                unknown(
                    "heat",
                    f"no heating tag and no heating point among {len(row.points)} point(s) checked",
                    [],
                )

        # ── Reconcile placeholders carried over from earlier runs ──
        for which, ph, tag in (("heat", heat_ph, UNKNOWN_HEAT), ("cool", cool_ph, UNKNOWN_COOL)):
            if not ph:
                continue
            if tag in add and any(p.strip().lower() == tag.lower() for p in ph):
                # Still unclear and already tagged — no change for this side.
                add.remove(tag)
                notes[:] = [n for n in notes if not n.startswith(f"added {tag}")]
                ph = [p for p in ph if p.strip().lower() != tag.lower()]
            for p in ph:
                remove.append(p)
                if p.strip().startswith("["):
                    notes.append(f"removed earlier choice placeholder {p}")
                else:
                    notes.append(f"replaced {p} — evidence now resolves it")

        if (add or remove) and not actions:
            act(STATUS_OK, "")
        return add, remove, notes, conflicts, actions

    def _decide_weak_heat(
        self, row: _Row, scan: _Scan, has_hw_source: bool, site_has_hw_valves: bool,
        spell: Callable[[str], str], add: List[str], notes: List[str],
        unknown: Callable[[str, str, List[str]], None],
        act: Callable[[str, str], None],
    ) -> None:
        """Heat actuator points exist but nothing says which kind of heat."""
        src = scan.snippets.get("heat_weak", "")
        if row.family == FAM_VAV:
            if site_has_hw_valves or not has_hw_source:
                add.append(spell("elec"))
                why = (
                    "other VAVs on this site have hot-water valve equipment but this one has none"
                    if site_has_hw_valves else "no boiler / hot water source on site"
                )
                act(STATUS_VERIFY, f"confirm {spell('elec')} (no hot water valve found for this unit)")
                notes.append(f"added {spell('elec')} inferred from heat point '{src}' — {why} — verify")
            else:
                unknown(
                    "heat",
                    f"reheat point '{src}' found but the reheat type is unclear (hot water source on site)",
                    [spell("hw"), spell("elec")],
                )
            return
        if row.terminal and has_hw_source and not row.rooftop:
            # Fan coils / unit ventilators on a site with a boiler / hot water
            # plant are hot-water heated in the vast majority of cases.
            act(STATUS_VERIFY, f"confirm {spell('hw')} (assumed from site hot water system; could be electric)")
            add.append(spell("hw"))
            notes.append(
                f"added {spell('hw')} inferred from heat point '{src}' — terminal unit on a site "
                "with a boiler / hot water plant — verify (could be electric)"
            )
            return
        if row.rooftop or not has_hw_source:
            kinds = ["gas", "elec"] if row.rooftop else ["elec", "gas"]
        else:
            kinds = ["hw", "elec", "gas"]
        unknown("heat", f"heat point '{src}' found but no point names the heat source",
                [spell(k) for k in kinds])
