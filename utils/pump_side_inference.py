"""
pump_side_inference.py — BBAI naming for generic Discovery pumps / pump banks.

Discovery often exposes waterside pumps with names that never mention the
water they move (e.g. 'CRK-1 Pump-1' typed 'Pump', 'CRK-1 Pump Bank 1-2'
typed 'PumpBank'), so the Equipment Master matcher can't tell HOT_W_P from
CHILLED_W_P / COOL_W_P and the raw name is kept.

Per the Waterside Mapping Guidelines (Pumps: "Each pump need to be mapped
according to the loop they are serving"; System Mapping: 'Hot water
system' -> HOT_W_01), this module:

  * groups each pump with the pump bank that stages it — via Discovery
    ``equipmentParentId``, else by name ('<prefix> Pump Bank 1-2' contains
    '<prefix> Pump-1' and '<prefix> Pump-2');
  * infers the group's water side (hot / chilled / condenser) from, in
    order: the group's own names + Discovery point names, its parent
    equipment's name/type, or — failing both — the ONLY water side present
    in the project's other equipment. Never guessed when ambiguous;
  * maps pumps -> '<SIDE>_W[_SEC|_TER]_P_<NN>' (NN = the pump's own number)
    and each pump bank (one with member pumps) -> the loop it drives,
    '<SIDE>_W[_SEC|_TER]_<NN>', so member pumps can reference it via
    hotLoopRef/chilledLoopRef/condenserLoopRef.

Every mapping carries a review note stating how the side was inferred.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Dict, Iterable, List, Optional, Set, Tuple

import pandas as pd

from config import DiscoveryCols
from utils.tag_builder import TagBuilder


@dataclass
class PumpInference:
    """Inferred BBAI mapping for one Discovery pump / pump-bank equipment."""
    code: str                    # e.g. 'HOT_W_P' / 'HOT_W' ('' = could not infer)
    number: Optional[int]        # explicit instance number, or None for sequential
    note: str                    # review note explaining the inference
    is_bank: bool = False
    bank_id: str = ""            # pump -> its bank's Discovery equipmentId (lower)


_SIDE_CODES: Dict[str, Tuple[str, str]] = {
    "hot": ("HOT_W", "hot water"),
    "chilled": ("CHILLED_W", "chilled water"),
    "condenser": ("COOL_W", "condenser water"),
}
# Project BBAI codes for pump banks (asset type 'Tank'), per site
# convention — same codes as NewEquipNamer's 'Hot Water Pump Bank' /
# 'Primary CHW Pump Bank' name overrides.
_BANK_CODES: Dict[str, str] = {"hot": "TANK_HOT_W", "chilled": "TANK_COOL_W"}
_LEVEL_SUFFIX: Dict[str, str] = {
    "plantPrimaryLoop": "", "plantSecondaryLoop": "_SEC", "plantTertiaryLoop": "_TER",
}

_PUMP_RE = re.compile(r"^(?P<prefix>.*?)pump\s*[-_#]?\s*(?P<n>\d+)\s*$", re.IGNORECASE)
_BANK_RE = re.compile(
    r"^(?P<prefix>.*?)pump\s*bank\s*(?:(?P<a>\d+)\s*(?:-|&|,|/|and|to|thru)\s*(?P<b>\d+))?\s*$",
    re.IGNORECASE,
)
_AIRSIDE_RE = re.compile(
    r"(?<![a-z])(ahu|vav|fcu|rtu|mau|uh|doas)(?![a-z])|fan\s*coil|unit\s*heater|air\s*handl",
    re.IGNORECASE,
)
# Plant equipment words that imply a water side without naming the water.
_PLANT_WORD_RE = re.compile(r"boiler|chiller|cooling\s*tower|tower", re.IGNORECASE)
# Not waterside circulation pumps at all.
_NOT_WATER_PUMP_RE = re.compile(r"heat\s*pump|condensate|sump|fuel|booster|domestic\s*booster", re.IGNORECASE)


def _norm_prefix(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", (text or "").lower())


def _is_pump_type(etype: str) -> bool:
    return TagBuilder._normalize_for_match(etype) in ("pump", "pumps")


def _is_bank_type(etype: str, name: str) -> bool:
    return (
        TagBuilder._normalize_for_match(etype) == "pumpbank"
        or bool(re.search(r"pump\s*bank", name or "", re.IGNORECASE))
    )


def infer_pump_mapping(
    discovery_df: pd.DataFrame,
    extra_equipment: Iterable[Tuple[str, str]] = (),
) -> Dict[str, PumpInference]:
    """
    Returns ``{equipmentId.lower(): PumpInference}`` for every generic
    Discovery pump / pump bank whose own name states no water side.
    *extra_equipment* — ``(dis, type)`` pairs of existing EquipList rows —
    widens the project-wide water-side evidence.
    """
    from utils.new_equip_namer import NewEquipNamer  # local: avoid import cycle

    if discovery_df is None or discovery_df.empty:
        return {}
    cols = discovery_df.columns
    id_col = next((c for c in (DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id") if c in cols), None)
    name_col = next((c for c in DiscoveryCols.EQUIP_ALTS if c in cols), None)
    type_col = next((c for c in (DiscoveryCols.EQUIP_TYPE, "EquipmentType", "equipment_type") if c in cols), None)
    parent_col = "equipmentParentId" if "equipmentParentId" in cols else None
    point_cols = [c for c in ("tisDisplayName", "sourceDisplayName", "metadata_tisDisplayName") if c in cols]
    if not id_col or not name_col:
        return {}

    # ── Per-equipment info ────────────────────────────────────────────────
    info: Dict[str, Dict[str, str]] = {}
    points: Dict[str, List[str]] = {}
    for _, row in discovery_df.iterrows():
        eid = TagBuilder.safe_str(row.get(id_col, "")).lower()
        if not eid:
            continue
        if eid not in info:
            info[eid] = {
                "name": TagBuilder.safe_str(row.get(name_col, "")),
                "type": TagBuilder.safe_str(row.get(type_col, "")) if type_col else "",
                "parent": TagBuilder.safe_str(row.get(parent_col, "")).lower() if parent_col else "",
            }
        for pc in point_cols:
            val = TagBuilder.safe_str(row.get(pc, ""))
            if val:
                points.setdefault(eid, []).append(val)

    def _own_sides(name: str, etype: str) -> Set[str]:
        return TagBuilder.detect_water_sides(name, etype)

    # ── Candidate pumps / banks (generic: no water side in own name) ──────
    pumps: Dict[str, Tuple[str, Optional[int]]] = {}   # id -> (prefix, number)
    banks: Dict[str, Tuple[str, Optional[int], Optional[int]]] = {}  # id -> (prefix, a, b)
    for eid, d in info.items():
        name, etype = d["name"], d["type"]
        if not name or _NOT_WATER_PUMP_RE.search(name) or _AIRSIDE_RE.search(name):
            continue
        if NewEquipNamer._match_known_equip_name_override(name, etype)[0]:
            continue  # explicit site override wins
        is_bank = _is_bank_type(etype, name)
        # A pump whose name states its water side in WATER terms (HW, CHW,
        # 'hot water', HWP…) is named by the generic matcher. A side implied
        # only by plant equipment it sits next to ('Boiler Pump-1', 'Chiller
        # Pump 2', 'Tower Pump') is not — that matcher needs water words — so
        # those pumps are handled here (their own name still gives the side).
        if not is_bank and _own_sides(_PLANT_WORD_RE.sub(" ", name), etype):
            continue  # pump name already states its side — generic matcher handles it
        if is_bank:
            # Pump banks are ALWAYS handled here (the generic matcher never
            # names a 'PumpBank'), whether or not their name states the side.
            m = _BANK_RE.match(name)
            prefix = _norm_prefix(m.group("prefix")) if m else ""
            a = int(m.group("a")) if m and m.group("a") else None
            b = int(m.group("b")) if m and m.group("b") else None
            banks[eid] = (prefix, a, b)
        elif _is_pump_type(etype) or re.search(r"(?<![a-z])pump(?![a-z])", name, re.IGNORECASE):
            m = _PUMP_RE.match(name)
            pumps[eid] = (_norm_prefix(m.group("prefix")) if m else "", int(m.group("n")) if m else None)

    if not pumps and not banks:
        return {}

    # ── Pump -> bank membership ───────────────────────────────────────────
    bank_of: Dict[str, str] = {}
    for pid, (p_prefix, p_num) in pumps.items():
        parent = info[pid]["parent"]
        if parent and parent in banks:
            bank_of[pid] = parent
            continue
        matches = [
            bid for bid, (b_prefix, a, b) in banks.items()
            if a is not None and b is not None and p_num is not None
            and b_prefix == p_prefix and min(a, b) <= p_num <= max(a, b)
        ]
        if len(matches) == 1:
            bank_of[pid] = matches[0]
    members: Dict[str, List[str]] = {}
    for pid, bid in bank_of.items():
        members.setdefault(bid, []).append(pid)

    # ── Project-wide water sides (non-pump waterside equipment) ───────────
    project_sides: Set[str] = set()
    project_evidence: Dict[str, str] = {}
    all_equipment = [(d["name"], d["type"]) for eid, d in info.items() if eid not in pumps and eid not in banks]
    all_equipment += list(extra_equipment)
    for name, etype in all_equipment:
        text = f"{name} {etype}"
        if _AIRSIDE_RE.search(text) or TagBuilder._normalize_for_match(etype) == "loadvalve":
            continue
        if re.search(r"valve|vlv", text, re.IGNORECASE):
            continue
        for side in _own_sides(name, etype):
            project_sides.add(side)
            project_evidence.setdefault(side, name)

    # ── Infer each group's side ───────────────────────────────────────────
    groups: List[Tuple[Optional[str], List[str]]] = [(bid, members.get(bid, [])) for bid in banks]
    groups += [(None, [pid]) for pid in pumps if pid not in bank_of]

    result: Dict[str, PumpInference] = {}
    bank_side: Dict[str, Tuple[str, str]] = {}
    for bid, pids in groups:
        ids = ([bid] if bid else []) + pids
        evidence: Set[str] = set()
        reason = ""
        for eid in ids:
            evidence |= _own_sides(info[eid]["name"], "")
        if len(evidence) == 1:
            reason = "its own name"
        else:
            evidence = set()
            for eid in ids:
                evidence |= _own_sides(" ".join(points.get(eid, [])), "")
            if len(evidence) == 1:
                reason = "its Discovery point names"
        if not reason:
            parent_sides: Set[str] = set()
            for eid in ids:
                parent = info[eid]["parent"]
                hops = 0
                while parent and parent in info and hops < 3:
                    p = info[parent]
                    parent_sides |= _own_sides(p["name"], p["type"])
                    parent = p["parent"]
                    hops += 1
            if len(parent_sides) == 1:
                evidence, reason = parent_sides, "its Discovery parent equipment"
            elif not evidence and not parent_sides and len(project_sides) == 1:
                side = next(iter(project_sides))
                evidence = project_sides
                reason = (
                    f"the project's only water side ({_SIDE_CODES[side][1]}, "
                    f"e.g. '{project_evidence.get(side, '')}')"
                )
            else:
                evidence = evidence | parent_sides

        group_names = [info[i]["name"] for i in ids]
        level = next(
            (lv for lv in (TagBuilder.explicit_loop_level_tag(n) for n in group_names) if lv),
            "plantPrimaryLoop",
        )
        if len(evidence) != 1 or not reason:
            if evidence:
                why = f"conflicting water sides {sorted(evidence)} in its points/parent"
            elif len(project_sides) > 1:
                why = (
                    f"project has several water sides {sorted(project_sides)} and nothing in "
                    "its name, points or parent says which one it serves"
                )
            else:
                why = "no hot/chilled/condenser water evidence in its points, parent or project"
            for eid in ids:
                result[eid] = PumpInference(
                    "", None,
                    f"pump water side could not be determined ({why}) — map manually to "
                    "HOT_W_P / CHILLED_W_P / COOL_W_P per Waterside Mapping Guidelines",
                    is_bank=(eid == bid),
                )
            continue

        side = next(iter(evidence))
        loop_code = _SIDE_CODES[side][0] + _LEVEL_SUFFIX[level]
        side_txt = _SIDE_CODES[side][1]
        for eid in ids:
            if eid == bid:
                continue
            result[eid] = PumpInference(
                f"{loop_code}_P", pumps[eid][1],
                f"generic pump mapped as {side_txt} pump per Waterside Mapping Guidelines — "
                f"water side inferred from {reason}"
                + (f"; staged by pump bank '{info[bid]['name']}'" if bid else "")
                + " — verify",
                bank_id=bid or "",
            )
        if bid:
            bank_side[bid] = (side, reason)

    # ── Pump banks -> project BBAI tank codes (TANK_HOT_W / TANK_COOL_W),
    #    numbered per code by their lowest member pump number ────────────
    by_code: Dict[str, List[Tuple[float, str, str]]] = {}
    for bid, (side, reason) in bank_side.items():
        code = _BANK_CODES.get(side, "")
        if not code:
            result[bid] = PumpInference(
                "", None,
                f"pump bank is on the {_SIDE_CODES[side][1]} side (from {reason}) — no BBAI "
                "pump-bank code defined for that side (only TANK_HOT_W / TANK_COOL_W); map manually",
                is_bank=True,
            )
            continue
        nums = [pumps[p][1] for p in members.get(bid, []) if pumps[p][1] is not None]
        by_code.setdefault(code, []).append((min(nums) if nums else float("inf"), info[bid]["name"], bid))
    for code, entries in by_code.items():
        for n, (_, _, bid) in enumerate(sorted(entries), start=1):
            side, reason = bank_side[bid]
            member_names = ", ".join(sorted(info[p]["name"] for p in members.get(bid, []))) or "none identified"
            result[bid] = PumpInference(
                code, n,
                f"pump bank mapped as {code} ({_SIDE_CODES[side][1]} side inferred from {reason}); "
                f"member pumps: {member_names} — verify",
                is_bank=True,
            )
    return result
