"""
point_group_planner.py — decides what happens to Discovery "point-group"
objects (equipmentType ``BinaryPoints`` / ``Points`` / ``MultiStatePoints`` …).

Such an object is a single loose BMS point whose meaning lives in its OBJECT
name (its only point is usually a generic 'Present Value'), e.g.

    'HW Circulator Pump New Wing UC400'   (a pump that exists nowhere else)
    'HWP New Wing Status UC400'           (the same pump's status)
    'RTU-01 Dehumidification SP BAS'      (a point of the existing RTU-01)
    'HW System Enabled'                   (the hot water plant / loop)
    'Security Lights New Wing UC400'      (lighting — not HVAC)

For every object one decision is made, shared by UnmappedProcessor (point
naming) and EquipListProcessor (equipment rows), via the shared NewEquipNamer:

  ATTACH  the object names an EXISTING unit (equipment id token such as
          'RTU-01' / 'EF-03', a unique unit of the same kind + location, the
          site's single hot/chilled water plant or loop, or the BBAI equip) —
          its points go to that unit.
  CREATE  the object names a physical device (pump, fan, ERV, boiler, …) that
          is NOT on the site — an equipment row is created for it (BB name via
          the namer, e.g. HOT_W_P_05). Several objects for the same device
          (same kind, water side and location words, e.g. 'New Wing') are
          merged into ONE equipment.
  ORPHAN  anything else (lighting / security, airside units that can't be
          pinned down, unrecognised) — left as today: no equipment, flagged.

Never guessed beyond that: an ambiguous match (two candidate units) is an
ORPHAN with the candidates listed by the existing orphan classifier.

A standard point name is derived only from explicit object-name words
(``…Status`` → status key, ``…Start/Stop`` / ``…Command`` → start/stop key)
using the keys this site / flat_Name_Convention actually use; a bare device
name defaults to its start/stop key and is marked for verification.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Set, Tuple

import pandas as pd

from utils.tag_builder import TagBuilder

POINT_GROUP_TYPES: Set[str] = {
    "points", "binarypoints", "multistatepoints", "analogpoints",
    "binaryvalues", "multistatevalues", "analogvalues",
}
_NOT_A_UNIT_TYPES: Set[str] = POINT_GROUP_TYPES | {"vas"}

ACTION_CREATE = "create"
ACTION_ATTACH = "attach"
ACTION_ORPHAN = "orphan"

# Device kinds, tested on normalised text (lower case, punctuation → space).
_KINDS: List[Tuple[str, re.Pattern]] = [
    ("pump", re.compile(r"\bpumps?\b|\bcirculators?\b|\b(?:hwp|chwp|cwp|hhwp|dhwp|chp)\b|\bp \d")),
    ("fan", re.compile(r"\bfans?\b|\b(?:ef|exf|rf|sf|gef|tf)\b")),
    ("erv", re.compile(r"\b(?:erv|hrv)\b")),
    ("boiler", re.compile(r"\bboilers?\b")),
    ("chiller", re.compile(r"\bchillers?\b")),
    ("tower", re.compile(r"\bcooling towers?\b|\bct\b")),
    ("unit_heater", re.compile(r"\b(?:uh|cuh)\b|\bunit heaters?\b")),
    ("airside", re.compile(r"\b(?:rtu|ahu|mau|doas|vav|fcu|uv|scu|bcu)\b")),
]
# Kinds a point-group object may CREATE an equipment for. Airside units are
# never created from a loose point (they always exist as real controllers).
_CREATABLE = {"pump", "fan", "erv", "boiler", "chiller", "tower", "unit_heater"}
_KIND_ASSET_TYPE = {
    "pump": "Pump", "fan": "FAN", "erv": "ERV", "boiler": "Boiler",
    "chiller": "Chiller", "tower": "CoolingTower", "unit_heater": "UnitHeater",
}

_NON_HVAC_RE = re.compile(
    r"light|lighting|lamp|security|door|parking|sign(?:age)?\b|irrigation|camera|cctv|elevator|lift\b|fire alarm",
)
_LIGHTING_RE = re.compile(r"light|lamp|luminaire")
_LIGHTING_CODE = "LIGHTING"
_BBAI_RE = re.compile(r"trane\s*ai|\bbbai\b")
_SYSTEM_RE = re.compile(r"\b(?:system|plant|loop)\b")

# Equipment id tokens like 'RTU-01', 'EF-03', 'UV-13' → ('rtu', 1).
_ID_TOKEN_RE = re.compile(r"(?<![A-Za-z0-9])([A-Za-z]{2,5})[\s\-_]*(\d{1,3})(?![0-9])")
_ID_PREFIX_IGNORE = {"uc", "sc", "pm", "mp", "symbio", "tracer", "ckt", "stg", "room", "rm"}

_CONTROLLER_RE = re.compile(
    r"\b(?:uc\s*\d{3,4}|sc\s*\d{3,4}|pm\s*\d{3,4}|mp\s*\d{3,4}|symbio(?:\s*\d{3,4})?|tracer\w*(?:\s*\d{3,4})?)\b",
)
# Words that never describe WHERE a device is (for same-device merging).
_NON_LOCATION = {
    "pump", "pumps", "circulator", "hwp", "chwp", "cwp", "hhwp", "dhwp", "chp", "fan", "fans", "ef", "exf",
    "rf", "sf", "gef", "tf", "erv", "hrv", "boiler", "boilers", "chiller", "chillers", "tower", "cooling",
    "uh", "cuh", "unit", "heater", "hw", "hot", "water", "chw", "chilled", "cw", "condenser", "hhw", "dhw",
    "status", "sts", "proof", "running", "run", "start", "stop", "ss", "cmd", "command", "output", "enable",
    "enabled", "enab", "on", "off", "alarm", "fail", "failure", "fault", "value", "present", "point",
    "points", "bas", "sp", "setpoint", "set", "the", "of", "and", "uc400", "uc600", "symbio",
    "rtu", "ahu", "mau", "doas", "vav", "fcu", "uv", "scu", "bcu", "vas", "dummy",
}
_AIRSIDE_RANK_RE = [re.compile(r"\b(?:ahu|rtu|mau|doas)\b"), re.compile(r"\b(?:vav|fcu|uv|scu|bcu)\b")]

# Point keys per kind: (words in the object name, candidate keys in preference order)
_POINT_KEY_RULES: Dict[str, List[Tuple[re.Pattern, List[str]]]] = {
    "pump": [
        (re.compile(r"\b(?:status|sts|proof|running|run)\b"), ["P_STS", "PUMP_STS"]),
        (re.compile(r"\b(?:start|stop|ss|cmd|command|output|enable|enab)\b"), ["P_SS", "PUMP_SS"]),
    ],
    "fan": [
        (re.compile(r"\b(?:status|sts|proof|running|run)\b"), ["FAN_STS", "EXHAUST_FAN_STS", "SUP_FAN_STS"]),
        (re.compile(r"\b(?:start|stop|ss|cmd|command|output|enable|enab)\b"), ["FAN_SS", "EXHAUST_FAN_SS", "SUP_FAN_SS"]),
    ],
}
# A bare device name ('HW Circulator Pump New Wing') with a binary point is
# normally the device's start/stop object — used as default, flagged VERIFY.
_DEFAULT_RULE_INDEX = {"pump": 1, "fan": 1}


# ── Point-name construction from an object name (BBAI abbreviations) ─────
_PHRASES: List[Tuple[re.Pattern, str]] = [
    (re.compile(r"\bset ?points?\b"), " sp "),
    (re.compile(r"\bstart ?stop\b|\bs s\b"), " ss "),
    (re.compile(r"\bhot water\b"), " hw "),
    (re.compile(r"\bchilled water\b"), " chw "),
    (re.compile(r"\bout(?:side|door) air\b"), " outside "),
    (re.compile(r"\bdew ?point\b"), " dewpoint "),
    (re.compile(r"\bair ?flow\b"), " airflow "),
]
_WORD_ABBREV: Dict[str, str] = {
    "space": "ROOM", "room": "ROOM", "zone": "ROOM", "pressure": "PRESS", "press": "PRESS",
    "temperature": "TEMP", "temp": "TEMP", "humidity": "HUM", "dehumidification": "DEHUM",
    "dehum": "DEHUM", "humidification": "HUM", "sp": "SP", "enable": "ENAB", "enabled": "ENAB",
    "enab": "ENAB", "status": "STS", "sts": "STS", "command": "CMD", "cmd": "CMD", "alarm": "ALM",
    "failure": "FAIL", "fail": "FAIL", "fault": "FAULT", "override": "OVRD", "ovrd": "OVRD",
    "lights": "LIGHT", "light": "LIGHT", "lighting": "LIGHT", "exterior": "EXT", "interior": "INT",
    "control": "CTRL", "source": "SRC", "economizer": "ECON", "calibration": "CALIB", "hw": "HOT_W",
    "chw": "CHILLED_W", "system": "SYS", "lead": "LEAD", "lag": "LAG", "master": "MASTER",
    "mode": "MODE", "occupancy": "OCC", "occupied": "OCC", "schedule": "SCHED", "airflow": "AF",
    "flow": "FLOW", "total": "TOTAL", "multiplier": "MULT", "level": "LEVEL", "reset": "RESET",
    "low": "LOW", "high": "HI", "supply": "SUP", "return": "RET", "outside": "OUT", "dewpoint": "DWPT",
    "fan": "FAN", "pump": "P", "damper": "DAMP", "valve": "VLV", "speed": "SPD", "heat": "HEAT",
    "heating": "HEAT", "cool": "COOL", "cooling": "COOL", "ss": "SS", "vav": "VAV", "erv": "ERV",
    "active": "ACTIVE", "demand": "DMD", "position": "POS", "power": "POWER", "energy": "ENERGY",
}
_FUNCTION_TOKENS = {"SP", "ENAB", "STS", "CMD", "ALM", "FAIL", "FAULT", "OVRD", "CALIB", "SRC", "CTRL",
                    "MODE", "SS", "RESET", "MULT", "DMD", "POS"}
_MEASURE_TOKENS = {"TEMP", "PRESS", "HUM", "FLOW", "LEVEL", "DWPT", "SPD", "AF", "POWER", "ENERGY", "TOTAL"}


def construct_point_key(object_name: str, object_type: str, known_keys: Set[str]) -> Tuple[str, bool]:
    """
    A BBAI-style point key from a point-group OBJECT name, e.g.
    'Gym Space Pressure set point Symbio 500' -> ROOM_PRESS_SP,
    'Exterior Lighting Override' -> EXT_LIGHT_OVRD,
    'Security Lights New Wing UC400' (binary) -> LIGHT_SS / LIGHT_STS.
    Words without a standard abbreviation (locations such as 'Gym',
    'New Wing') and controller / equipment-id tokens are dropped.
    Returns ``(key, verified)`` — verified when the key exists in
    *known_keys* (flat_Name_Convention / this site's PointList).
    """
    text = _CONTROLLER_RE.sub(" ", _norm(object_name))
    text = re.sub(r"\b[a-z]{2,5} ?\d{1,3}\b", " ", text)  # 'rtu 01', 'ef 03'
    text = re.sub(r"\bbas\b", " ", text)
    for rx, rep in _PHRASES:
        text = rx.sub(rep, text)
    tokens: List[str] = []
    for w in text.split():
        ab = _WORD_ABBREV.get(w)
        if ab and (not tokens or tokens[-1] != ab):
            tokens.append(ab)
    if not tokens:
        return "", False
    ot = (object_type or "").upper()
    if tokens[-1] not in _FUNCTION_TOKENS and tokens[-1] not in _MEASURE_TOKENS:
        if ot.startswith("B"):
            tokens.append("STS" if ot.startswith("BI") else "SS")
        elif ot.startswith("M"):
            tokens.append("MODE")
    key = "_".join(tokens)
    if key in known_keys:
        return key, True
    # Close variants that exist in the standard: '<KEY>_CMD', or without a
    # leading descriptor ('MASTER_OVRD' -> no; only keys of 2+ tokens).
    for cand in (f"{key}_CMD", f"ROOM_{key}"):
        if cand in known_keys:
            return cand, True
    for i in range(1, len(tokens) - 1):
        cand = "_".join(tokens[i:])
        if cand in known_keys:
            return cand, True
    return key, False


def _norm(text: object) -> str:
    s = TagBuilder.safe_str(text).lower()
    s = re.sub(r"[_\-/:()%.,\[\]]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _kinds(text: str) -> Set[str]:
    t = _norm(text)
    return {k for k, rx in _KINDS if rx.search(t)}


def _primary_kind(text: str) -> str:
    t = _norm(text)
    for k, rx in _KINDS:
        if rx.search(t):
            return k
    return ""


def _id_tokens(text: str) -> Set[Tuple[str, int]]:
    out: Set[Tuple[str, int]] = set()
    for m in _ID_TOKEN_RE.finditer(TagBuilder.safe_str(text)):
        prefix = m.group(1).lower()
        if prefix in _ID_PREFIX_IGNORE:
            continue
        out.add((prefix, int(m.group(2))))
    return out


def _location(text: str) -> Set[str]:
    t = _CONTROLLER_RE.sub(" ", _norm(text))
    return {
        w for w in t.split()
        if len(w) > 1 and not w.isdigit() and w not in _NON_LOCATION
    }


@dataclass
class PointGroupDecision:
    action: str
    disc_id: str                  # this object's Discovery equipmentId (lower case)
    object_name: str
    object_type: str = ""
    kind: str = ""
    code: str = ""                # CREATE: BB Equip Abbreviation (e.g. HOT_W_P)
    equip_name: str = ""          # target equip dis (filled lazily for Discovery targets)
    equip_list_id: str = ""       # existing EquipList row id, when known
    target_disc_id: str = ""      # Discovery equipmentId whose equip the points belong to
    target_type: str = ""
    target_raw_name: str = ""
    primary: bool = False         # CREATE: the object the equipment row is built from
    members: List[str] = field(default_factory=list)  # CREATE: every merged object name
    point_key: str = ""
    point_key_verify: bool = False
    reason: str = ""
    bbai: bool = False            # Trane AI / BBAI control object
    suggested_code: str = ""      # BBAI code that would match (suggestion only)


@dataclass
class _Unit:
    dis: str                      # EquipList dis, or '' for Discovery-only equipment
    equip_id: str
    ctrl: str
    disc_name: str
    etype: str

    @property
    def text(self) -> str:
        return f"{self.dis} {self.disc_name} {self.etype}"

    @property
    def label(self) -> str:
        return self.dis or self.disc_name


class PointGroupPlanner:
    """Build once per site with :meth:`build`; then query with :meth:`get`."""

    def __init__(self) -> None:
        self.decisions: Dict[str, PointGroupDecision] = {}

    def get(self, disc_id: str) -> Optional[PointGroupDecision]:
        return self.decisions.get(TagBuilder.safe_str(disc_id).lower())

    # ─────────────────────────────────────────────────────────────────────

    @classmethod
    def build(
        cls,
        discovery_df: pd.DataFrame,
        equip_list_df: pd.DataFrame,
        ctrl_to_equip: Dict[str, Tuple[str, str]],
        namer,
        known_point_keys: Iterable[str] = (),
    ) -> "PointGroupPlanner":
        """
        *ctrl_to_equip*: ``{Discovery equipmentId.lower(): (EquipList id, dis)}``
        for equipment already in EquipList (PointList controllerId join).
        *known_point_keys*: point keys this site / flat_Name_Convention use.
        """
        plan = cls()
        if discovery_df is None or discovery_df.empty or "equipmentId" not in discovery_df.columns:
            return plan
        keys = {k.strip().upper() for k in known_point_keys if k}
        cols = [c for c in ("equipmentId", "equipmentName", "equipmentType") if c in discovery_df.columns]
        objs = discovery_df[cols].drop_duplicates("equipmentId")

        units = cls._site_units(objs, equip_list_df, ctrl_to_equip)
        groups: Dict[Tuple, List[PointGroupDecision]] = {}

        for _, r in objs.iterrows():
            disc_id = TagBuilder.safe_str(r.get("equipmentId", "")).lower()
            name = TagBuilder.safe_str(r.get("equipmentName", ""))
            etype = TagBuilder.safe_str(r.get("equipmentType", ""))
            if not disc_id or TagBuilder._normalize_for_match(etype) not in POINT_GROUP_TYPES:
                continue
            dec = plan._decide(disc_id, name, etype, units, namer)
            plan.decisions[disc_id] = dec
            dec.point_key, dec.point_key_verify = cls._point_key(dec.kind, name, keys)
            if dec.bbai and dec.action == ACTION_ATTACH:
                continue  # Trane AI control objects belong under the BBAI equip (BBAI standard)
            # Every other object is its OWN equipment (the user decides the
            # final name / whether to merge it) — the decision above is kept
            # only as a suggestion in ReviewNotes / ValidationNotes.
            cls._as_separate_equip(dec, namer)
            if dec.suggested_code:
                groups.setdefault((dec.suggested_code, frozenset(_location(name))), []).append(dec)

        # Same physical device exposed as several objects: suggest, never merge.
        for members in groups.values():
            if len(members) < 2:
                continue
            for m in members:
                others = ", ".join(f"'{o.object_name}'" for o in members if o is not m)
                m.reason += f"; looks like the same device as {others} — merge if so"

        plan._register_with_namer(namer)
        return plan

    @staticmethod
    def _as_separate_equip(dec: PointGroupDecision, namer) -> None:
        if dec.action == ACTION_ATTACH:
            label = dec.equip_name or dec.target_raw_name
            hint = f"possibly a point of existing equipment '{label}' ({dec.reason}) — merge into it if so"
        else:
            hint = dec.reason
        # Point-group objects are generic points, not real equipment: never
        # given a BBAI equipment code — the raw Discovery name is kept (flagged,
        # listed last) and a matching code is only suggested.
        code, _ = namer._match_known_equip_name_override(dec.object_name, dec.object_type)
        code = code or TagBuilder.match_equip_abbreviation(dec.object_type, namer.abbreviations, dec.object_name)
        dec.action = ACTION_CREATE
        dec.primary = True
        dec.members = [dec.object_name]
        dec.suggested_code = code or ""
        dec.code = ""
        dec.equip_name = dec.equip_list_id = ""
        dec.target_disc_id, dec.target_type, dec.target_raw_name = dec.disc_id, dec.object_type, dec.object_name
        code_hint = f" (BBAI code {code} would match)" if code else ""
        dec.reason = (
            f"separate equipment from Discovery point-group object — raw name kept{code_hint}; rename / "
            f"merge as needed; suggestion: {hint}"
        )

    # ─────────────────────────────────────────────────────────────────────

    @staticmethod
    def _site_units(
        objs: pd.DataFrame, equip_list_df: pd.DataFrame, ctrl_to_equip: Dict[str, Tuple[str, str]],
    ) -> List[_Unit]:
        disc_name = {
            TagBuilder.safe_str(r.get("equipmentId", "")).lower(): (
                TagBuilder.safe_str(r.get("equipmentName", "")), TagBuilder.safe_str(r.get("equipmentType", ""))
            )
            for _, r in objs.iterrows()
        }
        id_to_ctrl = {eid: ctrl for ctrl, (eid, _d) in ctrl_to_equip.items()}
        units: List[_Unit] = []
        listed_tokens: Set[Tuple[str, int]] = set()
        if equip_list_df is not None and not equip_list_df.empty:
            dis_c = next((c for c in equip_list_df.columns if c.lower() == "dis"), None)
            id_c = next((c for c in equip_list_df.columns if c.lower() == "id"), None)
            type_c = next((c for c in equip_list_df.columns if c.lower() in ("asset_type", "equipment_type")), None)
            if dis_c and id_c:
                for _, r in equip_list_df.iterrows():
                    dis = TagBuilder.safe_str(r.get(dis_c, ""))
                    eid = TagBuilder.normalize_id(r.get(id_c, ""))
                    if not dis or not eid:
                        continue
                    ctrl = id_to_ctrl.get(eid, "")
                    dname, dtype = disc_name.get(ctrl, ("", ""))
                    etype = TagBuilder.safe_str(r.get(type_c, "")) if type_c else ""
                    u = _Unit(dis, eid, ctrl, dname, etype or dtype)
                    units.append(u)
                    listed_tokens |= _id_tokens(u.text)
        listed_ctrls = {u.ctrl for u in units if u.ctrl}
        for ctrl, (name, etype) in disc_name.items():
            if ctrl in listed_ctrls or TagBuilder._normalize_for_match(etype) in _NOT_A_UNIT_TYPES:
                continue
            u = _Unit("", "", ctrl, name, etype)
            toks = _id_tokens(u.text)
            if toks and toks <= listed_tokens:
                continue  # same unit as an EquipList row that has no controllerId yet
            units.append(u)
        return [u for u in units if TagBuilder._normalize_for_match(u.etype) not in _NOT_A_UNIT_TYPES]

    def _decide(self, disc_id: str, name: str, etype: str, units: List[_Unit], namer) -> PointGroupDecision:
        """Every object ends up on an equipment: lighting → site LIGHTING equip,
        otherwise the core decision, then the fallback for anything left over."""
        text = _norm(name)
        if _LIGHTING_RE.search(text):
            dec = PointGroupDecision(ACTION_ORPHAN, disc_id, name, etype, kind="lighting")
            dec.reason = f"lighting point (non-HVAC) — Equipment Master code {_LIGHTING_CODE}"
            return dec
        dec = self._decide_core(disc_id, name, etype, units, namer)
        if dec.action == ACTION_ORPHAN:
            dec = self._fallback(dec, units)
        return dec

    @staticmethod
    def _fallback(dec: PointGroupDecision, units: List[_Unit]) -> PointGroupDecision:
        """
        No equipment identified by the core rules. Prefer the airside unit whose
        name best matches the object's location words (e.g. 'Gym Space Pressure
        set point' → the RTU named 'RTU-4 Gym'); otherwise park the point under
        the site's BBAI equip. Both are marked VERIFY in the notes.
        """
        why_core = dec.reason
        want = _location(dec.object_name)

        def finish(u: _Unit, how: str) -> PointGroupDecision:
            dec.action = ACTION_ATTACH
            dec.equip_name, dec.equip_list_id = u.dis, u.equip_id
            if not u.dis:
                dec.target_disc_id, dec.target_type, dec.target_raw_name = u.ctrl, u.etype, u.disc_name
            dec.reason = f"{how} — VERIFY ({why_core})"
            return dec

        if want:
            scored = []
            for u in units:
                t = _norm(u.text)
                rank = next((i for i, rx in enumerate(_AIRSIDE_RANK_RE) if rx.search(t)), None)
                if rank is None and "fan" not in _kinds(u.text):
                    continue
                uloc = _location(u.text)
                hit = want & uloc
                if hit:
                    scored.append((rank if rank is not None else 2, -len(hit) / max(1, len(uloc)), u))
            if scored:
                scored.sort(key=lambda x: (x[0], x[1]))
                best = scored[0]
                if len(scored) == 1 or (scored[1][0], scored[1][1]) != (best[0], best[1]):
                    hit = " ".join(sorted(want & _location(best[2].text)))
                    return finish(best[2], f"assigned to '{best[2].label}', best name match on '{hit}'")
        bbai = [u for u in units if u.dis.upper().startswith("BBAI")]
        if len(bbai) == 1:
            return finish(bbai[0], "no owning equipment identifiable — parked under the site BBAI equip")
        return dec

    def _decide_core(self, disc_id: str, name: str, etype: str, units: List[_Unit], namer) -> PointGroupDecision:
        dec = PointGroupDecision(ACTION_ORPHAN, disc_id, name, etype, kind=_primary_kind(name))
        text = _norm(name)

        def attach(u: _Unit, why: str) -> PointGroupDecision:
            dec.action = ACTION_ATTACH
            dec.equip_name, dec.equip_list_id = u.dis, u.equip_id
            if not u.dis:  # Discovery equipment that will be rescued
                dec.target_disc_id, dec.target_type, dec.target_raw_name = u.ctrl, u.etype, u.disc_name
            dec.reason = f"point of existing equipment '{u.label}' ({why})"
            return dec

        if _NON_HVAC_RE.search(text):
            dec.reason = "non-HVAC (lighting / security) point"
            return dec

        if _BBAI_RE.search(text):
            dec.bbai = True
            bbai = [u for u in units if u.dis.upper().startswith("BBAI")]
            if len(bbai) == 1:
                return attach(bbai[0], "Trane AI / BBAI control object")
            dec.reason = "BBAI control object but no single BBAI equip"
            return dec

        # 1. Explicit equipment id token ('RTU-01', 'EF-03') naming a site unit.
        toks = _id_tokens(name)
        if toks:
            cands = [u for u in units if toks & _id_tokens(u.text)]
            if len(cands) > 1 and dec.kind:
                same_kind = [u for u in cands if dec.kind in _kinds(u.text)]
                cands = same_kind or cands
            if len(cands) == 1:
                tok = sorted(toks)[0]
                return attach(cands[0], f"name contains its id '{tok[0].upper()}-{tok[1]:02d}'")
            if len(cands) > 1:
                dec.reason = "several units match its id: " + ", ".join(u.label for u in cands[:4])
                return dec

        # 2. Plant / loop level ('HW System Enabled').
        sides = TagBuilder.detect_water_sides(name, "")
        if not dec.kind and sides and _SYSTEM_RE.search(text):
            plants = [u for u in units if re.search(r"\bplant\b", _norm(u.text))
                      and TagBuilder.detect_water_sides(u.text, u.etype) & sides]
            loops = [u for u in units if re.match(r"^(hot|chilled|cool)_w(_(sec|ter|dom))?(_\d+)?$", u.dis.lower())
                     and TagBuilder.detect_water_sides(u.dis, u.etype) & sides]
            for pool, what in ((plants, "plant"), (loops, "loop")):
                if len(pool) == 1:
                    return attach(pool[0], f"site's only {'/'.join(sorted(sides))} water {what}")
            dec.reason = "system-level water point, but no single plant / loop to attach it to"
            return dec

        if not dec.kind:
            dec.reason = "object name does not identify a device"
            return dec

        # 3. Device kind (+ location words) against the site's units of that kind.
        loc = _location(name)
        same_kind = [u for u in units if dec.kind in _kinds(u.text)]
        if sides and dec.kind in ("pump", "boiler", "chiller", "tower"):
            same_kind = [u for u in same_kind
                         if not TagBuilder.detect_water_sides(u.text, u.etype)
                         or TagBuilder.detect_water_sides(u.text, u.etype) & sides]
        if loc:
            near = [u for u in same_kind if loc & _location(u.text)]
            if len(near) == 1:
                return attach(near[0], f"same {dec.kind} at '{' '.join(sorted(loc & _location(near[0].text)))}'")
            if len(near) > 1:
                dec.reason = f"several {dec.kind}s match: " + ", ".join(u.label for u in near[:4])
                return dec
        elif len(same_kind) == 1 and dec.kind not in ("pump", "fan"):
            return attach(same_kind[0], f"site's only {dec.kind}")

        if dec.kind not in _CREATABLE:
            dec.reason = f"{dec.kind} point that matches no single unit on the site"
            return dec

        code, _ = namer._match_known_equip_name_override(name, etype)
        code = code or TagBuilder.match_equip_abbreviation(etype, namer.abbreviations, name)
        if not code:
            dec.reason = f"{dec.kind} with no Equipment Master code"
            return dec
        dec.action = ACTION_CREATE
        dec.code = code
        where = f" at '{' '.join(sorted(loc))}'" if loc else ""
        dec.reason = (
            f"{dec.kind}{where} not found among this site's equipment — equipment created from "
            f"Discovery point-group object"
            + ("" if loc else " (verify it is not one of the existing "
                               f"{dec.kind}s: {', '.join(u.label for u in same_kind[:4]) or 'none'})")
        )
        return dec

    @staticmethod
    def _point_key(kind: str, name: str, known: Set[str]) -> Tuple[str, bool]:
        rules = _POINT_KEY_RULES.get(kind)
        if not rules:
            return "", False
        text = _norm(name)

        def first_known(cands: List[str]) -> str:
            return next((c for c in cands if c in known), "")

        for rx, cands in rules:
            if rx.search(text):
                return first_known(cands), False
        default = rules[_DEFAULT_RULE_INDEX[kind]][1]
        key = first_known(default)
        return key, bool(key)

    def _register_with_namer(self, namer) -> None:
        for dec in self.decisions.values():
            if dec.action == ACTION_CREATE and dec.primary and not dec.code:
                # Raw Discovery name for both the equip row and its points' dis.
                namer.set_fixed_name(dec.disc_id, dec.object_name.strip())
                continue
            if dec.action == ACTION_ATTACH and dec.equip_list_id:
                namer.set_fixed_name(dec.disc_id, dec.equip_name)
            elif dec.target_disc_id and dec.target_disc_id != dec.disc_id:
                namer.set_alias(dec.disc_id, dec.target_disc_id, dec.target_type, dec.target_raw_name)

    def equip_name(self, dec: PointGroupDecision, namer) -> str:
        """Target equipment dis for *dec* (resolved through the shared namer)."""
        if dec.equip_name:
            return dec.equip_name
        if dec.action == ACTION_ORPHAN:
            return ""
        tid = dec.target_disc_id or dec.disc_id
        ttype = dec.target_type or dec.object_type
        tname = dec.target_raw_name or dec.object_name
        return namer.resolve(tid, ttype, tname)[0]

    def summary(self) -> Dict[str, int]:
        out = {ACTION_CREATE: 0, ACTION_ATTACH: 0, ACTION_ORPHAN: 0}
        for d in self.decisions.values():
            out[d.action] += 1
        return out
