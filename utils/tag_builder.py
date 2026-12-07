"""
tag_builder.py — Utilities for constructing and normalising Haystack tag sets.

All tag-manipulation logic is concentrated here so that processors stay
focused on business rules and never duplicate string-wrangling code.
"""
from __future__ import annotations

import re
from typing import Dict, List, Optional, Set, Tuple

import pandas as pd

# BBAI water-loop codes (number suffix already stripped), per the Waterside
# Mapping Guidelines: HOT_W / HOT_W_SEC / HOT_W_TER / HOT_W_DOM,
# CHILLED_W[_SEC|_TER], COOL_W[_SEC|_TER] (COOL_W = condenser water loop).
_BBAI_LOOP_CODE_RE = re.compile(r"^(hot|chilled|cool)_w(_(sec|ter|dom))?$")


class TagBuilder:
    """Static helpers for working with Haystack tag strings."""

    _SEP_RE = re.compile(r"[,\s]+")
    _lookup_tags_cache: Dict[Tuple[int, str, str], str] = {}

    # ─── Core normalisation ───────────────────────────────────────────────────

    @staticmethod
    def normalize(raw: Optional[str]) -> str:
        """
        Strip whitespace, collapse duplicate/extra spaces, remove duplicate
        tags (case-insensitive), and return a comma-separated tag string.

        Haystack tags are case-sensitive (e.g. ``minVal``, ``maxVal``,
        ``spaceRef``) so the original casing of each tag is preserved —
        only the comparison used for de-duplication is case-insensitive,
        keeping the first-seen casing.

        Examples
        --------
        >>> TagBuilder.normalize("  AHU  Cooling  ahu ")
        'AHU,Cooling'
        """
        if not raw or not isinstance(raw, str):
            return ""
        tags: List[str] = []
        seen: set = set()
        for t in TagBuilder._SEP_RE.split(raw.strip()):
            t = t.strip()
            key = t.lower()
            if t and key not in seen:
                seen.add(key)
                tags.append(t)
        return ",".join(tags)

    @staticmethod
    def merge(*tag_sets: Optional[str]) -> str:
        """
        Merge any number of raw tag strings; de-duplication is case-insensitive
        but the original casing of each tag is preserved.

        Examples
        --------
        >>> TagBuilder.merge("ahu cooling", "equip cooling")
        'ahu,cooling,equip'
        """
        all_tags: List[str] = []
        seen: set = set()
        for ts in tag_sets:
            if not ts:
                continue
            for t in TagBuilder._SEP_RE.split(ts.strip()):
                t = t.strip()
                key = t.lower()
                if t and key not in seen:
                    seen.add(key)
                    all_tags.append(t)
        return ",".join(all_tags)

    @staticmethod
    def merge_preserving_existing(
        existing: List[str], new: List[str]
    ) -> Tuple[List[str], bool]:
        """
        Merge *new* tags onto *existing*, never overwriting an existing tag.

        For ``key:value`` tags, only the key (text before the first ``:``,
        case-insensitive) is compared — if that key is already present in
        *existing* (regardless of its value), the corresponding tag from
        *new* is skipped rather than added as a duplicate/conflicting key.
        Plain tags (no ``:``) are compared by their full case-insensitive
        text. Order of *existing* is preserved; genuinely missing tags from
        *new* are appended at the end.

        Returns
        -------
        (merged_tags, changed)
        """
        existing_keys = {t.split(":")[0].strip().lower() for t in existing if t.strip()}
        merged = list(existing)
        changed = False
        for t in new:
            t = t.strip()
            if not t:
                continue
            key = t.split(":")[0].strip().lower()
            if key in existing_keys:
                continue
            merged.append(t)
            existing_keys.add(key)
            changed = True
        return merged, changed

    # ─── Key construction ─────────────────────────────────────────────────────

    @staticmethod
    def split_camel_words(tag: str) -> List[str]:
        """
        Split a camelCase Haystack tag name into lowercase words, e.g.
        ``'hotWaterReheat'`` -> ``['hot', 'water', 'reheat']``. Used to score
        a tag against free-text point names/values without a hand-curated
        keyword dictionary per tag.
        """
        if not tag:
            return []
        words = re.findall(r"[A-Z]?[a-z0-9]+", tag.strip())
        return [w.lower() for w in words if w]

    @staticmethod
    def build_search_key(*parts: Optional[str]) -> str:
        """
        Join non-empty parts with '-' to form the lookup key used in
        flat_Name_Convention searches.

        Examples
        --------
        >>> TagBuilder.build_search_key("TBP", "AHU-1", "ZoneTemp", "AV", "degF")
        'TBP-AHU-1-ZoneTemp-AV-degF'
        """
        return "-".join(p.strip() for p in parts if p and p.strip())

    @staticmethod
    def build_point_naming(prefix: str, equip_name: str, point_dis: str,
                           object_type: str, unit: str) -> str:
        """
        Build a standardised point naming string in the format
        ``<prefix-100>-equipName-pointDisName-objectType-unit``.
        """
        parts: List[str] = []
        if prefix:
            parts.append(f"{prefix.strip()}-100")
        for val in (equip_name, point_dis, object_type, unit):
            if val and val.strip():
                parts.append(val.strip())
        return "-".join(parts)

    @staticmethod
    def _normalize_for_match(text: str) -> str:
        """Lowercase and strip all non-alphanumeric characters for fuzzy comparison."""
        return re.sub(r"[^a-z0-9]", "", text.lower()) if text else ""

    @staticmethod
    def expand_equip_abbreviations(raw_abbreviations: List[str]) -> List[str]:
        """
        Some Equipment Master rows encode multiple codes in one cell, e.g.
        ``'PUMPS(CHIILLED_W_P, COOL_W_P, HOT_W_P)'``. Expand these into the
        individual clean sub-codes; the raw parenthetical cell itself is
        discarded since it isn't a usable equipment name/abbreviation.
        """
        expanded: List[str] = []
        seen: set = set()
        for raw in raw_abbreviations:
            raw = raw.strip()
            if not raw:
                continue
            m = re.search(r"\(([^)]+)\)", raw)
            if m:
                for part in m.group(1).split(","):
                    part = TagBuilder._fix_known_code_typos(part.strip())
                    if part and part.lower() not in seen:
                        expanded.append(part)
                        seen.add(part.lower())
                continue
            raw = TagBuilder._fix_known_code_typos(raw)
            if raw.lower() not in seen:
                expanded.append(raw)
                seen.add(raw.lower())
        return expanded

    # Common real-world BMS shorthand for HVAC equipment, expanded to full
    # canonical words before token-overlap comparison (e.g. 'CHWP' ->
    # 'chilled water pump'). Used as a FALLBACK tier in
    # ``match_equip_abbreviation`` — only tried when the existing exact/
    # substring tiers find nothing, so it's purely additive.
    _HVAC_ABBREV_EXPANSIONS: Dict[str, str] = {
        "chwp": "chilled water pump", "chw": "chilled water",
        "chws": "chilled water", "chwr": "chilled water",
        "cwp": "condenser water pump", "cw": "condenser water",
        "cws": "condenser water", "cwr": "condenser water",
        "cdwp": "condenser water pump", "cdw": "condenser water",
        "cdws": "condenser water", "cdwr": "condenser water",
        "hwp": "hot water pump", "hw": "hot water",
        "hws": "hot water", "hwr": "hot water",
        "ct": "cooling tower", "cts": "cooling tower", "ctc": "cooling tower",
        "hx": "heat exchanger", "hex": "heat exchanger",
        "chlr": "chiller", "cond": "condenser water",
        # NOTE: deliberately NO 'cp' entry — 'CP' is too overloaded in real
        # BMS data (Condensate Pump, Control Point, Chiller Plant...) to
        # safely auto-expand from the type field alone; see the narrower
        # 'chiller'+'plant' phrase-level inference below instead, which
        # only fires when the equipment's own name genuinely says so.
    }
    # Aliases for individual underscore-separated segments of a BB Equip
    # Abbreviation code itself (e.g. 'CHIILLED_W_P' -> ['chiilled','w','p']
    # -> ['chilled','water','pump']) — 'chiilled' is a known recurring typo
    # in Trane's own reference files (same spelling appears in both the
    # Equipment Master and the Chiller Plant reference's BB System Names).
    _BB_CODE_SEGMENT_ALIASES: Dict[str, str] = {
        "chiilled": "chilled", "cool": "condenser", "w": "water", "p": "pump",
    }
    # Known MISSPELLED words within Equipment Master BB Equip Abbreviation
    # codes — corrected in the code text itself (not just for matching) so
    # the typo never reaches the generated equipment name (e.g. output
    # 'CHILLED_W_P_01', never the source cell's 'CHIILLED_W_P_01').
    _CODE_SPELLING_FIXES: Dict[str, str] = {
        "chiilled": "chilled",
    }
    # Discovery 'equipmentType' values that are sub-components, NEVER
    # top-level equipment of their own — 'PumpBank' (multi-pump group),
    # 'LoadValve' (a valve, e.g. real-world 'HW Valves - VAV 1-58').
    # Confirmed from real Discovery exports to otherwise reach the
    # permissive name-based fallback and manufacture a bogus new equipment
    # (e.g. 'CHILLED_W_NN') from an unrelated component's display name.
    # NOTE: 'DL' is deliberately NOT in this list — unlike the above, it's
    # genuinely ambiguous (can mean a real 'Distribution Loop' equipment,
    # e.g. 'CHW Distribution Loop' -> CHILLED_W, or a non-equipment
    # data/point-grouping label, e.g. 'System HW Valves' -> no match) —
    # the equipment NAME's own tokens (chilled-water vs. hot-water in these
    # two examples) already correctly discriminate between them without
    # needing a blanket type-level exclusion.
    _NON_TOP_LEVEL_EQUIPMENT_TYPES: Set[str] = {"pumpbank", "loadvalve"}

    # Discovery often types supply, return and exhaust fans alike as a
    # generic 'FAN'. The substring tier in ``_best_abbrev_match`` then picks
    # the LONGEST code containing 'fan' (EXHAUST_FAN beats RET_FAN), so every
    # return fan became an exhaust fan (e.g. 'UC400-4 RF-21 Cafeteria' ->
    # EXHAUST_FAN_18). For these types the fan's role is read from its own
    # name instead (see ``_fan_role_code``).
    _GENERIC_FAN_TYPES: Set[str] = {"fan", "fans"}
    # Name tokens (instance digits stripped) that state a fan's role, mapped
    # to the Equipment Master codes tried for that role, in order.
    _FAN_ROLE_TOKENS: Dict[str, Tuple[Set[str], Tuple[str, ...]]] = {
        "return": ({"rf", "return", "ret"}, ("RET_FAN", "RETURN_FAN")),
        "exhaust": ({"ef", "exhaust", "exh"}, ("EXHAUST_FAN",)),
        "supply": ({"sf", "supply", "sup"}, ("SUPPLY_FAN", "SUP_FAN")),
    }

    @classmethod
    def _fan_role_code(cls, equipment_name: str, abbreviations: List[str]) -> str:
        """
        BB code for a generically-typed fan from the role its name states
        (``'RF-21 ...'`` / ``'Return Fan 2'`` -> RET_FAN, ``'EF-3'`` ->
        EXHAUST_FAN, ``'SF-1'`` -> SUPPLY_FAN). Returns '' when the name
        states no role, states more than one, or the role's code is not in
        *abbreviations* — the caller then falls back to its normal matching.
        """
        if not equipment_name:
            return ""
        tokens = {
            re.sub(r"\d+$", "", t)
            for t in re.split(r"[^a-z0-9]+", equipment_name.lower())
            if t
        }
        roles = [role for role, (words, _) in cls._FAN_ROLE_TOKENS.items() if tokens & words]
        if len(roles) != 1:
            return ""
        by_norm = {cls._normalize_for_match(a): a.strip() for a in abbreviations if a and a.strip()}
        for code in cls._FAN_ROLE_TOKENS[roles[0]][1]:
            match = by_norm.get(cls._normalize_for_match(code))
            if match:
                return match
        return ""

    @classmethod
    def _fix_known_code_typos(cls, code: str) -> str:
        """Correct known misspelled words in a BB Equip Abbreviation code, preserving case style."""
        def repl(m: "re.Match[str]") -> str:
            word = m.group(0)
            fixed = cls._CODE_SPELLING_FIXES.get(word.lower())
            if not fixed:
                return word
            return fixed.upper() if word.isupper() else fixed
        return re.sub(r"[A-Za-z]+", repl, code)

    @staticmethod
    def _stem(word: str) -> str:
        """Light plural stem — strips a trailing 's' from words longer than 3 chars."""
        return word[:-1] if word.endswith("s") and len(word) > 3 else word

    @classmethod
    def _expand_candidate_tokens(cls, text: str) -> set:
        """Tokenize + expand known HVAC abbreviations + light plural-stem."""
        tokens: set = set()
        for raw_tok in re.split(r"[^a-z0-9]+", (text or "").lower()):
            if not raw_tok:
                continue
            # Instance numbers are often glued directly onto the abbreviation
            # with no separator (e.g. 'CHWP2' rather than 'CHWP 2') — strip a
            # trailing digit run before the expansion lookup so it still
            # resolves to the same abbreviation key.
            bare_tok = re.sub(r"\d+$", "", raw_tok)
            expansion = cls._HVAC_ABBREV_EXPANSIONS.get(raw_tok) or cls._HVAC_ABBREV_EXPANSIONS.get(bare_tok)
            if expansion:
                tokens.update(expansion.split())
            else:
                tokens.add(cls._stem(raw_tok))
        # 'Chiller Plant' / 'Chilled Plant' / 'Central Plant' are complete
        # phrases synonymous with 'Chilled Water Plant' — but this
        # inference only fires when BOTH words are genuinely present
        # together (never from a bare abbreviation like 'CP' alone, which
        # is too ambiguous — Condensate Pump, Control Point, etc. — to
        # safely assume Chiller Plant).
        if "plant" in tokens and ("chiller" in tokens or "chilled" in tokens or "central" in tokens):
            tokens.add("water")
            tokens.add("chilled")
        return tokens

    @classmethod
    def _expand_bb_code_tokens(cls, abbr: str) -> set:
        """Split a BB Equip Abbreviation code into aliased, stemmed word tokens."""
        segments = [s for s in re.split(r"[^a-z0-9]+", (abbr or "").lower()) if s]
        # A single-segment code (e.g. 'CT', 'CHWP') is itself a known HVAC
        # shorthand — expand it the same way candidate text is expanded, so
        # it can match full-word candidates (e.g. 'CT' vs a 'Cooling Tower'
        # labelled equipment), not just other shorthand.
        if len(segments) == 1:
            expansion = cls._HVAC_ABBREV_EXPANSIONS.get(segments[0])
            if expansion:
                return set(expansion.split())
        tokens: set = set()
        for seg in segments:
            tokens.add(cls._stem(cls._BB_CODE_SEGMENT_ALIASES.get(seg, seg)))
        return tokens

    @classmethod
    def _token_overlap_abbrev_match(
        cls, candidate: str, abbreviations: List[str], min_tokens: int = 1
    ) -> str:
        """
        Fallback abbreviation match via HVAC-abbreviation-expanded token
        overlap — handles real-world shorthand (e.g. 'Primary CHWP 1',
        'CWP-1', 'Hot Water Pump') that the exact/substring tiers above miss
        entirely, e.g. against a multi-code cell like 'PUMPS(CHIILLED_W_P,
        COOL_W_P, HOT_W_P)' once expanded. A code only qualifies when ALL of
        its own aliased word tokens are present in the candidate's expanded
        tokens; the most specific (most tokens) qualifying code wins.
        ``min_tokens`` excludes single-word codes (e.g. 'VAV', 'CT') whose
        one token could trivially appear embedded in unrelated text (e.g. a
        sub-component valve literally named '... VAV 1-58') — callers that
        risk matching against a less-trustworthy signal (like a component's
        display name) should raise this to 2+.
        """
        candidate_tokens = cls._expand_candidate_tokens(candidate)
        if not candidate_tokens:
            return ""
        best = ""
        best_len = 0
        for abbr in abbreviations:
            abbr = abbr.strip()
            if not abbr:
                continue
            bb_tokens = cls._expand_bb_code_tokens(abbr)
            if not bb_tokens or len(bb_tokens) < min_tokens or not bb_tokens.issubset(candidate_tokens):
                continue
            if len(bb_tokens) > best_len:
                best = abbr
                best_len = len(bb_tokens)
        return best

    @staticmethod
    def _best_abbrev_match(
        candidate: str, abbreviations: List[str], allow_short_token: bool
    ) -> str:
        """Return the longest BB Equip Abbreviation matching *candidate*, or ''."""
        if not candidate:
            return ""
        norm_candidate = TagBuilder._normalize_for_match(candidate)
        if not norm_candidate:
            return ""
        tokens = set(re.split(r"[^a-z0-9]+", candidate.lower()))

        best = ""
        best_norm_len = 0
        for abbr in abbreviations:
            a_lower = abbr.strip().lower()
            if not a_lower:
                continue
            norm_abbr = TagBuilder._normalize_for_match(abbr)
            if not norm_abbr:
                continue
            short_token_match = allow_short_token and a_lower in tokens
            long_match = len(norm_abbr) >= 4 and (
                a_lower in tokens or norm_abbr in norm_candidate or norm_candidate in norm_abbr
            )
            if (norm_abbr == norm_candidate or short_token_match or long_match) and len(norm_abbr) > best_norm_len:
                best = abbr.strip()
                best_norm_len = len(norm_abbr)
        return best

    @staticmethod
    def match_equip_abbreviation(
        equipment_type: str, abbreviations: List[str], equipment_name: str = ""
    ) -> str:
        """
        Match a raw Discovery ``equipmentType`` (e.g. ``'VAV-BOX'``) against
        canonical BB Equip Abbreviations from Equipment Master (e.g.
        ``'VAV'``, ``'EXHAUST_FAN'``), tolerating case/plural/spacing
        differences.

        The equipment's own display ``equipment_name`` is only tried as a
        fallback when ``equipment_type`` is blank — a *present but
        unmatched* type (e.g. ``'LoadValve'``, ``'PumpBank'``) is itself
        meaningful (this is a sub-component, not top-level equipment), so
        guessing from the name in that case risks mislabeling e.g. a valve
        named ``'HW Valves - VAV 1-58'`` (belonging to an existing VAV box)
        as a brand-new standalone ``'VAV'`` unit. Short abbreviations (< 4
        normalized chars, e.g. ``'CT'``/``'HP'``) only match via exact
        equality or a whole delimited token, never a bare substring, and
        are not considered at all when falling back to the name. The newer
        HVAC-abbreviation token-overlap fallback (below) is more permissive
        about trying ``equipment_name`` even when ``equipment_type`` is
        present-but-unmatched — e.g. a generic asset_type like ``'CWS'``
        gives no real signal either way, while the equipment's own name
        (``'Primary CHWP 1'``) is specific and requires a FULL word-token
        match to qualify at all, keeping the mislabeling risk low.

        A set of KNOWN non-top-level equipment types (see
        ``_NON_TOP_LEVEL_EQUIPMENT_TYPES``) are excluded entirely (no BB
        code is ever assigned, regardless of name): 'PumpBank' represents a
        multi-pump staging/group controller, not a single physical pump,
        so forcing it into a single-instance ``<CODE>_<NN>`` name (e.g.
        ``'CHIILLED_W_P_01'``) is misleading; 'LoadValve'/'DL' are
        sub-component/data-point type labels (e.g. a valve or data-logger
        point belonging to an EXISTING piece of equipment), not equipment
        of their own — letting their (often generic) display name drive a
        match via the permissive fallback below risks manufacturing a
        bogus new 'CHILLED_W_NN' equipment from an unrelated hot-water
        valve whose name happens to mention "water". The raw Discovery
        name is kept instead for all of these.
        """
        if not abbreviations:
            return ""
        if TagBuilder._normalize_for_match(equipment_type) in TagBuilder._NON_TOP_LEVEL_EQUIPMENT_TYPES:
            return ""
        # RTU vs AHU: Discovery's own equipmentType field is often generically
        # "AHU" for BOTH true air handlers and rooftop units — the equipment's
        # raw NAME (e.g. "RTU-02") is the authoritative signal here. Scoped to
        # type blank/"AHU" only so it can never fire on an unrelated equipment
        # type that merely mentions "RTU" somewhere in its name.
        if equipment_name and TagBuilder._normalize_for_match(equipment_type) in ("", "ahu"):
            name_tokens = set(re.split(r"[^a-z0-9]+", equipment_name.lower()))
            if "rtu" in name_tokens:
                rtu_match = TagBuilder._best_abbrev_match("RTU", abbreviations, allow_short_token=True)
                if rtu_match:
                    return rtu_match
        # Generic 'FAN' type: the fan's own name (RF-/EF-/SF-, 'Return Fan')
        # decides the code, never the longest code that happens to contain 'fan'.
        if TagBuilder._normalize_for_match(equipment_type) in TagBuilder._GENERIC_FAN_TYPES:
            fan_match = TagBuilder._fan_role_code(equipment_name, abbreviations)
            if fan_match:
                return fan_match
        match = TagBuilder._best_abbrev_match(equipment_type, abbreviations, allow_short_token=True)
        if match:
            return match
        if not equipment_type:
            match = TagBuilder._best_abbrev_match(equipment_name, abbreviations, allow_short_token=False)
            if match:
                return match

        # Fallback: HVAC-abbreviation-aware token overlap — catches
        # real-world shorthand (e.g. 'Primary CHWP 1', 'CWP-1') that the
        # exact/substring tiers above can't see at all, e.g. against a
        # multi-code cell like 'PUMPS(CHIILLED_W_P, COOL_W_P, HOT_W_P)'
        # once expanded via expand_equip_abbreviations().
        match = TagBuilder._token_overlap_abbrev_match(equipment_type, abbreviations)
        if match:
            return match
        if not equipment_type:
            match = TagBuilder._token_overlap_abbrev_match(equipment_name, abbreviations)
            if match:
                return match
        else:
            # Type is present-but-unmatched — still worth trying the name,
            # but ONLY against multi-token codes (min_tokens=2): a single-
            # word code like 'VAV'/'CT' could trivially appear embedded in
            # an unrelated component's display name (e.g. 'HW Valves - VAV
            # 1-58', a sub-component of an EXISTING VAV, not a new one) —
            # multi-word codes like 'CHIILLED_W_P' are specific enough that
            # this is a safe exception to the "name only when type blank"
            # rule above. Combine the type with the name (rather than name
            # alone) so a generic-but-meaningful type like 'Pumps' can still
            # disambiguate when the name itself doesn't literally say
            # "pump" (e.g. 'Chilled Water 1'/'Pumps') — without this, such
            # a pump would wrongly match a shorter, non-pump-specific code
            # like 'CHILLED_W' that only needs the name's own words,
            # producing a duplicate/conflicting equipment entry alongside
            # pumps whose raw name does spell out "pump".
            combined = f"{equipment_type} {equipment_name}".strip()
            match = TagBuilder._token_overlap_abbrev_match(combined, abbreviations, min_tokens=2)
            if match:
                return match
        return ""

    # ─── Known site-specific point-name overrides ────────────────────────────
    # Known compressor per-leg current-draw point names that don't reliably
    # fuzzy-match flat_Name_Convention's bbPointName (the raw phrasing
    # "Comp 1A Current Draw Line 1 (%RLA)" is too far from any generic
    # bbPointName entry). Matched BEFORE flat_Name_Convention resolution and
    # mapped straight to the project's standard point-code convention
    # "COMP_<unit><A|B>_L<line>_AMP_RLA". Leading 'C' of 'Comp' made optional
    # to tolerate a dropped-character typo seen in real source data ('omp 1B...').
    # Each entry's template is filled from the pattern's own named groups
    # (allows families with a different number/kind of captures to coexist,
    # e.g. COMP_SS below has no line number).
    _KNOWN_POINT_NAME_OVERRIDES: List[Tuple[re.Pattern, str]] = [
        (
            re.compile(
                r"^c?omp(?:ressor)?\s*(?P<unit>\d+\s*[ab])\s+current\s+draw\s+line\s*(?P<line>[123])\s*\(\s*%?\s*rla\s*\)?$",
                re.IGNORECASE,
            ),
            "COMP_{unit}_L{line}_AMP_RLA",
        ),
        # Compressor start-count (cumulative number of starts, not a run
        # status) — "Comp(ressor) 1A/1B/2A/2B Starts".
        (
            re.compile(
                r"^c?omp(?:ressor)?\s*(?P<unit>\d+\s*[ab])\s+starts?$",
                re.IGNORECASE,
            ),
            "COMP_{unit}_SS",
        ),
        # Compressor discharge refrigerant temperature — only the lead ('A')
        # compressor per circuit has this sensor; the circuit number (1/2)
        # comes straight from the unit's own leading digit (1A -> circuit 1,
        # 2A -> circuit 2). No 'B' variant seen in real data — not guessed.
        (
            re.compile(
                r"^c?omp(?:ressor)?\s*(?P<circuit>\d+)\s*a\s+discharge\s+rfgt\s+temp$",
                re.IGNORECASE,
            ),
            "COMP_OUT_TEMP_{circuit}",
        ),
        # Condenser fan output per circuit — circuit 1 has NO numeric suffix
        # (bare 'COMP_SPD'), circuit 2+ does ('COMP_SPD_2'). The literal
        # circuit-1 case is matched FIRST (more specific), so the generic
        # circuit-N pattern below only ever fires for circuit 2+.
        (
            re.compile(
                r"^ckt\s*1\s+cond\s+fan\s+output\s*\(\s*%?\s*\)?$",
                re.IGNORECASE,
            ),
            "COMP_SPD",
        ),
        (
            re.compile(
                r"^ckt\s*(?P<circuit>\d+)\s+cond\s+fan\s+output\s*\(\s*%?\s*\)?$",
                re.IGNORECASE,
            ),
            "COMP_SPD_{circuit}",
        ),
        # General (not per-unit) compressor run status for the whole chiller.
        (
            re.compile(
                r"^chiller\s+comp\s+running$",
                re.IGNORECASE,
            ),
            "COMP_STS",
        ),
        # Compressor suction refrigerant pressure — only one example seen in
        # real data (unit 1A); matched literally rather than parametrized by
        # unit, since it's unverified whether other units get their own
        # distinct point or share this single sensor.
        (
            re.compile(
                r"^c?omp(?:ressor)?\s*1\s*a\s+suction\s+rfgt\s+press$",
                re.IGNORECASE,
            ),
            "COMP_SUCN_PRESS",
        ),
        # AHU/RTU outdoor air damper minimum position (readback of the
        # active minimum-position setpoint) — dis ending in "_READ" also
        # auto-gets the 'readOnly' tag via the existing dis-suffix tag rule,
        # no explicit add_tags needed here.
        (
            re.compile(
                r"^outdoor\s+air\s+damper\s+min\s+position\s*:\s*active$",
                re.IGNORECASE,
            ),
            "OUT_DAMP_MIN_POS_READ",
        ),
        # Outdoor air damper min position — Feedback/TIS/DP addressType
        # variants (distinct PKEYs from the ': Active' form above).
        (
            re.compile(
                r"^outdoor\s+air\s+damper\s+min\s+position\s*\(\s*feedback\s*\)$",
                re.IGNORECASE,
            ),
            "OUT_DAMP_MIN_POS_FDBACK_READ",
        ),
        (
            re.compile(
                r"^outdoor\s+air\s+damper\s+min\s+position\s*\(\s*tis\s*\)$",
                re.IGNORECASE,
            ),
            "OUT_DAMP_MIN_POS_FDBACK_CTRL",
        ),
        (
            re.compile(
                r"^outdoor\s+air\s+damper\s+min\s+position\s*\(\s*dp\s*\)$",
                re.IGNORECASE,
            ),
            "OUT_DAMP_MIN_POS",
        ),
        # Boiler heating hot-water temperature entering the boiler (return
        # water side).
        (
            re.compile(
                r"^heating\s+hw\s+temp\s*:\s*entering$",
                re.IGNORECASE,
            ),
            "RET_TEMP",
        ),
        # Compressor run status (proof-of-operation, distinct from the
        # cumulative COMP_SS start-count above) — "Comp(ressor) 1A/1B/2A/2B
        # Running"/"Status" (both wordings seen in real data, same physical
        # point, same canonical code). Prefix accepts "Comp"/"omp"
        # (dropped-'C' typo) as well as the full word "Compressor".
        (
            re.compile(
                r"^c?omp(?:ressor)?\s*(?P<unit>\d+\s*[ab])\s+(?:status|running)$",
                re.IGNORECASE,
            ),
            "COMP_{unit}_STS",
        ),
        # Outdoor air temperature sensor input (raw reading).
        (
            re.compile(
                r"^outdoor\s+air\s+temp\s*:\s*input$",
                re.IGNORECASE,
            ),
            "OAT",
        ),
        # Outdoor air temperature as actively used by control logic — dis
        # ending in "_READ" also gets the 'readOnly' tag (explicit in
        # _KNOWN_POINT_STANDARD_TAGS below, same reasoning as
        # OUT_DAMP_MIN_POS_READ: the rescue pipeline doesn't run the
        # separate dis-suffix auto-tag rule).
        (
            re.compile(
                r"^outdoor\s+air\s+temp\s*:\s*active$",
                re.IGNORECASE,
            ),
            "OAT_READ",
        ),
        # Outdoor air relative humidity sensor input (raw reading).
        (
            re.compile(
                r"^outdoor\s+air\s+relative\s+humidity\s*:\s*input$",
                re.IGNORECASE,
            ),
            "OAH",
        ),
        # Outdoor air relative humidity as actively used by control logic —
        # same '_READ'/readOnly convention as OAT_READ above.
        (
            re.compile(
                r"^outdoor\s+air\s+relative\s+humidity\s*:\s*active$",
                re.IGNORECASE,
            ),
            "OAH_READ",
        ),
    ]

    # Standard Haystack tag set applied when a known-point-name override
    # resolved the point code but flat_Name_Convention has no matching
    # bbPointName/primaryKey entry for it (expected — these are per-leg
    # compressor amp-draw points, not a generic flat_Name_Convention row).
    # minVal/maxVal placeholders + any other required tags are still added
    # afterward by the normal "ensure required tags" step, so they're not
    # duplicated here. Keys are matched as a SUBSTRING of the lowercased code
    # (not just a prefix) since "amp_rla" now sits in the middle/end of the
    # code (e.g. 'comp_2a_l1_amp_rla'), not at the start.
    _KNOWN_POINT_STANDARD_TAGS: Dict[str, str] = {
        "amp_rla": "compressor,current,elec,sensor,hisMode:sampled",
        # '_ss'/'_sts' (not bare 'ss'/'sts') to stay a precise substring match
        # against the new unit-first codes (e.g. 'comp_1a_ss'/'comp_1a_sts')
        # without colliding with unrelated codes.
        "_ss": "compressor,run,count,sensor,hisMode:sampled",
        "_sts": "compressor,run,sensor,hisMode:sampled",
        "comp_out_temp": "compressor,discharge,refrig,temp,sensor,hisMode:sampled",
        "comp_spd": "condenser,fan,speed,cmd,hisMode:sampled",
        "comp_sucn_press": "compressor,suction,refrig,pressure,sensor,hisMode:sampled",
        # These 3 are checked BEFORE the generic "out_damp_min_pos" entry
        # below — each is a substring of the others' code, so the more
        # specific (longer) suffix must win first, same pattern as
        # oat_read/oat. 'readOnly'/'feedbackRead'/'feedbackControl' are
        # listed explicitly (not left to the separate dis-suffix auto-tag
        # rule) since that rule only exists in PointList's/rescuedPoints'
        # column-correction steps, NOT in the automatic rescue pipeline
        # (unmapped_processor.py) that may also apply this fallback tag set.
        "out_damp_min_pos_fdback_read": "outside,air,damper,min,sp,sensor,feedbackRead,hisMode:sampled",
        "out_damp_min_pos_fdback_ctrl": "outside,air,damper,min,sp,sensor,feedbackControl,hisMode:sampled",
        "out_damp_min_pos_read": "outside,air,damper,min,sp,sensor,readOnly,hisMode:sampled",
        "out_damp_min_pos": "outside,air,damper,min,sp,sensor,hisMode:sampled",
        "ret_temp": "water,heating,return,temp,sensor,hisMode:sampled",
        # Checked BEFORE the plain "oat" entry below — 'oat' is itself a
        # substring of 'oat_read', so if 'oat' were listed first it would
        # win the substring match for the READ code too and silently drop
        # the explicit readOnly tag.
        "oat_read": "outside,air,temp,sensor,readOnly,hisMode:sampled",
        "oat": "outside,air,temp,sensor,hisMode:sampled",
        # Same ordering reasoning as oat_read/oat above — 'oah' is a
        # substring of 'oah_read'.
        "oah_read": "outside,air,humidity,sensor,readOnly,hisMode:sampled",
        "oah": "outside,air,humidity,sensor,hisMode:sampled",
    }

    @classmethod
    def match_known_point_name_override(cls, raw_name: str) -> str:
        """Returns the canonical point code (e.g. 'COMP_1A_L1_AMP_RLA'), or '' when no override matches."""
        name = (raw_name or "").strip()
        for pattern, template in cls._KNOWN_POINT_NAME_OVERRIDES:
            m = pattern.match(name)
            if not m:
                continue
            groups = {
                k: (re.sub(r"\s+", "", v).upper() if k == "unit" else v)
                for k, v in m.groupdict().items()
                if v is not None
            }
            return template.format(**groups)
        return ""

    @classmethod
    def standard_tags_for_known_point(cls, point_code: str) -> str:
        """Project-standard Haystack tag fallback for a known-override point code family."""
        code_norm = (point_code or "").lower()
        for family, tags in cls._KNOWN_POINT_STANDARD_TAGS.items():
            if family in code_norm:
                return tags
        return ""

    # Standard Haystack fullTagSet applied to equipment resolved via a known
    # equipmentType override (see NewEquipNamer._KNOWN_EQUIP_TYPE_OVERRIDES)
    # when Equipment Master has no tag entry for that BB code at all.
    _KNOWN_EQUIP_CODE_STANDARD_TAGS: Dict[str, str] = {
        "elec_meter": "equip,meter,elec",
        # Infloor radiant slab heating (previously mismatched as a generic
        # 'TANK'). hotWaterPlantRef left BARE — resolved generically by
        # EquipListProcessor._find_project_plants/resolve_plant_refs_in_tags
        # once a real boiler/hot water plant is detected in the project.
        "slab": "hvac,radiantFloor,hotWaterPlantRef",
        # Make-up Air Unit — no heat/cool coils, single duct, no humidifier,
        # serves ONE direct zone (not a vavZone — see
        # EquipSyncProcessor._resolve_zone_tags). spaceRef left bare —
        # site-specific room mapping, never guessed.
        "mau": "hvac,ahu,mau,noHeat,noCool,directZone,singleDuct,noHumidifier,spaceRef",
        # Transfer fan — moves air between spaces (not an outdoor exhaust).
        "outfan": "hvac,discharge,fan,spaceRef",
        "tank": "hvac,tank,hotWaterPlantRef",
        # Unit Heater (UH) — hotWaterPlantRef deliberately OMITTED here: per
        # user instruction this only applies "if hot water valve is seen in
        # the graphics", which this tool has no way to verify automatically.
        # See EquipSyncProcessor's known-equip-code review-flag instead.
        "air_heat": "hvac,radiator",
        # Waterside Mapping Guidelines standard equipment tag sets — bare Ref
        # tokens below are auto-resolved generically by
        # EquipListProcessor._find_project_plants/_find_project_loops +
        # TagBuilder.resolve_plant_refs_in_tags/resolve_loop_refs_in_tags once
        # the real plant/loop equipment is detected in the project.
        "boiler": "hvac,boiler,condensing,gas,hotWaterPlantRef",
        # A chiller's evaporator sits on the chilled-water side, its
        # condenser on the condenser-water side — it references BOTH plants.
        "chiller": "hvac,chiller,chilledWaterPlantRef,condenserWaterPlantRef",
        "ct": "hvac,coolingTower,condenserWaterPlantRef",
        # Pumps — exact project BBAI reference rows (e.g. CHILLED_W_P_01:
        # 'equip,hvac,chilled,water,plantPrimaryLoop,chilledWaterPlantRef:60,chilledLoopRef:66').
        "hot_w_p": "equip,hvac,hot,pump,water,plantPrimaryLoop,hotWaterPlantRef,hotLoopRef",
        "chilled_w_p": "equip,hvac,chilled,pump,water,plantPrimaryLoop,chilledWaterPlantRef,chilledLoopRef",
        # 'cool_w_p' is this project's established code for a CONDENSER water
        # pump (see TagBuilder._BB_CODE_SEGMENT_ALIASES' 'cool'->'condenser').
        "cool_w_p": "equip,hvac,condenser,pump,water,plantPrimaryLoop,condenserWaterPlantRef,condenserLoopRef",
        # Loops (unnumbered BBAI codes HOT_W / CHILLED_W / COOL_W).
        "hot_w": "equip,hvac,hot,water,plantPrimaryLoop,hotWaterPlantRef",
        "chilled_w": "equip,hvac,chilled,water,plantPrimaryLoop,chilledWaterPlantRef",
        "cool_w": "equip,hvac,condenser,water,plantPrimaryLoop,condenserWaterPlantRef",
        # Pump banks (project convention, asset type 'Tank') — exact project
        # reference rows: TANK_HOT_W_01 / TANK_COOL_W_01.
        "tank_hot_w": "equip,hvac,hot,water,plantPrimaryLoop,hotWaterPlantRef,tank",
        "tank_cool_w": "equip,hvac,chilled,water,plantPrimaryLoop,chilledWaterPlantRef,tank",
        # Dedicated (dummy) Plant systems — guideline sample equipList.
        "hot_water_plant": "hvac,hotWaterPlant",
        "chilled_water_plant": "hvac,chilledWaterPlant",
        "cool_water_plant": "hvac,condenserWaterPlant",
        # Secondary / tertiary loop pumps (guideline: HOT_W_SEC_P_XX, CHILLED_W_SEC_P_XX).
        "hot_w_sec_p": "equip,hvac,hot,pump,water,plantSecondaryLoop,hotWaterPlantRef,hotLoopRef",
        "hot_w_ter_p": "equip,hvac,hot,pump,water,plantTertiaryLoop,hotWaterPlantRef,hotLoopRef",
        "chilled_w_sec_p": "equip,hvac,chilled,pump,water,plantSecondaryLoop,chilledWaterPlantRef,chilledLoopRef",
        "chilled_w_ter_p": "equip,hvac,chilled,pump,water,plantTertiaryLoop,chilledWaterPlantRef,chilledLoopRef",
        "cool_w_sec_p": "equip,hvac,condenser,pump,water,plantSecondaryLoop,condenserWaterPlantRef,condenserLoopRef",
        "cool_w_ter_p": "equip,hvac,condenser,pump,water,plantTertiaryLoop,condenserWaterPlantRef,condenserLoopRef",
    }

    @classmethod
    def standard_tags_for_known_equip_code(cls, equip_code: str) -> str:
        """Project-standard Haystack fullTagSet fallback for a known equipment BB code family."""
        code_norm = re.sub(r"_\d+$", "", (equip_code or "")).lower()
        return cls._KNOWN_EQUIP_CODE_STANDARD_TAGS.get(code_norm, "")

    # ─── Column-based tag extraction ─────────────────────────────────────────

    @staticmethod
    def tags_from_columns(row: pd.Series, col_indices: List[int]) -> str:
        """
        Build a normalised tag string from specific 0-based column indices
        of a pandas Series (typically a row from ``df.iterrows()``).
        NaN / empty values are skipped.
        """
        parts: List[str] = []
        row_vals = row.values  # numpy array for fast access
        for idx in col_indices:
            if idx < len(row_vals):
                val = row_vals[idx]
                if val is not None and str(val).strip() and str(val).lower() != "nan":
                    parts.append(str(val).strip())
        return TagBuilder.normalize(" ".join(parts))

    # ─── Bracket utilities ────────────────────────────────────────────────────

    @staticmethod
    def extract_bracket_terms(text: str) -> List[str]:
        """Return all terms found inside […] brackets in *text*."""
        return re.findall(r"\[([^\]]+)\]", text or "")

    # ─── Safe string helpers ─────────────────────────────────────────────────

    @staticmethod
    def safe_str(val) -> str:
        """Convert value to stripped string; return '' for None / 'nan'."""
        if val is None:
            return ""
        s = str(val).strip()
        return "" if s.lower() == "nan" else s

    @staticmethod
    def normalize_id(val) -> str:
        """
        Normalize a numeric-looking id to a plain string, e.g. ``2.0`` / ``2``
        / ``'2.0'`` all become ``'2'``. Excel/openpyxl often round-trips a
        cell written as an int through a float, which would otherwise break
        exact-match id lookups (e.g. against an EquipList row id).
        """
        s = TagBuilder.safe_str(val)
        if not s:
            return s
        try:
            f = float(s)
        except ValueError:
            return s
        return str(int(f)) if f.is_integer() else s

    @staticmethod
    def digit_sequence(text: str) -> str:
        """
        All digit GROUPS in *text*, each with leading zeros stripped, joined
        in order (e.g. 'VAV_01_18' -> '1'+'18' -> '118'). Lets a zero-padded
        name ('VAV_01') be compared against an unpadded one ('VAV-1') or
        free text ('VAV 1-18 Room') for the same underlying sequence number.
        """
        return "".join((g.lstrip("0") or "0") for g in re.findall(r"\d+", text or ""))

    @staticmethod
    def append_note(existing, note: str) -> str:
        """
        Append *note* to an existing 'ValidationNotes' cell value, separated by
        '; '.  Avoids duplicate notes.
        """
        current = TagBuilder.safe_str(existing)
        if note in current:
            return current
        return f"{current}; {note}".lstrip("; ") if current else note

    @staticmethod
    def split_tags(raw: Optional[str]) -> List[str]:
        """
        Split a tag string on top-level commas only, ignoring commas nested
        inside ``{}``/``[]`` (e.g. a JSON-valued tag such as
        ``enumConversion:{"No":0,"Yes":1}``), so such tags survive intact.
        """
        if not raw or not isinstance(raw, str):
            return []
        tags: List[str] = []
        depth = 0
        current: List[str] = []
        for ch in raw:
            if ch in "{[(":
                depth += 1
                current.append(ch)
            elif ch in "}])":
                depth = max(0, depth - 1)
                current.append(ch)
            elif ch == "," and depth == 0:
                tags.append("".join(current).strip())
                current = []
            else:
                current.append(ch)
        if current:
            tags.append("".join(current).strip())
        return [t for t in tags if t]

    @staticmethod
    def ensure_tags(fts: str, required: List[str]) -> Tuple[str, bool]:
        """
        Ensure every tag in *required* is present in the fullTagSet string *fts*.

        Tags that use the ``key:value`` format (e.g. ``minVal:tobeFilledByAlgo``)
        are matched by their key prefix only, so an existing ``minVal:123`` will
        satisfy a requirement for ``minVal:tobeFilledByAlgo``.

        Returns
        -------
        (updated_fts, was_modified)
        """
        existing = TagBuilder.split_tags(fts)
        existing_keys = {t.split(":")[0].strip().lower() for t in existing}

        to_add = [
            r for r in required
            if r.split(":")[0].strip().lower() not in existing_keys
        ]

        if to_add:
            return ",".join(existing + to_add), True
        return fts, False

    @staticmethod
    def lookup_tags(
        lookup: Dict[str, str],
        search_key: str,
        point_dis: str = "",
    ) -> str:
        """
        Multi-tier tag dictionary lookup used by both PointListProcessor and
        UnmappedProcessor.

        1. Exact match on *point_dis* (PKEY / point identifier).
        2. Exact match on the full *search_key*.
        3. Token-aware segment matching (avoiding short false substring hits like 'db' or 'af').

        Returns the matched tag string, or ``''`` if nothing found.
        """
        cache_key = (id(lookup), search_key, point_dis)
        if cache_key in TagBuilder._lookup_tags_cache:
            return TagBuilder._lookup_tags_cache[cache_key]

        pd_lower = point_dis.lower().strip() if point_dis else ""
        if pd_lower and pd_lower in lookup:
            res = lookup[pd_lower]
            TagBuilder._lookup_tags_cache[cache_key] = res
            return res

        key_lower = search_key.lower().strip() if search_key else ""
        if key_lower and key_lower in lookup:
            res = lookup[key_lower]
            TagBuilder._lookup_tags_cache[cache_key] = res
            return res

        # Check if point_dis or search_key contains standard hyphenated segments
        candidates = []
        if pd_lower:
            candidates.append(pd_lower)
            parts = pd_lower.split("-")
            if len(parts) >= 3:
                candidates.append(parts[2].strip())
            for p in parts:
                if p and p not in candidates:
                    candidates.append(p)
        if key_lower:
            candidates.append(key_lower)
            for p in key_lower.split("-"):
                if p and p not in candidates:
                    candidates.append(p)

        # Try exact match on extracted candidate segments (e.g. PKEY from dis)
        for cand in candidates:
            if cand and cand in lookup:
                res = lookup[cand]
                TagBuilder._lookup_tags_cache[cache_key] = res
                return res

        # Bounded token / substring match (require length >= 4 to avoid 2-3 char noise like 'db', 'af', 'sp')
        for k, v in lookup.items():
            if len(k) >= 4:
                for cand in candidates:
                    if len(cand) >= 4 and (cand == k or f"-{k}-" in f"-{cand}-" or f"_{k}_" in f"_{cand}_"):
                        TagBuilder._lookup_tags_cache[cache_key] = v
                        return v

        TagBuilder._lookup_tags_cache[cache_key] = ""
        return ""

    # ─── fullTagSet-level tag list helpers ───────────────────────────────────

    @staticmethod
    def add_tag_if_missing(tags: List[str], tag: str) -> Tuple[List[str], bool]:
        """Append *tag* to *tags* unless an equal (case-insensitive) tag exists."""
        if any(t.strip().lower() == tag.lower() for t in tags):
            return tags, False
        return tags + [tag], True

    @staticmethod
    def resolve_cmd_conflicts(
        tags: List[str],
        dis: str = "",
        address_type: str = "",
        object_type: str = "",
        writable: Any = "",
    ) -> Tuple[List[str], bool]:
        """
        A point cannot be both a command and a read-only/sensor point.

        Fixes 'cmd' + 'sensor' and 'cmd' + 'readOnly' contradictions by
        deciding which side the evidence supports and dropping the other:

          * READ side wins when: dis has a ``_READ`` token, the point is a
            feedbackRead point, objectType is an input (AI/BI/MI), or
            writable is explicitly 0/false.  -> remove ``cmd``.
          * COMMAND side wins otherwise when: writable is 1/true, addressType
            is (TIS)/(DP), dis has a ``_CMD`` token, or objectType is an
            output (AO/BO/MO).  -> remove ``sensor`` and ``readOnly``.
          * No evidence either way: the explicit ``readOnly``/``sensor`` tag
            is kept and ``cmd`` removed (safe default: never expose an
            unverified point as writable).

        Returns
        -------
        (updated_tags, was_changed)
        """
        lower = [t.strip().lower() for t in tags]
        if "cmd" not in lower or not ("sensor" in lower or "readonly" in lower):
            return tags, False

        dis_u = (dis or "").upper()
        addr = address_type or ""
        ot = (object_type or "").strip().upper()
        w = str(writable).strip().lower()

        read_evidence = bool(
            re.search(r"(?:^|[_\-])READ(?:$|[_\-])", dis_u)
            or re.search(r"(?:^|[_\-])F(?:EE)?DBACK_READ(?:$|[_\-])", dis_u)
            or re.search(r"\(\s*feedback\s*\)", addr, re.IGNORECASE)
            or ot in ("AI", "BI", "MI", "ANALOGINPUT", "BINARYINPUT", "MULTISTATEINPUT")
            or w in ("0", "false", "no")
        )
        cmd_evidence = bool(
            w in ("1", "true", "yes")
            or re.search(r"\(\s*(tis|dp)\s*\)", addr, re.IGNORECASE)
            or re.search(r"(?:^|[_\-])CMD(?:$|[_\-])", dis_u)
            or ot in ("AO", "BO", "MO", "ANALOGOUTPUT", "BINARYOUTPUT", "MULTISTATEOUTPUT")
        )

        drop = {"cmd"} if (read_evidence or not cmd_evidence) else {"sensor", "readonly"}
        result = [t for t in tags if t.strip().lower() not in drop]
        return result, True

    @staticmethod
    def resolve_sensor_sp(
        tags: List[str],
        dis: str = "",
        object_type: str = "",
        writable: Any = "",
        point_name: str = "",
    ) -> Tuple[List[str], bool]:
        """
        Update any 'sensor|sp' (or 'sensor/sp') tag to either 'sp' or 'sensor'
        in accordance with Project Haystack standard format:
          - A point cannot have a combined 'sensor|sp' tag.
          - Setpoints (SP, setpoint, offset, deadband, limit, writable AV, etc.) -> 'sp'
          - Measurements, temperatures, provings, alarms, inputs (AI, BI, MI, read-only) -> 'sensor'
          - Resolves any conflict if both 'sensor' and 'sp' are present simultaneously.

        Returns
        -------
        (updated_tags, was_changed)
        """
        if not tags:
            return tags, False

        has_combined = any(
            t.strip().lower() in ("sensor|sp", "sensor/sp", "sensor | sp", "sp|sensor", "sp/sensor")
            for t in tags
        )
        lower_tags = [t.strip().lower() for t in tags]
        has_both = ("sensor" in lower_tags and "sp" in lower_tags)

        if not (has_combined or has_both):
            return tags, False

        # Determine whether point represents a setpoint ('sp') or a sensor ('sensor')
        dis_combined = f"{dis} {point_name}".upper()
        ot_upper = (object_type or "").strip().upper()
        w_str = str(writable).strip().lower()

        is_sp = False
        is_sensor = False

        # 1. Setpoint naming patterns
        sp_patterns = [
            r"(?:^|[_\-])SP(?:$|[_\-])", r"SETPOINT", r"SETP", r"(?:^|[_\-])STPT(?:$|[_\-])",
            r"(?:^|[_\-])LIMIT(?:$|[_\-])", r"(?:^|[_\-])OFST(?:$|[_\-])", r"(?:^|[_\-])OFFSET(?:$|[_\-])",
            r"(?:^|[_\-])DEADBAND(?:$|[_\-])", r"(?:^|[_\-])DB(?:$|[_\-])", r"(?:^|[_\-])DIFF(?:$|[_\-])",
            r"(?:^|[_\-])MIN_POS(?:$|[_\-])", r"(?:^|[_\-])MAX_POS(?:$|[_\-])",
        ]
        if any(re.search(p, dis_combined) for p in sp_patterns):
            is_sp = True

        # 2. Sensor / status / measurement naming patterns
        sensor_patterns = [
            r"(?:^|[_\-])STS(?:$|[_\-])", r"STATUS", r"(?:^|[_\-])ALM(?:$|[_\-])", r"ALARM",
            r"(?:^|[_\-])TEMP(?:$|[_\-])", r"(?:^|[_\-])PRESS(?:$|[_\-])", r"(?:^|[_\-])FLOW(?:$|[_\-])",
            r"(?:^|[_\-])VOLT(?:$|[_\-])", r"(?:^|[_\-])CURR(?:$|[_\-])", r"(?:^|[_\-])KW(?:$|[_\-])",
            r"(?:^|[_\-])KWH(?:$|[_\-])", r"(?:^|[_\-])PPM(?:$|[_\-])", r"(?:^|[_\-])HUM(?:$|[_\-])",
            r"(?:^|[_\-])HUMID(?:$|[_\-])", r"(?:^|[_\-])FLT(?:$|[_\-])", r"(?:^|[_\-])FAULT(?:$|[_\-])",
        ]
        if any(re.search(p, dis_combined) for p in sensor_patterns) and not is_sp:
            is_sensor = True

        # 3. ObjectType / Point type indicators
        if ot_upper in ("AI", "BI", "MI", "ANALOGINPUT", "BINARYINPUT", "MULTISTATEINPUT"):
            is_sensor = True
            is_sp = False
        elif ot_upper in ("AO", "BO", "MO", "ANALOGOUTPUT", "BINARYOUTPUT", "MULTISTATEOUTPUT"):
            pass
        elif ot_upper in ("AV", "BV", "MV", "ANALOGVALUE", "BINARYVALUE", "MULTISTATEVALUE"):
            if w_str in ("1", "true", "yes"):
                is_sp = True
                is_sensor = False
            elif w_str in ("0", "false", "no") and not is_sp:
                is_sensor = True

        # 4. Writable flag
        if w_str in ("1", "true", "yes") and not is_sensor:
            is_sp = True
        elif w_str in ("0", "false", "no") and not is_sp:
            is_sensor = True

        target_tag = "sp" if is_sp else "sensor"

        result: List[str] = []
        changed = False

        for t in tags:
            t_clean = t.strip()
            if t_clean.lower() in ("sensor|sp", "sensor/sp", "sensor | sp", "sp|sensor", "sp/sensor"):
                if target_tag not in [x.lower() for x in result]:
                    result.append(target_tag)
                changed = True
            else:
                result.append(t_clean)

        # Remove conflicting tag if both sensor and sp exist
        lower_res = [x.lower() for x in result]
        if "sensor" in lower_res and "sp" in lower_res:
            drop_tag = "sensor" if is_sp else "sp"
            result = [x for x in result if x.lower() != drop_tag]
            changed = True

        return result, changed

    # ─── Known enumConversion mapping corrections ────────────────────────────

    # Known BMS/Discovery possibleState spelling mistakes for individual enum
    # KEYS (distinct from KNOWN_ENUM_CORRECTIONS below, which swaps an entire
    # mapping) — e.g. a real project's Discovery CSV possibleState literally
    # contained "Lockedout" (no space), which Haystack rejects as an invalid
    # enum label. Applied wherever an enum mapping is built/re-parsed, so
    # both NEWLY-built tags (from possibleState) and already-present
    # (previously mis-spelled) enumConversion tags get corrected.
    _ENUM_KEY_SPELLING_FIXES: Dict[str, str] = {
        "lockedout": "Locked Out",
    }

    @classmethod
    def fix_enum_key_spelling(cls, key: str) -> str:
        """Correct a known BMS possibleState spelling mistake, or return *key* unchanged."""
        fixed = cls._ENUM_KEY_SPELLING_FIXES.get((key or "").strip().lower())
        return fixed if fixed else key

    _ENUM_KV_RE = re.compile(r'"+\s*([^":,{}]+?)\s*"+\s*:\s*(-?\d+)')

    # Each entry: (old mapping to detect, lower-cased key -> value, corrected mapping)
    KNOWN_ENUM_CORRECTIONS: List[Tuple[Dict[str, int], Dict[str, int]]] = [
        (
            {"occupied": 0, "unoccupied": 1},
            {"Occupied": 1, "Unoccupied": 2, "Occupied Bypass": 3, "Occupied Standby": 4, "Auto": 5},
        ),
    ]

    @classmethod
    def _extract_enum_mapping(cls, raw: str) -> Dict[str, int]:
        """Tolerant ``{key: index}`` extraction from an enumConversion tag value."""
        mapping: Dict[str, int] = {}
        for k, v in cls._ENUM_KV_RE.findall(raw):
            k = cls.fix_enum_key_spelling(k.strip())
            if k and k not in mapping:
                try:
                    mapping[k] = int(v)
                except ValueError:
                    continue
        return mapping

    @staticmethod
    def _format_enum_conversion_tag(mapping: Dict[str, int]) -> str:
        """Canonical tag format: ``"enumConversion:{""Key"":Value,...}"``."""
        body = ",".join(f'""{k}"":{v}' for k, v in mapping.items())
        return f'"enumConversion:{{{body}}}"'

    @classmethod
    def correct_known_enum_mappings(cls, tags: List[str]) -> Tuple[List[str], bool]:
        """
        Replace any ``enumConversion`` tag matching a known-incorrect mapping
        (see ``KNOWN_ENUM_CORRECTIONS``) with its corrected canonical mapping.

        Returns
        -------
        (updated_tags, was_changed)
        """
        changed = False
        new_tags: List[str] = []
        for t in tags:
            key = t.split(":", 1)[0].strip().strip('"').strip()
            if key.lower() != "enumconversion":
                new_tags.append(t)
                continue
            mapping = cls._extract_enum_mapping(t)
            mapping_lower = {k.lower(): v for k, v in mapping.items()}
            replaced = False
            for old_map, new_map in cls.KNOWN_ENUM_CORRECTIONS:
                if mapping_lower == old_map:
                    new_tags.append(cls._format_enum_conversion_tag(new_map))
                    changed = True
                    replaced = True
                    break
            if not replaced:
                new_tags.append(t)
        return new_tags, changed

    @staticmethod
    def is_deletable_addresstype(address_type: str) -> bool:
        """
        Check if addressType / point name indicates a point to delete (case-insensitive):
          - '..(AI)' or ending with 'AI' (e.g. 'Local Heat Limit: Analog (AI)', 'Occupancy Request (AI)')
          - 'config..' (e.g. 'Config: Supply Fan Speed Type', 'Config: Unit Type Trane')
        """
        if not address_type or not isinstance(address_type, str):
            return False
        addr = address_type.strip()
        if re.search(r"\(\s*AI\s*\)", addr, re.IGNORECASE) or re.search(r"(?:^|[_\-\s])AI\s*$", addr, re.IGNORECASE):
            return True
        if re.search(r"\bconfig", addr, re.IGNORECASE):
            return True
        return False

    @staticmethod
    def _addresstype_has_suffix(address_type: str, suffix: str) -> bool:
        """True when addressType ends with '(<suffix>)' / ' <suffix>' (case-insensitive)."""
        if not address_type or not isinstance(address_type, str):
            return False
        addr = address_type.strip()
        return bool(
            re.search(rf"\(\s*{suffix}\s*\)", addr, re.IGNORECASE)
            or re.search(rf"(?:^|[_\-\s]){suffix}\s*$", addr, re.IGNORECASE)
        )

    @staticmethod
    def is_dp_addresstype(address_type: str) -> bool:
        """'.. (DP)' addressType — the writable BAS point (e.g. 'Space Temp BAS (DP)')."""
        return TagBuilder._addresstype_has_suffix(address_type, "DP")

    @staticmethod
    def is_tis_addresstype(address_type: str) -> bool:
        """'.. (TIS)' addressType (e.g. 'Space Temp BAS (TIS)'); its writable value is never changed."""
        return TagBuilder._addresstype_has_suffix(address_type, "TIS")

    @staticmethod
    def is_tis_or_dp_addresstype(address_type: str) -> bool:
        """
        Check if addressType contains '.. TIS' or '.. DP' (case-insensitive).
        Examples:
          - 'Occupancy Request (TIS)' -> True
          - 'Local Heat Limit: Analog (TIS)' -> True
          - 'Occupancy Request (DP)' -> True
          - 'Space Temp Occupied Setpoint (DP)' -> True
          - 'Heat/Cool Mode Request (DP)' -> True
        """
        if not address_type or not isinstance(address_type, str):
            return False
        addr = address_type.strip()
        if re.search(r"\(\s*(?:TIS|DP)\s*\)", addr, re.IGNORECASE):
            return True
        if re.search(r"(?:^|[_\-\s])(?:TIS|DP)\s*$", addr, re.IGNORECASE):
            return True
        return False

    @staticmethod
    def dedupe_tags(tags: List[str]) -> List[str]:
        """Remove exact-duplicate tags (case-insensitive), keeping first occurrence."""
        seen: set = set()
        result: List[str] = []
        for t in tags:
            t = t.strip()
            key = t.lower()
            if t and key not in seen:
                seen.add(key)
                result.append(t)
        return result

    # ─── Haystack Ref Standardisation ────────────────────────────────────────

    _REF_KEY_RE = re.compile(r"^(?:[a-zA-Z0-9_]*ref|submeterof)$", re.IGNORECASE)

    @staticmethod
    def format_ref_literal(val: Any) -> str:
        """
        Normalize a reference identifier without '@' prefix:
          - '1' or '@1' -> '1'
          - 'US-DBR-TTCDB-404855' -> 'US-DBR-TTCDB-404855'
          - '(5,6)' or '[@5, @6]' -> '(5,6)'
        """
        if val is None:
            return ""
        s = TagBuilder.safe_str(val)
        if not s or s.lower() == "nan":
            return ""
        if (s.startswith("(") and s.endswith(")")) or (s.startswith("[") and s.endswith("]")):
            inner = s[1:-1]
            items = [x.strip().lstrip("@") for x in re.split(r"[,;]", inner) if x.strip()]
            return "(" + ",".join(items) + ")"
        if "," in s:
            items = [x.strip().lstrip("@") for x in s.split(",") if x.strip()]
            return "(" + ",".join(items) + ")"
        return s.lstrip("@")

    @classmethod
    def standardize_ref_tags(cls, tags: List[str]) -> Tuple[List[str], bool]:
        """
        Standardize all reference tags (ending in 'Ref' or 'submeterOf') in a
        tag list without '@' prefix:
          - Single reference: 'spaceRef:@1' -> 'spaceRef:1'
          - Multi reference:  'ahuRef:[@5, @6]' -> 'ahuRef:(5,6)'
          - Strips any accidental '@' prefixes from reference values.

        Returns
        -------
        (standardized_tags, was_changed)
        """
        changed = False
        result: List[str] = []
        for t in tags:
            t_str = t.strip()
            if ":" not in t_str:
                result.append(t_str)
                continue
            key, val = t_str.split(":", 1)
            key_clean = key.strip()
            val_clean = val.strip()
            if cls._REF_KEY_RE.match(key_clean) and val_clean:
                new_val = cls.format_ref_literal(val_clean)
                new_tag = f"{key_clean}:{new_val}"
                if new_tag != t_str:
                    changed = True
                    result.append(new_tag)
                else:
                    result.append(t_str)
            else:
                result.append(t_str)
        return result, changed

    # Ref tags the BBAI workbook carries in their own COLUMN, never inside
    # fullTagset (every EquipList row of 23 mapped sites: 'siteRef' column
    # filled, no 'siteRef' tag). Equipment Master lists them as bare markers
    # (e.g. RET_FAN 'equip, hvac, return, fan, siteRef'); a Ref with no value
    # is not valid Haystack, so the bare form is never written to fullTagset.
    _COLUMN_BACKED_REFS: Set[str] = {"siteref"}

    @classmethod
    def drop_column_backed_refs(cls, tags: List[str]) -> List[str]:
        """Remove bare (value-less) ``siteRef`` tags — the site is in the siteRef column."""
        return [t for t in tags if t.strip().lower() not in cls._COLUMN_BACKED_REFS]

    @classmethod
    def resolve_plant_refs_in_tags(
        cls,
        tags: List[str],
        plant_ids_by_type: Dict[str, List[str]],
        exclude_id: str = "",
    ) -> Tuple[List[str], List[str], bool]:
        """
        Resolves bare plant ref tags (e.g. 'hotWaterPlantRef', 'chilledWaterPlantRef')
        and choice groups (e.g. '[hotWaterPlantRef, steamPlantRef]') to point to
        the actual plant equipment ID(s) detected in the project:
          - 'hotWaterPlantRef' -> 'hotWaterPlantRef:4' (when boiler id 4 exists)
          - '[hotWaterPlantRef, steamPlantRef]' -> 'hotWaterPlantRef:4' (when boiler exists and no steam)
          - 'chilledWaterPlantRef' -> 'chilledWaterPlantRef:11' (when chiller id 11 exists)

        ``exclude_id`` is the id of the equipment row this tag string belongs
        to. Since the plant candidate lists are detected generically (e.g. by
        the word "boiler" in a dis/type), a Boiler row IS one of its own
        'hotWaterPlant' candidates — without this, a Boiler would get a
        hotWaterPlantRef pointing at itself (or, with 2+ boilers, at itself
        AND its siblings). When the row's own id belongs to the matched
        category, the ref is deliberately left unresolved (flagged) instead
        of ever pointing a plant-type equipment at itself or a sibling.

        Returns
        -------
        (new_tags, review_notes, was_changed)
        """
        changed = False
        notes: List[str] = []
        result: List[str] = []
        hw_ids_all = plant_ids_by_type.get("hotWaterPlant", [])
        chw_ids_all = plant_ids_by_type.get("chilledWaterPlant", [])
        cw_ids_all = plant_ids_by_type.get("condenserWaterPlant", [])
        st_ids_all = plant_ids_by_type.get("steamPlant", [])
        is_hw_self = bool(exclude_id) and exclude_id in hw_ids_all
        is_chw_self = bool(exclude_id) and exclude_id in chw_ids_all
        is_cw_self = bool(exclude_id) and exclude_id in cw_ids_all
        is_st_self = bool(exclude_id) and exclude_id in st_ids_all
        hw_ids = [i for i in hw_ids_all if i != exclude_id]
        chw_ids = [i for i in chw_ids_all if i != exclude_id]
        cw_ids = [i for i in cw_ids_all if i != exclude_id]
        st_ids = [i for i in st_ids_all if i != exclude_id]

        for t in tags:
            t_str = t.strip()
            t_lower = t_str.lower()

            # Case 1: Bare tag hotWaterPlantRef (no ':')
            if t_lower == "hotwaterplantref":
                if is_hw_self:
                    result.append(t_str)
                    notes.append("hotWaterPlantRef: equipment is itself part of the hot water plant group — no separate plant equipment to reference, left for manual review")
                elif hw_ids:
                    val = hw_ids[0] if len(hw_ids) == 1 else f"({','.join(hw_ids)})"
                    result.append(f"hotWaterPlantRef:{val}")
                    notes.append(f"filled hotWaterPlantRef:{val}")
                    changed = True
                else:
                    result.append(t_str)
                    notes.append("hotWaterPlantRef: no boiler/hot water plant detected in project")
                continue

            # Case 2: Bare tag chilledWaterPlantRef (no ':')
            if t_lower == "chilledwaterplantref":
                if is_chw_self:
                    result.append(t_str)
                    notes.append("chilledWaterPlantRef: equipment is itself part of the chilled water plant group — no separate plant equipment to reference, left for manual review")
                elif chw_ids:
                    val = chw_ids[0] if len(chw_ids) == 1 else f"({','.join(chw_ids)})"
                    result.append(f"chilledWaterPlantRef:{val}")
                    notes.append(f"filled chilledWaterPlantRef:{val}")
                    changed = True
                else:
                    result.append(t_str)
                    notes.append("chilledWaterPlantRef: no chiller/chilled water plant detected in project")
                continue

            # Case 2b: Bare tag condenserWaterPlantRef (no ':') — previously
            # missing entirely, unlike the hot/chilled cases above.
            if t_lower == "condenserwaterplantref":
                if is_cw_self:
                    result.append(t_str)
                    notes.append("condenserWaterPlantRef: equipment is itself part of the condenser water plant group — no separate plant equipment to reference, left for manual review")
                elif cw_ids:
                    val = cw_ids[0] if len(cw_ids) == 1 else f"({','.join(cw_ids)})"
                    result.append(f"condenserWaterPlantRef:{val}")
                    notes.append(f"filled condenserWaterPlantRef:{val}")
                    changed = True
                else:
                    result.append(t_str)
                    notes.append("condenserWaterPlantRef: no cooling tower/condenser water plant detected in project")
                continue

            # Case 3: Bracket choice groups like [hotWaterPlantRef, steamPlantRef]
            if t_str.startswith("[") and t_str.endswith("]"):
                inner = t_str[1:-1]
                tokens = [c.strip() for c in inner.split(",") if c.strip()]
                tokens_lower = [c.lower() for c in tokens]

                if "hotwaterplantref" in tokens_lower and "steamplantref" in tokens_lower:
                    if hw_ids and not st_ids and not is_hw_self:
                        val = hw_ids[0] if len(hw_ids) == 1 else f"({','.join(hw_ids)})"
                        result.append(f"hotWaterPlantRef:{val}")
                        notes.append(f"resolved {t_str} -> hotWaterPlantRef:{val}")
                        changed = True
                        continue
                    elif st_ids and not hw_ids and not is_st_self:
                        val = st_ids[0] if len(st_ids) == 1 else f"({','.join(st_ids)})"
                        result.append(f"steamPlantRef:{val}")
                        notes.append(f"resolved {t_str} -> steamPlantRef:{val}")
                        changed = True
                        continue
                    elif is_hw_self or is_st_self:
                        notes.append(f"{t_str}: equipment is itself part of the plant group — left for manual review")

                if "chilledwaterplantref" in tokens_lower:
                    if chw_ids and not is_chw_self:
                        val = chw_ids[0] if len(chw_ids) == 1 else f"({','.join(chw_ids)})"
                        result.append(f"chilledWaterPlantRef:{val}")
                        notes.append(f"resolved {t_str} -> chilledWaterPlantRef:{val}")
                        changed = True
                        continue
                    elif is_chw_self:
                        notes.append(f"{t_str}: equipment is itself part of the chilled water plant group — left for manual review")

                if "condenserwaterplantref" in tokens_lower:
                    if cw_ids and not is_cw_self:
                        val = cw_ids[0] if len(cw_ids) == 1 else f"({','.join(cw_ids)})"
                        result.append(f"condenserWaterPlantRef:{val}")
                        notes.append(f"resolved {t_str} -> condenserWaterPlantRef:{val}")
                        changed = True
                        continue
                    elif is_cw_self:
                        notes.append(f"{t_str}: equipment is itself part of the condenser water plant group — left for manual review")

            result.append(t_str)

        # Standardize all ref tags (ensuring no @ prefix)
        result, std_changed = cls.standardize_ref_tags(result)
        if std_changed:
            changed = True

        return result, notes, changed

    # ─── Waterside Mapping Guidelines: Loop layer ────────────────────────────
    # (https://brainboxai.atlassian.net/wiki/spaces/BD/pages/3057221740) —
    # Plant > Loop > Equipment hierarchy. Plants are handled above by
    # ``resolve_plant_refs_in_tags``; these helpers cover the LOOP layer
    # (Primary/Secondary/Tertiary water loops) that sits between a Plant and
    # its attached pumps/equipment.

    # Letter-boundary lookarounds instead of \b so BBAI underscore codes
    # (e.g. 'HOT_W_SEC_01', 'CHILLED_W_TER_P_02') are matched too — '_' is a
    # regex word character, so \bsec\b never matched inside them.
    _LOOP_LEVEL_RE = re.compile(
        r"(?<![a-z])(primary|pri|secondary|sec|tertiary|tert|ter)(?![a-z])", re.IGNORECASE
    )
    _LOOP_LEVEL_TAG_MAP: Dict[str, str] = {
        "primary": "plantPrimaryLoop", "pri": "plantPrimaryLoop",
        "secondary": "plantSecondaryLoop", "sec": "plantSecondaryLoop",
        "tertiary": "plantTertiaryLoop", "tert": "plantTertiaryLoop", "ter": "plantTertiaryLoop",
    }

    _PARENT_LOOP_LEVEL: Dict[str, str] = {
        "plantSecondaryLoop": "plantPrimaryLoop",
        "plantTertiaryLoop": "plantSecondaryLoop",
    }

    @classmethod
    def detect_loop_level_tag(cls, text: str) -> str:
        """
        Returns 'plantPrimaryLoop' / 'plantSecondaryLoop' / 'plantTertiaryLoop'
        from loop-level wording found in *text* (equipment dis/type), per the
        Waterside Mapping Guidelines' 'Type of Loop' tag. Defaults to
        'plantPrimaryLoop' when no level qualifier is present — a building
        with a single water loop has, by definition, only a primary loop.
        """
        return cls.explicit_loop_level_tag(text) or "plantPrimaryLoop"

    @classmethod
    def explicit_loop_level_tag(cls, text: str) -> str:
        """Like ``detect_loop_level_tag`` but returns '' when *text* states no level."""
        m = cls._LOOP_LEVEL_RE.search(text or "")
        return cls._LOOP_LEVEL_TAG_MAP[m.group(1).lower()] if m else ""

    @staticmethod
    def detect_water_sides(dis: str, equip_type: str = "") -> Set[str]:
        """
        Which waterside plant(s) an equipment belongs to — 'hot', 'chilled'
        and/or 'condenser' — from its own dis/type wording. Unlike
        ``classify_water_system`` this INCLUDES pumps/tanks/HX, since it's
        used to decide which dummy Plant/Loop systems a project needs, not
        which rows are themselves a Plant/Loop. A chiller alone implies only
        the chilled side (guideline: "a building may only have a chilled
        water system"); the condenser side needs its own evidence.
        """
        text = f"{dis or ''} {equip_type or ''}".lower()
        sides: Set[str] = set()
        # Project convention: TANK_COOL_W = CHILLED water pump bank/tank, not condenser.
        if "tank_cool_w" in text:
            sides.add("chilled")
            text = text.replace("tank_cool_w", "")
        if any(k in text for k in (
            "boiler", "hot_w", "hot water", "hotwater", "hhw", "hotwaterplant", "hot_water",
        )) or re.search(r"(?<![a-z])(hwp|hw pump|hw|hws|hwr|hhws|hhwr)(?![a-z])", text):
            # letter-boundary: never inside 'chwp' / 'chw pump' / 'chws'
            sides.add("hot")
        if any(k in text for k in (
            "chiller", "chilled_w", "chilled water", "chilledwater", "chw",
            "chilledwaterplant", "chilled_water",
        )):
            sides.add("chilled")
        if any(k in text for k in (
            "cooling tower", "coolingtower", "cool_w", "condenser water",
            "condenserwater", "cwp", "condenserwaterplant",
        )) or re.match(r"^ct(_\d+)?$", (dis or "").strip().lower()):
            sides.add("condenser")
        return sides

    # Keyword heuristic shared by EquipListProcessor (plant/loop ref
    # resolution) and EquipSyncProcessor (airside water-coil ref resolution)
    # so both always agree on the exact same Plant-vs-Loop classification —
    # previously each processor would have needed its own copy of this logic.
    @staticmethod
    def classify_water_system(dis: str, equip_type: str = "") -> Set[str]:
        """
        Classify an equipment row (by its own dis/type text) into waterside
        Plant/Loop categories per the Waterside Mapping Guidelines — purely
        keyword-based, mirrors the heuristic historically used only for
        plant detection. A row is treated as a LOOP (not a Plant) when its
        text also contains 'loop'/'distribution' — e.g. a Distribution Loop
        equipment named 'CHILLED_W_01' is a chilledWaterLoop, NOT a
        chilledWaterPlant candidate (previously these were conflated, which
        could make a bare chilledWaterPlantRef resolve to the wrong target).
        A row can legitimately belong to more than one category (e.g. a
        Chiller sits on the chilled-water side) or none at all.

        A row that is itself clearly a SUB-COMPONENT (pump/valve/meter/coil)
        is never classified as a Plant OR Loop, even though its own BB code
        legitimately contains a water-category substring — this project's
        own established naming convention (HOT_W_P, CHILLED_W_P, COOL_W_P
        pumps; BYPASS_VLV valves; ELEC_METER meters) would otherwise
        misclassify every pump as "part of the plant/loop group itself",
        silently blocking its OWN hotWaterPlantRef/hotLoopRef tag from ever
        resolving (self-reference guard would wrongly fire).
        """
        text = f"{dis or ''} {equip_type or ''}".lower()
        code_prefix = re.sub(r"_\d+$", "", (dis or "").strip()).lower()
        # A BBAI loop code in dis (e.g. 'HOT_W_01' for a mapped 'PumpBank')
        # is authoritative — its raw Discovery type wording mustn't demote it.
        is_bbai_loop_code = bool(_BBAI_LOOP_CODE_RE.match(code_prefix))
        is_component = not is_bbai_loop_code and (
            any(k in text for k in ("pump", "valve", "vlv", "meter", "coil", "fan", "tank", "heat exchanger"))
            or code_prefix.endswith("_p")
            or code_prefix.startswith("hex_")
        )
        if is_component:
            return set()

        cats: Set[str] = set()
        # BBAI loop codes per the Waterside Mapping Guidelines (HOT_W_01,
        # HOT_W_SEC_01, HOT_W_TER_01, HOT_W_DOM_01, CHILLED_W_*, COOL_W_*)
        # are LOOPS even without the word 'loop' in their dis/type.
        is_loop = (
            any(k in text for k in ("loop", "distribution"))
            or bool(_BBAI_LOOP_CODE_RE.match(code_prefix))
        )

        if "steam" in text and ("plant" in text or "boiler" in text):
            cats.add("steamPlant")
        elif any(k in text for k in ("boiler", "hotwaterplant", "hw_plant", "hot water plant", "hwplant", "hot_water", "hot_w")):
            cats.add("hotWaterLoop" if is_loop else "hotWaterPlant")

        if any(k in text for k in ("chiller", "chilledwaterplant", "chw_plant", "chilled water plant", "chwplant", "chilled_water", "chilled_w")):
            cats.add("chilledWaterLoop" if is_loop else "chilledWaterPlant")

        if any(k in text for k in ("cooling tower", "coolingtower", "tower", "condenserwaterplant", "cw_plant", "condenser water", "cool_w")):
            cats.add("condenserWaterLoop" if is_loop else "condenserWaterPlant")

        return cats

    @staticmethod
    def is_dedicated_plant_object(dis: str, equip_type: str = "") -> bool:
        """
        True only for a genuinely dedicated Plant/manager grouping object
        (dis or type literally containing "plant", e.g.
        'CHILLED_WATER_PLANT', 'HOT_WATER_PLANT') — NOT real physical
        equipment like a Chiller/Boiler/Cooling Tower, which
        ``classify_water_system``'s broader keyword match also puts in the
        same Plant category (needed elsewhere so e.g. a pump's bare plant
        ref can resolve to a standalone Chiller when no dedicated Plant
        object exists on the project). Per the Waterside Mapping
        Guidelines' "NO POINTS should be mapped under HOT_WATER_PLANT /
        CHILLED_WATER_PLANT / CONDENSER_WATER_PLANT" rule, only a true
        dedicated Plant object is subject to that rule — a real Chiller/
        Boiler/Cooling Tower legitimately has its own points.
        """
        return "plant" in f"{dis or ''} {equip_type or ''}".lower()

    @classmethod
    def build_water_system_index(
        cls, df: pd.DataFrame, dis_col: str, id_col: str, type_col: str = "",
        prefer_dedicated_plants: bool = True,
    ) -> Dict[str, List[str]]:
        """
        Scans *df* (an EquipList/rescuedEquip-shaped DataFrame) and returns
        ``{category: [equipment ids]}`` for every Plant/Loop category
        detected via ``classify_water_system``. Shared index builder so
        EquipListProcessor and EquipSyncProcessor never maintain separate
        copies of this classification.
        """
        index: Dict[str, List[str]] = {
            "hotWaterPlant": [], "chilledWaterPlant": [], "condenserWaterPlant": [], "steamPlant": [],
            "hotWaterLoop": [], "chilledWaterLoop": [], "condenserWaterLoop": [],
        }
        if df is None or df.empty or not dis_col or not id_col:
            return index
        dedicated: Dict[str, List[str]] = {}
        for _, row in df.iterrows():
            eid = cls.normalize_id(row.get(id_col, ""))
            if not eid:
                continue
            dis_val = cls.safe_str(row.get(dis_col, ""))
            etype_val = cls.safe_str(row.get(type_col, "")) if type_col else ""
            is_dedicated = cls.is_dedicated_plant_object(dis_val, etype_val)
            for cat in cls.classify_water_system(dis_val, etype_val):
                if eid not in index[cat]:
                    index[cat].append(eid)
                if is_dedicated and cat.endswith("Plant"):
                    dedicated.setdefault(cat, []).append(eid)
        # Waterside Mapping Guidelines: equipment/loops reference the
        # dedicated (dummy) Plant system, e.g. BOILER_01 ->
        # hotWaterPlantRef:<HOT_WATER_PLANT id>. When such a Plant row
        # exists, it's the only valid target — the Boilers/Chillers/Towers
        # that would otherwise also match the category are dropped.
        if prefer_dedicated_plants:
            for cat, ids in dedicated.items():
                index[cat] = ids
        return index

    @classmethod
    def resolve_loop_refs_in_tags(
        cls,
        tags: List[str],
        loop_ids_by_type: Dict[str, List[str]],
        exclude_id: str = "",
        loop_levels: Optional[Dict[str, str]] = None,
        own_level: str = "",
    ) -> Tuple[List[str], List[str], bool]:
        """
        Resolves bare loop-ref tags ('hotLoopRef', 'chilledLoopRef',
        'condenserLoopRef' — Waterside Mapping Guidelines 'Tag Loop Ref')
        to the real water-loop equipment id, mirroring
        ``resolve_plant_refs_in_tags`` but one layer down (pump/equipment ->
        loop, rather than ->  plant). Resolves when EXACTLY ONE candidate
        loop of that category exists. When several exist (e.g. Primary +
        Secondary) and ``loop_levels`` ({loop id: 'plantPrimaryLoop'/...})
        plus ``own_level`` (this equipment's own level, e.g. a
        'HOT_W_SEC_P_01' pump -> 'plantSecondaryLoop') are given, the
        candidates are narrowed to the loop of the same level — per the
        guidelines a primary pump serves the primary loop, a secondary pump
        the secondary loop. Still-ambiguous cases are left bare and flagged.
        """
        changed = False
        notes: List[str] = []
        result: List[str] = []
        key_to_category = {
            "hotloopref": "hotWaterLoop",
            "chilledloopref": "chilledWaterLoop",
            "condenserloopref": "condenserWaterLoop",
            # Airside coil refs also point at the water LOOP (BBAI standard,
            # e.g. AHU_01 chilledCoilRef:<CHILLED_W id>).
            "hotcoilref": "hotWaterLoop",
            "chilledcoilref": "chilledWaterLoop",
        }
        for t in tags:
            t_str = t.strip()
            t_lower = t_str.lower()
            category = key_to_category.get(t_lower)
            if category is None:
                result.append(t_str)
                continue
            all_ids = loop_ids_by_type.get(category, [])
            is_self = bool(exclude_id) and exclude_id in all_ids
            ids = [i for i in all_ids if i != exclude_id]
            parent_level = cls._PARENT_LOOP_LEVEL.get(own_level, "")
            if is_self and loop_levels and parent_level:
                # A secondary/tertiary LOOP's own Tag Loop Ref points at its
                # parent loop (guideline: HOT_W_SEC_01 -> hotLoopRef:<HOT_W_01>).
                ids = [i for i in ids if loop_levels.get(i) == parent_level]
                is_self = False
            elif len(ids) > 1 and loop_levels and own_level:
                same_level = [i for i in ids if loop_levels.get(i) == own_level]
                if same_level:
                    ids = same_level
            if is_self:
                result.append(t_str)
                notes.append(f"{t_str}: equipment is itself part of this loop — no separate loop equipment to reference, left for manual review")
            elif len(ids) == 1:
                result.append(f"{t_str}:{ids[0]}")
                notes.append(f"filled {t_str}:{ids[0]}")
                changed = True
            elif len(ids) > 1:
                result.append(t_str)
                notes.append(f"{t_str}: multiple loops found ({','.join(ids)}) — verify which loop this equipment serves")
            else:
                result.append(t_str)
                notes.append(f"{t_str}: no matching water loop detected in project")

        result, std_changed = cls.standardize_ref_tags(result)
        if std_changed:
            changed = True
        return result, notes, changed
