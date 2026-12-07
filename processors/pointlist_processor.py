"""
pointlist_processor.py — Validates and corrects the PointList sheet in-place.

Step 1 — Duplicate Point Detection
    • Criteria  : same ``dis`` value OR same first-column identifier.
    • Action    : highlight duplicate rows yellow; add "Duplicate Point"
                  to the ``ValidationNotes`` column.

Step 2 — Missing fullTagSet Fill
    • Build a search key from prefix, equipName, pointDisName, objectType, unit.
    • Look up the key against columns ``bbPointName`` / ``primaryKey`` in the
      flat_Name_Convention sheet.
    • On match  : copy tag data from columns H–O, normalise, write to fullTagSet,
                  highlight the updated cell light-green, add "fullTagSet corrected".
    • No match  : add "No tag match found" to the ``ValidationNotes`` column.

Step 3 — fullTagset Column Correction (runs after Step 2)
    • enumConversion tag added/reformatted from Discovery CSV's ``possibleState``
      for bool/str kind points.
    • minVal/maxVal placeholder forced on every point.
    • readOnly / feedbackControl / feedbackRead tags added by dis/addressType pattern.
    • Extra spaces removed, duplicate tags removed.

Formatting is applied in-place on the original worksheet to preserve existing
cell values and formatting in unchanged cells.
"""
from __future__ import annotations

import json
import logging
import re
from typing import Any, Dict, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from config import DiscoveryCols, EquipListCols, FlatNameConvention, PointListCols, SheetNames
from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.base_processor import BaseProcessor
from utils.excel_formatter import (
    ACTION_FILL,
    CHANGED_FILL,
    DUPLICATE_FILL,
    LIGHT_GREEN_FILL,
    ORANGE_FILL,
    YELLOW_FILL,
    apply_standard_sheet_formatting,
    format_sheet_numeric_columns,
    highlight_cell,
    highlight_row,
    to_numeric_value,
)
from utils.tag_builder import TagBuilder


class PointListProcessor(BaseProcessor):
    """
    Reads PointList from an already-opened openpyxl Workbook, applies
    duplicate detection and fullTagSet correction, then writes changes
    back to the same worksheet without fully clearing it.
    """

    REQUIRED_MINMAX_TAGS = ["minVal:tobeFilledByAlgo", "maxVal:tobeFilledByAlgo"]

    # Waterside Mapping Guidelines — Heat Exchanger section: HX points are
    # always identified as Primary or Secondary side.
    _HX_KEYWORD_RE = re.compile(r"\b(hx|hex|heat\s*exchanger)\b", re.IGNORECASE)
    _HX_SIDE_RE = re.compile(r"\b(primary|secondary)\b", re.IGNORECASE)

    def _tag_heat_exchanger_points(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, Set[int]]:
        """
        For any PointList row belonging to a Heat Exchanger equipment (own
        dis/type contains 'HX'/'Heat Exchanger'), merges a bare 'primary' or
        'secondary' Haystack tag into fullTagSet when the point's own
        addressType/dis wording identifies which side it belongs to — per
        the Waterside Mapping Guidelines ("Heat Exchanger always have 2
        sides: Primary and Secondary. Those are identified at the point
        level under the system."). Never guesses a side when the point's
        own text doesn't say so.
        """
        flagged: Set[int] = set()
        equip_sheet = self._find_sheet(self._wb, SheetNames.EQUIP_LIST)
        if not equip_sheet:
            return df, flagged
        equip_df = self._ws_to_df(self._wb[equip_sheet])
        if equip_df.empty:
            return df, flagged
        equip_dis_col = self._find_col(equip_df, EquipListCols.EQUIP_ALTS)
        equip_type_col = self._find_col(equip_df, ["equipment_type", "asset_type", "equipmentType"])
        equip_id_col = self._find_col(equip_df, ["id", "Id", "ID"])
        equipid_col = self._find_col(df, ["equipId", "EquipId", "equip_id"])
        addr_col = self._find_col(df, PointListCols.ADDRESS_TYPE_ALTS)
        dis_col = self._find_col(df, PointListCols.DIS_ALTS)
        fts_col = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        if not equip_dis_col or not equip_id_col or not equipid_col or not fts_col:
            return df, flagged

        hx_ids: Set[str] = set()
        for _, row in equip_df.iterrows():
            rid = TagBuilder.normalize_id(row.get(equip_id_col, ""))
            if not rid:
                continue
            text = f"{TagBuilder.safe_str(row.get(equip_dis_col, ''))} " \
                   f"{TagBuilder.safe_str(row.get(equip_type_col, '')) if equip_type_col else ''}"
            if self._HX_KEYWORD_RE.search(text):
                hx_ids.add(rid)
        if not hx_ids:
            return df, flagged

        for idx in df.index:
            eqid = TagBuilder.normalize_id(df.at[idx, equipid_col])
            if not eqid or eqid not in hx_ids:
                continue
            probe_text = " ".join(filter(None, [
                TagBuilder.safe_str(df.at[idx, addr_col]) if addr_col else "",
                TagBuilder.safe_str(df.at[idx, dis_col]) if dis_col else "",
            ]))
            m = self._HX_SIDE_RE.search(probe_text)
            if not m:
                continue
            side_tag = m.group(1).lower()
            existing_tags = TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
            merged, changed = TagBuilder.merge_preserving_existing(existing_tags, [side_tag])
            if not changed:
                continue
            df.at[idx, fts_col] = ",".join(TagBuilder.dedupe_tags(merged))
            df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                df.at[idx, PointListCols.VALIDATION_NOTES],
                f"'{side_tag}' tag applied — Heat Exchanger {side_tag} side, per Waterside Mapping Guidelines",
            )
            flagged.add(int(idx))

        if flagged:
            self._info(f"  Heat Exchanger Primary/Secondary point tagging: tagged {len(flagged)} point(s).")
        return df, flagged

    # Known platform-level duplicate: the BBAI controller always exposes two
    # distinct Discovery equipment — 'Trane AI Control Status - <serial>' and
    # 'Trane AI Control LockOut - <serial>' — each with a single, identically
    # generic point (tisDisplayName 'Present Value'). Left to the normal
    # point-naming logic, both collapse to the SAME 'dis' (e.g.
    # '100-BBAI-BBAI_OVRD_CMD-AO-N' for both), creating a hard duplicate.
    # Matched by equipmentName substring (case-insensitive, serial-suffix
    # agnostic) and force-corrected to the canonical, distinct naming/tags.
    _BBAI_OVERRIDE_RULES: Dict[str, Dict[str, str]] = {
        "trane ai control status": {
            "dis": "100-BBAI-BBAI_OVRD_CMD-MV-N",
            "objectType": "MV",
            "kind": "enumerate",
            "unit": "N",
            "fullTagSet": (
                'override,controlBBAI,minVal:tobeFilledByAlgo,maxVal:tobeFilledByAlgo,'
                'hisMode:sampled,cmd,enumConversion:{"Live":1,"Baselining":2,'
                '"Setup In Progress":3,"Suspended":4,"Lockout":5,"Offline":6}'
            ),
        },
        "trane ai control lockout": {
            "dis": "100-BBAI-BBAI_OVRD_STS-MV-N",
            "objectType": "MV",
            "kind": "enumerate",
            "unit": "N",
            "fullTagSet": (
                'override,controlBBAI,minVal:tobeFilledByAlgo,maxVal:tobeFilledByAlgo,'
                'hisMode:sampled,run,enumConversion:{"Locked Out":1,"Normal":2},sp'
            ),
        },
    }

    # Known one-off points whose raw addressType text resolved to a
    # non-standard dis — matched by exact (normalized) addressType, with a
    # fallback substring match against the row's own current dis for cases
    # where addressType isn't present. "add_tags" are merged into fullTagSet
    # (never overwrites an existing tag with the same key). Reserved for
    # TRULY one-off/hardcoded-dis cases only — overrides that should apply
    # across ANY equipment instance (preserving that row's own equip name/
    # objectType/unit) belong in the generic
    # ``TagBuilder._KNOWN_POINT_NAME_OVERRIDES`` family instead (see
    # ``_correct_known_point_dis_overrides`` below).
    _KNOWN_POINT_DIS_OVERRIDES: Dict[str, Dict[str, str]] = {}

    def __init__(
        self,
        config: ProcessingConfig,
        result: ProcessingResult,
        wb: Workbook,
        flat_df: pd.DataFrame,
        discovery_df: Optional[pd.DataFrame] = None,
    ) -> None:
        super().__init__(config, result)
        self._wb           = wb
        self._flat_df      = flat_df       # flat_Name_Convention sheet as DataFrame
        self._discovery_df = discovery_df if discovery_df is not None else pd.DataFrame()

    # ─────────────────────────────────────────────────────────────────────────
    # Public entry point
    # ─────────────────────────────────────────────────────────────────────────

    def process(self) -> bool:
        self._info(f"Processing sheet: {SheetNames.POINT_LIST}")

        sheet_name = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if not sheet_name:
            self._error(
                f"Sheet '{SheetNames.POINT_LIST}' not found. "
                f"Available sheets: {self._wb.sheetnames}"
            )
            return False

        ws: Worksheet = self._wb[sheet_name]
        df = self._ws_to_df(ws)

        if df.empty:
            self._warn("PointList sheet is empty — nothing to process.")
            return True

        self.result.total_points = len(df)
        self._info(f"  Total points: {self.result.total_points}")

        # ── Ensure 'ValidationNotes' column exists in DataFrame ───────────────
        if PointListCols.VALIDATION_NOTES not in df.columns:
            df[PointListCols.VALIDATION_NOTES] = ""

        # ── Build column-index map (worksheet uses 1-based indices) ──────────
        # After any new column is added to df we update this map.
        col_map: Dict[str, int] = {
            name: idx + 1 for idx, name in enumerate(df.columns)
        }

        # Add 'ValidationNotes' header to worksheet if it is a new column
        corr_already_in_ws = PointListCols.VALIDATION_NOTES in [
            ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)
        ]
        if not corr_already_in_ws:
            new_col_idx = ws.max_column + 1
            ws.cell(row=1, column=new_col_idx).value = PointListCols.VALIDATION_NOTES
            col_map[PointListCols.VALIDATION_NOTES] = new_col_idx

        # ── Step 0: Known BBAI platform duplicate fix (runs before duplicate
        #    detection so the two points no longer collide on 'dis') ────────
        df, bbai_corrected_rows = self._correct_bbai_duplicate_points(df)
        df, known_dis_corrected_rows = self._correct_known_point_dis_overrides(df)
        df, occupancy_corrected_rows = self._correct_occupancy_active_points(df)
        df, rtu_space_temp_corrected_rows = self._correct_rtu_space_temp_points(df)
        df, occupancy_detailed_flagged_rows = self._flag_occupancy_detailed_duplicate(df)
        df, plant_point_flagged_rows = self._flag_points_under_plant_equipment(df)
        dis_force_write_rows = (
            bbai_corrected_rows | known_dis_corrected_rows
            | occupancy_corrected_rows | rtu_space_temp_corrected_rows
        )

        # ── Step 1: Duplicate detection ───────────────────────────────────────
        if self.config.enable_duplicate_detection:
            df = self._detect_duplicates(df)

        # ── Step 2: fullTagSet fill ───────────────────────────────────────────
        corrected_rows: Set[int] = set()
        if self.config.enable_fulltagset_correction:
            df, corrected_rows = self._fill_fulltagset(df)

        # ── Step 3: fullTagset column correction (runs after Step 2) ─────────
        if self.config.enable_fulltagset_column_correction:
            df, column_corrected_rows = self._correct_fulltagset_columns(df)
            corrected_rows |= column_corrected_rows

        # ── Waterside Mapping Guidelines: Heat Exchanger Primary/Secondary
        #    point-level tagging (runs after Step 3 so it builds on the
        #    final fullTagSet rather than being overwritten by it) ──────────
        df, hx_point_rows = self._tag_heat_exchanger_points(df)
        corrected_rows |= hx_point_rows

        # ── bool point with a >2-state enumConversion -> enumerate / MV ──
        df, multistate_rows = self._correct_multistate_bool_points(df)
        dis_force_write_rows |= multistate_rows

        corrected_rows |= dis_force_write_rows

        # ── Write changes back to worksheet in-place ──────────────────────────
        self._apply_to_worksheet(ws, df, corrected_rows, col_map, dis_force_write_rows)

        # ── Ensure numeric columns have number format ─────────────────────────
        format_sheet_numeric_columns(ws)

        # ── Standard formatting (header, freeze, filter, widths) ─────────────
        apply_standard_sheet_formatting(ws)

        self._info("  PointList processing complete.")
        return True

    # ─────────────────────────────────────────────────────────────────────────
    # Step 1 — Duplicate detection
    # ─────────────────────────────────────────────────────────────────────────

    def _correct_bbai_duplicate_points(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, Set[int]]:
        """
        Force-corrects the known 'Trane AI Control Status'/'Trane AI
        Control LockOut' BBAI duplicate (see ``_BBAI_OVERRIDE_RULES``) by
        looking up each row's Discovery equipmentName via its
        ``controllerId`` and rewriting dis/objectType/kind/unit/fullTagSet
        to the canonical, distinct values. Runs before duplicate detection
        so the corrected rows never trigger a false "Duplicate Point" flag.
        """
        corrected: Set[int] = set()
        ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
        if not ctrl_col or self._discovery_df.empty:
            return df, corrected

        eid_col = self._find_col(self._discovery_df, [DiscoveryCols.EQUIP_ID, "equipmentId"])
        ename_col = self._find_col(self._discovery_df, DiscoveryCols.EQUIP_ALTS)
        if not eid_col or not ename_col:
            return df, corrected

        ename_by_ctrl: Dict[str, str] = {}
        for _, drow in self._discovery_df.iterrows():
            eid = TagBuilder.safe_str(drow.get(eid_col, "")).lower()
            ename = TagBuilder.safe_str(drow.get(ename_col, ""))
            if eid and ename and eid not in ename_by_ctrl:
                ename_by_ctrl[eid] = ename

        dis_col = self._find_col(df, PointListCols.DIS_ALTS)
        fts_col = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        otype_col = "objectType" if "objectType" in df.columns else None
        kind_col = self._find_col(df, PointListCols.KIND_ALTS)
        unit_col = "unit" if "unit" in df.columns else None

        for idx in df.index:
            ctrl_val = TagBuilder.safe_str(df.at[idx, ctrl_col]).lower()
            if not ctrl_val:
                continue
            ename = ename_by_ctrl.get(ctrl_val, "").lower()
            if not ename:
                continue
            rule = next((r for key, r in self._BBAI_OVERRIDE_RULES.items() if key in ename), None)
            if not rule:
                continue

            if dis_col:
                df.at[idx, dis_col] = rule["dis"]
            if otype_col:
                df.at[idx, otype_col] = rule["objectType"]
            if kind_col:
                df.at[idx, kind_col] = rule["kind"]
            if unit_col:
                df.at[idx, unit_col] = rule["unit"]
            if fts_col:
                df.at[idx, fts_col] = rule["fullTagSet"]
            df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                df.at[idx, PointListCols.VALIDATION_NOTES],
                "BBAI platform duplicate resolved — dis/fullTagSet standardized",
            )
            corrected.add(int(idx))

        if corrected:
            self._info(f"  BBAI duplicate fix: corrected {len(corrected)} point(s).")
        return df, corrected

    def _correct_known_point_dis_overrides(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, Set[int]]:
        """
        Force-corrects known points whose raw addressType text resolved to a
        non-standard dis — standardizes dis (and merges any required tags
        into fullTagSet), flagged in ValidationNotes. Two independent
        sources, both checked here:
          1. ``_KNOWN_POINT_DIS_OVERRIDES`` — literal one-off overrides
             (exact addressType -> a fixed, fully-specified dis).
          2. ``TagBuilder.match_known_point_name_override`` — parametrized
             families (e.g. compressor per-leg Starts/Current-Draw points)
             that only resolve the PKEY segment; the rest of the existing
             dis (device/equip/objectType/unit) is preserved as-is.
        """
        corrected: Set[int] = set()
        dis_col = self._find_col(df, PointListCols.DIS_ALTS)
        addr_col = self._find_col(df, PointListCols.ADDRESS_TYPE_ALTS)
        fts_col = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        if not dis_col:
            return df, corrected
        otype_col = "objectType" if "objectType" in df.columns else None
        unit_col = "unit" if "unit" in df.columns else None

        for idx in df.index:
            addr_val_raw = TagBuilder.safe_str(df.at[idx, addr_col]) if addr_col else ""
            addr_val = addr_val_raw.strip().lower()
            dis_val = TagBuilder.safe_str(df.at[idx, dis_col])

            rule = self._KNOWN_POINT_DIS_OVERRIDES.get(addr_val) if self._KNOWN_POINT_DIS_OVERRIDES else None
            if not rule and dis_val:
                dis_lower = dis_val.lower()
                rule = next(
                    (r for key, r in self._KNOWN_POINT_DIS_OVERRIDES.items() if key in dis_lower),
                    None,
                )
            if rule and dis_val != rule["dis"]:
                df.at[idx, dis_col] = rule["dis"]
                note = f"dis standardized via known point naming override: '{dis_val}' -> '{rule['dis']}'"
                add_tags = rule.get("add_tags", "")
                if fts_col and add_tags:
                    existing_fts = TagBuilder.safe_str(df.at[idx, fts_col])
                    merged, tags_changed = TagBuilder.merge_preserving_existing(
                        TagBuilder.split_tags(existing_fts), TagBuilder.split_tags(add_tags)
                    )
                    if tags_changed:
                        df.at[idx, fts_col] = ",".join(merged)
                        note += f"; added tag(s): {add_tags}"
                df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                    df.at[idx, PointListCols.VALIDATION_NOTES], note
                )
                corrected.add(int(idx))
                continue

            if not (otype_col and unit_col):
                continue
            override_code = (
                TagBuilder.match_known_point_name_override(addr_val_raw)
                or TagBuilder.match_known_point_name_override(dis_val)
            )
            if not override_code:
                continue
            new_dis = self._rebuild_dis_pkey_segment(
                dis_val, override_code,
                TagBuilder.safe_str(df.at[idx, otype_col]),
                TagBuilder.safe_str(df.at[idx, unit_col]),
            )
            if not new_dis or new_dis == dis_val:
                continue
            df.at[idx, dis_col] = new_dis
            note = f"dis standardized via known point naming override: '{dis_val}' -> '{new_dis}'"
            if fts_col:
                existing_fts = TagBuilder.safe_str(df.at[idx, fts_col])
                standard_tags = TagBuilder.standard_tags_for_known_point(override_code)
                if standard_tags:
                    merged, tags_changed = TagBuilder.merge_preserving_existing(
                        TagBuilder.split_tags(existing_fts), TagBuilder.split_tags(standard_tags)
                    )
                    if tags_changed:
                        df.at[idx, fts_col] = ",".join(merged)
                        note += f"; added standard tag(s) for '{override_code}'"
            df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                df.at[idx, PointListCols.VALIDATION_NOTES], note
            )
            corrected.add(int(idx))

        if corrected:
            self._info(f"  Known point dis override: corrected {len(corrected)} point(s).")
        return df, corrected

    @staticmethod
    def _rebuild_dis_pkey_segment(dis_val: str, new_pkey: str, otype_val: str, unit_val: str) -> str:
        """
        Replaces just the PKEY segment of an existing PointList dis
        ("<device>-<equip>-<PKEY>-<objectType>-<unit>") with *new_pkey*,
        preserving everything else. PKEY/objectType/unit tokens never
        contain a literal hyphen (always underscores — same convention
        relied on by ``EquipSyncProcessor._rename_equip_segment``), so the
        equip-name segment — even if IT contains embedded hyphens — is
        reliably "everything between the leading device-number token and
        the second-to-last token". Returns '' (never guesses) if the dis
        doesn't look like a standard 5+-segment dis, or its trailing
        objectType/unit don't match the row's own columns.
        """
        if not dis_val or not new_pkey:
            return ""
        parts = dis_val.split("-")
        if len(parts) < 4:
            return ""
        if otype_val and parts[-2] != otype_val:
            return ""
        if unit_val and parts[-1] != unit_val:
            return ""
        middle = parts[1:-2]
        if len(middle) < 2:
            return ""
        equip_part = "-".join(middle[:-1])
        return "-".join([parts[0], equip_part, new_pkey, parts[-2], parts[-1]])

    @staticmethod
    def _rebuild_dis_objecttype_segment(dis_val: str, new_otype: str, old_otype_val: str, unit_val: str) -> str:
        """
        Replaces just the objectType segment of an existing PointList dis
        ("<device>-<equip>-<PKEY>-<objectType>-<unit>") with *new_otype*,
        preserving everything else. Returns '' (never guesses) if the dis
        doesn't look like a standard 4+-segment dis, or its trailing
        objectType/unit don't match the row's own columns.
        """
        if not dis_val or not new_otype:
            return ""
        parts = dis_val.split("-")
        if len(parts) < 4:
            return ""
        if old_otype_val and parts[-2] != old_otype_val:
            return ""
        if unit_val and parts[-1] != unit_val:
            return ""
        parts[-2] = new_otype
        return "-".join(parts)

    def _correct_occupancy_active_points(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, Set[int]]:
        """
        "Occupancy: Active" points must always be objectType 'MV'/kind
        'enumerate' (never 'BI'/'bool') per project Haystack standard —
        matched by the raw addressType text (tolerant of colon-spacing
        variants), regardless of which equipment it belongs to.
        """
        corrected: Set[int] = set()
        addr_col = self._find_col(df, PointListCols.ADDRESS_TYPE_ALTS)
        dis_col = self._find_col(df, PointListCols.DIS_ALTS)
        if not addr_col or "objectType" not in df.columns or "kind" not in df.columns:
            return df, corrected
        unit_col = "unit" if "unit" in df.columns else None
        pattern = re.compile(r"^occupancy\s*:\s*active$", re.IGNORECASE)

        for idx in df.index:
            addr_val = TagBuilder.safe_str(df.at[idx, addr_col]).strip()
            if not pattern.match(addr_val):
                continue
            old_otype = TagBuilder.safe_str(df.at[idx, "objectType"])
            old_kind = TagBuilder.safe_str(df.at[idx, "kind"])
            if old_otype == "MV" and old_kind.lower() == "enumerate":
                continue  # already correct
            unit_val = TagBuilder.safe_str(df.at[idx, unit_col]) if unit_col else ""
            dis_val = TagBuilder.safe_str(df.at[idx, dis_col]) if dis_col else ""
            new_dis = self._rebuild_dis_objecttype_segment(dis_val, "MV", old_otype, unit_val) if dis_col else ""
            df.at[idx, "objectType"] = "MV"
            df.at[idx, "kind"] = "enumerate"
            if new_dis:
                df.at[idx, dis_col] = new_dis
            df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                df.at[idx, PointListCols.VALIDATION_NOTES],
                "'Occupancy: Active' standardized: objectType BI->MV, kind bool->enumerate"
                + (f", dis updated to '{new_dis}'" if new_dis else ""),
            )
            corrected.add(int(idx))

        if corrected:
            self._info(f"  'Occupancy: Active' standardization: corrected {len(corrected)} point(s).")
        return df, corrected

    def _correct_multistate_bool_points(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, Set[int]]:
        """
        A point with kind 'bool' whose enumConversion (from Discovery
        possibleState) has MORE than 2 states is really multi-state (e.g.
        OPER_MODE_STS with 16 modes): set kind 'enumerate' and objectType
        'MV', and update the objectType segment of dis to match. Runs after
        the enumConversion tag is added (fullTagset column corrections).
        """
        corrected: Set[int] = set()
        fts_col = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        kind_col = self._find_col(df, PointListCols.KIND_ALTS)
        dis_col = self._find_col(df, PointListCols.DIS_ALTS)
        if not fts_col or not kind_col or "objectType" not in df.columns:
            return df, corrected
        unit_col = "unit" if "unit" in df.columns else None
        for idx in df.index:
            if TagBuilder.safe_str(df.at[idx, kind_col]).strip().lower() != "bool":
                continue
            enum_tags = [
                t for t in TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
                if t.split(":")[0].strip().strip('"').lower() == "enumconversion"
            ]
            states = max((len(self._extract_enum_mapping(t)) for t in enum_tags), default=0)
            if states <= 2:
                continue
            old_otype = TagBuilder.safe_str(df.at[idx, "objectType"])
            dis_val = TagBuilder.safe_str(df.at[idx, dis_col]) if dis_col else ""
            unit_val = TagBuilder.safe_str(df.at[idx, unit_col]) if unit_col else ""
            new_dis = self._rebuild_dis_objecttype_segment(dis_val, "MV", old_otype, unit_val) if dis_col else ""
            df.at[idx, kind_col] = "enumerate"
            df.at[idx, "objectType"] = "MV"
            if new_dis:
                df.at[idx, dis_col] = new_dis
            df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                df.at[idx, PointListCols.VALIDATION_NOTES],
                f"multi-state point: enumConversion has {states} states — kind bool->enumerate, "
                f"objectType {old_otype or '?'}->MV" + (f", dis updated to '{new_dis}'" if new_dis else ""),
            )
            corrected.add(int(idx))
        if corrected:
            self._info(f"  Multi-state bool points: {len(corrected)} set to kind enumerate / objectType MV.")
        return df, corrected

    @staticmethod
    def _equip_segment_from_dis(dis_val: str) -> str:
        """Extract the equip-name segment from a standard '<device>-<equip>-<PKEY>-<objectType>-<unit>' dis."""
        parts = (dis_val or "").split("-")
        if len(parts) < 4:
            return ""
        return "-".join(parts[1:-2])

    @staticmethod
    def _is_rtu_equip_segment(equip_seg: str) -> bool:
        """True when the equip segment's own BB code prefix is 'RTU' (e.g. 'RTU_02')."""
        m = re.match(r"^(.+?)_(\d+)$", equip_seg or "")
        code = (m.group(1) if m else (equip_seg or "")).upper()
        return code == "RTU"

    def _correct_rtu_space_temp_points(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, Set[int]]:
        """
        RTUs must have TWO distinct Space Temp points: "Space Temp BAS (DP)"
        (the writable BAS override) -> ``ROOM_TEMP``, and "Space Temp" (the
        raw sensor reading) -> ``ROOM_TEMP_READ`` + ``readOnly`` tag. Other
        equipment (e.g. VAV) keep the normal flat_Name_Convention-resolved
        "Space Temp" -> ``ROOM_TEMP`` mapping untouched — this only overrides
        the RTU case, where a single "Space Temp" PKEY would otherwise
        collide with (or be mistaken for) the writable BAS point.
        """
        corrected: Set[int] = set()
        addr_col = self._find_col(df, PointListCols.ADDRESS_TYPE_ALTS)
        dis_col = self._find_col(df, PointListCols.DIS_ALTS)
        fts_col = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
        if not addr_col or not dis_col:
            return df, corrected
        otype_col = "objectType" if "objectType" in df.columns else None
        unit_col = "unit" if "unit" in df.columns else None
        read_pattern = re.compile(r"^space\s*temp$", re.IGNORECASE)
        bas_pattern = re.compile(r"^space\s*temp\s*bas\s*\(\s*dp\s*\)$", re.IGNORECASE)

        read_rows_by_ctrl: Dict[str, int] = {}
        bas_ctrls: Set[str] = set()

        for idx in df.index:
            dis_val = TagBuilder.safe_str(df.at[idx, dis_col])
            equip_seg = self._equip_segment_from_dis(dis_val)
            if not self._is_rtu_equip_segment(equip_seg):
                continue
            addr_val = TagBuilder.safe_str(df.at[idx, addr_col]).strip()
            ctrl_val = TagBuilder.safe_str(df.at[idx, ctrl_col]).lower() if ctrl_col else ""
            old_otype = TagBuilder.safe_str(df.at[idx, otype_col]) if otype_col else ""
            unit_val = TagBuilder.safe_str(df.at[idx, unit_col]) if unit_col else ""

            if read_pattern.match(addr_val):
                new_dis = self._rebuild_dis_pkey_segment(dis_val, "ROOM_TEMP_READ", old_otype, unit_val)
                if new_dis and new_dis != dis_val:
                    df.at[idx, dis_col] = new_dis
                    if fts_col:
                        existing = TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
                        merged, tags_changed = TagBuilder.merge_preserving_existing(existing, ["readOnly"])
                        if tags_changed:
                            df.at[idx, fts_col] = ",".join(merged)
                    df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                        df.at[idx, PointListCols.VALIDATION_NOTES],
                        f"RTU 'Space Temp' standardized to ROOM_TEMP_READ (readOnly): '{dis_val}' -> '{new_dis}'",
                    )
                    corrected.add(int(idx))
                if ctrl_val:
                    read_rows_by_ctrl[ctrl_val] = int(idx)
            elif bas_pattern.match(addr_val):
                new_dis = self._rebuild_dis_pkey_segment(dis_val, "ROOM_TEMP", old_otype, unit_val)
                if new_dis and new_dis != dis_val:
                    df.at[idx, dis_col] = new_dis
                    df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                        df.at[idx, PointListCols.VALIDATION_NOTES],
                        f"RTU 'Space Temp BAS (DP)' standardized to ROOM_TEMP: '{dis_val}' -> '{new_dis}'",
                    )
                    corrected.add(int(idx))
                if ctrl_val:
                    bas_ctrls.add(ctrl_val)

        # Flag any RTU with a 'Space Temp' (ROOM_TEMP_READ) point but no
        # matching 'Space Temp BAS (DP)' point — note on the existing row
        # since there's no missing-point row to attach it to directly.
        for ctrl_val, idx in read_rows_by_ctrl.items():
            if ctrl_val in bas_ctrls:
                continue
            df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                df.at[idx, PointListCols.VALIDATION_NOTES],
                "RTU is missing the 'Space Temp BAS (DP)' point (-> ROOM_TEMP, writable) — "
                "note in ticket's Mapping Updates/Notes column to request it be added",
            )
            corrected.add(idx)

        if corrected:
            self._info(f"  RTU Space Temp standardization: corrected/flagged {len(corrected)} point(s).")
        return df, corrected

    def _flag_occupancy_detailed_duplicate(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, Set[int]]:
        """
        "Occupancy: Detailed" (objectType MI, raw multistate sensor) is a
        redundant duplicate of "Occupancy: Active" (objectType MV,
        standardized enumerate point — see
        ``_correct_occupancy_active_points``) whenever BOTH exist for the
        SAME equipment: both resolve to the same PKEY (e.g. OCC_MODE_STS),
        so the raw MI reading is a candidate for deletion once the
        standardized MV point is present. Flagged via the existing
        "candidate for deletion" ValidationNotes convention (auto-highlighted
        ORANGE by ``_apply_to_worksheet`` — same mechanism as the AddressType
        (AI)/Config deletable check), never silently removed.
        """
        flagged: Set[int] = set()
        addr_col = self._find_col(df, PointListCols.ADDRESS_TYPE_ALTS)
        dis_col = self._find_col(df, PointListCols.DIS_ALTS)
        ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
        if not addr_col:
            return df, flagged
        active_pattern = re.compile(r"^occupancy\s*:\s*active$", re.IGNORECASE)
        detailed_pattern = re.compile(r"^occupancy\s*:\s*detailed$", re.IGNORECASE)

        active_keys: Set[str] = set()
        detailed_rows: Dict[str, int] = {}
        for idx in df.index:
            addr_val = TagBuilder.safe_str(df.at[idx, addr_col]).strip()
            dis_val = TagBuilder.safe_str(df.at[idx, dis_col]) if dis_col else ""
            key = (
                TagBuilder.safe_str(df.at[idx, ctrl_col]).lower()
                if ctrl_col and TagBuilder.safe_str(df.at[idx, ctrl_col])
                else self._equip_segment_from_dis(dis_val)
            )
            if not key:
                continue
            if active_pattern.match(addr_val):
                active_keys.add(key)
            elif detailed_pattern.match(addr_val):
                detailed_rows[key] = int(idx)

        for key, idx in detailed_rows.items():
            if key not in active_keys:
                continue
            df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                df.at[idx, PointListCols.VALIDATION_NOTES],
                "'Occupancy: Detailed' duplicates 'Occupancy: Active' for this equipment — candidate for deletion",
            )
            flagged.add(idx)

        if flagged:
            self._info(f"  'Occupancy: Detailed' duplicate check: flagged {len(flagged)} point(s) for deletion.")
        return df, flagged

    def _flag_points_under_plant_equipment(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, Set[int]]:
        """
        Waterside Mapping Guidelines: "NO POINTS should be mapped under
        HOT_WATER_PLANT / CHILLED_WATER_PLANT / CONDENSER_WATER_PLANT on the
        pointList — this system should only be found on the equipmentList."
        Flags (ValidationNotes note — never deletes/moves) any PointList row
        whose own equipment resolves to a water-Plant-category equipment,
        using the same shared classifier EquipListProcessor uses
        (``TagBuilder.classify_water_system``) so both agree on what counts
        as a Plant.
        """
        flagged: Set[int] = set()
        equip_sheet = self._find_sheet(self._wb, SheetNames.EQUIP_LIST)
        if not equip_sheet:
            return df, flagged
        equip_df = self._ws_to_df(self._wb[equip_sheet])
        if equip_df.empty:
            return df, flagged
        dis_col = self._find_col(equip_df, EquipListCols.EQUIP_ALTS)
        type_col = self._find_col(equip_df, ["equipment_type", "asset_type", "equipmentType"])
        id_col = self._find_col(equip_df, ["id", "Id", "ID"])
        equipid_col = self._find_col(df, ["equipId", "EquipId", "equip_id"])
        if not dis_col or not id_col or not equipid_col:
            return df, flagged

        index = TagBuilder.build_water_system_index(equip_df, dis_col, id_col, type_col or "")
        plant_ids: Set[str] = set()
        for cat in ("hotWaterPlant", "chilledWaterPlant", "condenserWaterPlant", "steamPlant"):
            plant_ids.update(index.get(cat, []))
        if not plant_ids:
            return df, flagged

        id_to_dis: Dict[str, str] = {}
        id_to_type: Dict[str, str] = {}
        for _, row in equip_df.iterrows():
            rid = TagBuilder.normalize_id(row.get(id_col, ""))
            if rid:
                dis_val = TagBuilder.safe_str(row.get(dis_col, ""))
                type_val = TagBuilder.safe_str(row.get(type_col, "")) if type_col else ""
                id_to_dis.setdefault(rid, dis_val)
                id_to_type.setdefault(rid, type_val)

        # classify_water_system's keyword lists (chiller/boiler/tower, etc.)
        # are deliberately broad — also used elsewhere to resolve OTHER
        # equipment's bare plant-ref tags, where a real physical unit like a
        # Chiller can legitimately stand in as "the plant" when no dedicated
        # Plant/manager grouping object exists on the project. But that same
        # broad match wrongly catches real equipment (CHILLER_01, BOILER_01,
        # COOLING_TOWER_01) here, which DO legitimately have their own
        # points — only a true dedicated Plant/system object (dis/type
        # literally containing "plant") should have NO points per the
        # Waterside Mapping Guidelines, so narrow the flagged set to those.
        plant_ids = {
            pid for pid in plant_ids
            if TagBuilder.is_dedicated_plant_object(id_to_dis.get(pid, ""), id_to_type.get(pid, ""))
        }
        if not plant_ids:
            return df, flagged

        for idx in df.index:
            eqid = TagBuilder.normalize_id(df.at[idx, equipid_col])
            if not eqid or eqid not in plant_ids:
                continue
            plant_dis = id_to_dis.get(eqid, eqid)
            note = (
                f"Point mapped under Plant-level equipment '{plant_dis}' — per Waterside Mapping "
                "Guidelines, plants should have NO points on pointList; verify this point's "
                "equipment assignment"
            )
            df.at[idx, PointListCols.VALIDATION_NOTES] = TagBuilder.append_note(
                df.at[idx, PointListCols.VALIDATION_NOTES], note
            )
            flagged.add(idx)

        if flagged:
            self._info(f"  Waterside Mapping Guidelines check: flagged {len(flagged)} point(s) mapped under Plant-level equipment.")
        return df, flagged

    def _detect_duplicates(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Mark rows with duplicate ``dis`` values or duplicate first-column
        identifiers as "Duplicate Point" in the ValidationNotes column.
        """
        dis_col = self._find_col(df, PointListCols.DIS_ALTS)
        id_col  = df.columns[0] if len(df.columns) > 0 else None

        dup_mask = pd.Series(False, index=df.index)

        if dis_col:
            valid_dis = df[dis_col].notna() & (
                df[dis_col].astype(str).str.strip() != ""
            )
            dup_mask |= valid_dis & df.duplicated(subset=[dis_col], keep=False)

        if id_col and id_col != dis_col:
            valid_id = df[id_col].notna() & (
                df[id_col].astype(str).str.strip() != ""
            )
            dup_mask |= valid_id & df.duplicated(subset=[id_col], keep=False)

        n_dups = int(dup_mask.sum())
        if n_dups:
            df.loc[dup_mask, PointListCols.VALIDATION_NOTES] = df.loc[
                dup_mask, PointListCols.VALIDATION_NOTES
            ].apply(lambda v: TagBuilder.append_note(v, "Duplicate Point"))
            self.result.duplicate_points = n_dups
            self._info(f"  Duplicates found: {n_dups}")
        else:
            self._info("  No duplicate points found.")

        return df

    # ─────────────────────────────────────────────────────────────────────────
    # Step 2 — fullTagSet fill
    # ─────────────────────────────────────────────────────────────────────────

    def _fill_fulltagset(
        self, df: pd.DataFrame
    ) -> Tuple[pd.DataFrame, Set[int]]:
        """
        For every row, build a search key and look up flat_Name_Convention.

        A blank fullTagSet is filled outright. A NON-blank fullTagSet (e.g.
        one that only carries a traceability marker like ``pointTag:X`` from
        an upstream tool, or a partially-tagged value) is MERGED with the
        matched flat_Name_Convention tags — existing tags/keys are always
        preserved as-is, only genuinely missing tags are appended — so this
        never discards or overwrites anything already in the cell.

        Returns the modified DataFrame and the set of df-index values that
        were corrected.
        """
        # Resolve the actual column name using case-insensitive alternatives
        fts_col  = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        corr_col = PointListCols.VALIDATION_NOTES

        if not fts_col:
            self._warn(
                f"Column 'fullTagSet' (tried: {PointListCols.FULL_TAG_SET_ALTS}) "
                f"not found in PointList — skipping fill. "
                f"Available columns: {list(df.columns)}"
            )
            return df, set()

        equip_col = self._find_col(df, PointListCols.EQUIP_ALTS)
        pdis_col  = self._find_col(df, PointListCols.POINT_DIS_ALTS)
        otype_col = "objectType" if "objectType" in df.columns else None
        unit_col  = "unit"       if "unit"       in df.columns else None
        pfx_col   = "prefix"     if "prefix"     in df.columns else None

        lookup = self._build_flat_lookup()
        if not lookup:
            self._warn("flat_Name_Convention lookup is empty — skipping fullTagSet fill.")
            return df, set()

        corrected_rows: Set[int] = set()

        for idx in df.index:
            row = df.loc[idx]
            prefix    = TagBuilder.safe_str(row[pfx_col])   if pfx_col   else ""
            equip     = TagBuilder.safe_str(row[equip_col]) if equip_col else ""
            point_dis = TagBuilder.safe_str(row[pdis_col])  if pdis_col  else ""
            otype     = TagBuilder.safe_str(row[otype_col]) if otype_col else ""
            unit      = TagBuilder.safe_str(row[unit_col])  if unit_col  else ""
            existing  = TagBuilder.safe_str(row.get(fts_col, ""))

            # pdis_col falls back to the full 'dis' column when no separate
            # pointDisName exists — extract just the PKEY segment so lookups
            # never search on the whole compound dis string.
            pdis_parts = point_dis.split("-")
            p_dis = pdis_parts[2] if len(pdis_parts) >= 3 else point_dis

            search_key  = TagBuilder.build_search_key(prefix, equip, p_dis, otype, unit)
            matched_tags = TagBuilder.lookup_tags(lookup, search_key, p_dis)

            if matched_tags:
                matched_list = TagBuilder.split_tags(matched_tags)
                writable_val = TagBuilder.safe_str(row.get("writable", "")) if "writable" in df.columns else ""
                resolved_matched, _ = TagBuilder.resolve_sensor_sp(
                    matched_list, dis=search_key, object_type=otype, writable=writable_val, point_name=point_dis
                )
                existing_list = TagBuilder.split_tags(existing)
                merged, changed = TagBuilder.merge_preserving_existing(existing_list, resolved_matched)
                if changed:
                    # Re-resolve: merging flat's tags onto a pre-existing tag
                    # set can reintroduce a 'sensor'+'sp' conflict (e.g. the
                    # existing cell already has 'sensor' while the flat match
                    # resolves to 'sp' for this row) — never leave both tags
                    # present simultaneously.
                    merged, _ = TagBuilder.resolve_sensor_sp(
                        merged, dis=search_key, object_type=otype, writable=writable_val, point_name=point_dis
                    )
                    df.at[idx, fts_col]  = ",".join(merged)
                    note = "fullTagSet corrected" if not existing else "fullTagSet updated from flat_Name_Convention"
                    df.at[idx, corr_col] = TagBuilder.append_note(df.at[idx, corr_col], note)
                    corrected_rows.add(int(idx))
                    self.result.fulltagset_corrections += 1
            elif not existing:
                df.at[idx, corr_col] = TagBuilder.append_note(
                    df.at[idx, corr_col], "No tag match found"
                )

        self._info(
            f"  fullTagSet corrections applied: {self.result.fulltagset_corrections}"
        )
        return df, corrected_rows


    # ─────────────────────────────────────────────────────────────────────────
    # Step 3 — fullTagset column correction
    # ─────────────────────────────────────────────────────────────────────────

    def _correct_fulltagset_columns(
        self, df: pd.DataFrame
    ) -> Tuple[pd.DataFrame, Set[int]]:
        """
        Applies a battery of fullTagSet correction rules to every PointList row:

          1. ``enumConversion`` added (from Discovery CSV ``possibleState``) for
             bool/str kind points, and reformatted if already present.
          2. ``minVal``/``maxVal`` placeholder tags forced on every point.
          3. ``readOnly`` / ``feedbackControl`` / ``feedbackRead`` tags added
             based on ``dis`` / ``addressType`` naming patterns.
          4. Extra spaces between tags removed.
          5. Duplicate tags removed.
        """
        fts_col = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        corr_col = PointListCols.VALIDATION_NOTES

        if not fts_col:
            self._warn(
                "Column 'fullTagSet' not found — skipping fullTagset column correction."
            )
            return df, set()

        dis_col   = self._find_col(df, PointListCols.DIS_ALTS)
        addr_col  = self._find_col(df, PointListCols.ADDRESS_TYPE_ALTS)
        kind_col  = self._find_col(df, PointListCols.KIND_ALTS)
        otype_col = "objectType" if "objectType" in df.columns else None
        writable_col = self._find_col(df, ["writable", "Writable"])
        if writable_col:
            df[writable_col] = df[writable_col].astype(object)
        ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
        paddr_col = self._find_col(df, ["pointAddress", "PointAddress", "point_address"])

        possible_state_lookup = self._build_possible_state_lookup()

        modified_rows: Set[int] = set()

        for idx in df.index:
            row = df.loc[idx]
            current = TagBuilder.safe_str(row.get(fts_col, ""))
            tags = TagBuilder.split_tags(current)
            notes: List[str] = []

            dis_val   = TagBuilder.safe_str(row[dis_col])  if dis_col  else ""
            addr_val  = TagBuilder.safe_str(row[addr_col]) if addr_col else ""
            kind_val  = TagBuilder.safe_str(row[kind_col]).lower() if kind_col else ""
            otype_val = TagBuilder.safe_str(row[otype_col]) if otype_col else ""
            w_val     = TagBuilder.safe_str(row.get("writable", "")) if "writable" in df.columns else ""

            # ── Check 1: Deletable check for addressType with (AI) / config.. ──
            if TagBuilder.is_deletable_addresstype(addr_val):
                notes.append("AddressType with (AI)/Config — candidate for deletion")

            # ── Check 2: only '.. DP' points are writable -> writable=1.
            #    '.. TIS' points are left as they are in the Haystack file. ──
            if TagBuilder.is_dp_addresstype(addr_val):
                if writable_col:
                    old_w = str(row.get(writable_col, "")).strip()
                    if old_w not in ("1", "1.0"):
                        df.at[idx, writable_col] = 1
                        w_val = "1"
                        notes.append("writable set to 1 (DP)")

            # ── sensor|sp tag resolution to standard 'sp' or 'sensor' ────────
            tags, sp_changed = TagBuilder.resolve_sensor_sp(
                tags, dis=dis_val, object_type=otype_val, writable=w_val, point_name=addr_val
            )
            if sp_changed:
                notes.append("sensor|sp tag corrected to standard format")

            # ── readOnly / feedbackControl / feedbackRead by pkey/addressType ──
            # feedbackRead is checked first: a 'FDBACK_READ' dis (or a
            # '(Feedback)' addressType) must get ONLY feedbackRead, never
            # readOnly too, even though it also contains the '_READ' token.
            is_feedback_read = bool(
                (dis_val and re.search(r"(?:^|[_\-])F(?:EE)?DBACK_READ(?:$|[_\-])", dis_val, re.IGNORECASE))
                or (addr_val and re.search(r"\(\s*feedback\s*\)", addr_val, re.IGNORECASE))
            )
            if (
                dis_val
                and re.search(r"(?:^|[_\-])READ(?:$|[_\-])", dis_val, re.IGNORECASE)
                and not is_feedback_read
            ):
                tags, added = TagBuilder.add_tag_if_missing(tags, "readOnly")
                if added:
                    notes.append("readOnly tag added")
            if (
                (dis_val and re.search(r"(?:^|[_\-])F(?:EE)?DBACK_CTRL(?:$|[_\-])", dis_val, re.IGNORECASE))
                or (addr_val and re.search(r"\(\s*tis\s*\)", addr_val, re.IGNORECASE))
            ):
                tags, added = TagBuilder.add_tag_if_missing(tags, "feedbackControl")
                if added:
                    notes.append("feedbackControl tag added")
            if is_feedback_read:
                tags, added = TagBuilder.add_tag_if_missing(tags, "feedbackRead")
                if added:
                    notes.append("feedbackRead tag added")

            # ── contradictory tags: cmd vs sensor / readOnly ──────────────────
            tags, cmd_fixed = TagBuilder.resolve_cmd_conflicts(
                tags, dis=dis_val, address_type=addr_val, object_type=otype_val, writable=w_val
            )
            if cmd_fixed:
                notes.append("contradictory cmd vs sensor/readOnly tags resolved")

            # ── minVal/maxVal placeholder forced on every point (replaces any
            #    existing minVal/maxVal tag, regardless of its value) ──────────
            tags, changed = self._force_minmax_placeholders(tags)
            if changed:
                notes.append("minVal/maxVal placeholder added")

            # ── enumConversion added for bool/enumerate kind points ────────────
            if kind_val in ("bool", "enumerate", "enum", "str", "string"):
                has_enum = any(
                    t.split(":")[0].strip().strip('"').lower() == "enumconversion"
                    for t in tags
                )
                if not has_enum:
                    enum_tag = self._build_enum_conversion_tag(dis_val, addr_val, possible_state_lookup)
                    if enum_tag:
                        tags.append(enum_tag)
                        notes.append("enumConversion tag added")

            # ── recheck / reformat any enumConversion tag already present ──────
            tags, reformatted = self._reformat_enum_conversion_tags(tags)
            if reformatted:
                notes.append("enumConversion format corrected")

            # ── enumConversion verified against the BMS (this point's own
            #    Discovery possibleState); the fixed 'known mapping' correction
            #    is only used when the BMS has no states for the point ─────────
            ctrl_val = TagBuilder.safe_str(row.get(ctrl_col, "")) if ctrl_col else ""
            paddr_val = TagBuilder.safe_str(row.get(paddr_col, "")) if paddr_col else ""
            tags, bms_note, bms_verified = self._verify_enum_from_bms(
                tags, ctrl_val, paddr_val, otype_val, possible_state_lookup, kind_val, dis_val
            )
            if bms_note:
                notes.append(bms_note)
            if not bms_verified:
                tags, enum_corrected = TagBuilder.correct_known_enum_mappings(tags)
                if enum_corrected:
                    notes.append("enumConversion mapping corrected (Occupied/Unoccupied 2-state → 5-state standard)")
                if re.search(r"(?:^|-)(OPER_MODE|OCC_MODE|HVAC_MODE)", dis_val) and any(
                    t.split(":")[0].strip().strip('"').lower() == "enumconversion" for t in tags
                ):
                    notes.append("enumConversion not verified — no possibleState for this point in the BMS export; verify in BMS")

            # ── standardize Ref tags per Project Haystack standard ───────────────
            tags, ref_standardized = TagBuilder.standardize_ref_tags(tags)
            if ref_standardized:
                notes.append("Ref tags standardized to Haystack @id format")

            # ── remove extra spaces + duplicate tags ───────────────────────────
            tags = TagBuilder.dedupe_tags(tags)
            new_fts = ",".join(tags)

            if new_fts != current:
                df.at[idx, fts_col] = new_fts
                note = "; ".join(notes) if notes else "fullTagset column corrected"
                df.at[idx, corr_col] = TagBuilder.append_note(df.at[idx, corr_col], note)
                modified_rows.add(int(idx))
                self.result.fulltagset_corrections += 1
                self.result.fulltagset_column_corrections += 1
            elif notes:
                df.at[idx, corr_col] = TagBuilder.append_note(df.at[idx, corr_col], "; ".join(notes))
                modified_rows.add(int(idx))
                self.result.fulltagset_corrections += 1

        self._info(
            f"  fullTagset column corrections applied: {len(modified_rows)}"
        )
        return df, modified_rows

    def _force_minmax_placeholders(self, tags: List[str]) -> Tuple[List[str], bool]:
        """
        Force ``minVal:tobeFilledByAlgo`` / ``maxVal:tobeFilledByAlgo`` onto every
        point, replacing any existing ``minVal``/``maxVal`` tag (with a real
        value or otherwise) rather than merely adding it when missing.
        """
        placeholders = {
            r.split(":")[0].strip().lower(): r for r in self.REQUIRED_MINMAX_TAGS
        }
        changed = False
        kept: List[str] = []
        satisfied: Set[str] = set()

        for t in tags:
            key = t.split(":")[0].strip().lower()
            if key in placeholders:
                if t.strip() == placeholders[key]:
                    kept.append(t.strip())
                    satisfied.add(key)
                else:
                    changed = True  # existing minVal/maxVal tag (real value) replaced
            else:
                kept.append(t)

        for key, placeholder in placeholders.items():
            if key not in satisfied:
                kept.append(placeholder)
                changed = True

        return kept, changed

    def _build_possible_state_lookup(self) -> Dict[str, Dict[str, str]]:
        """
        Build two lookups from Discovery CSV's ``possibleState`` column:

          * ``by_tis``  — keyed by ``tisDisplayName`` (exact match against
            PointList's ``addressType`` text — the most reliable join key).
          * ``by_bbai`` — keyed by ``bbaiPointName`` (fallback: matched as a
            substring segment of PointList's ``dis``).
        """
        by_tis: Dict[str, str] = {}
        by_bbai: Dict[str, str] = {}
        by_point: Dict[Tuple[str, str], str] = {}   # (equipmentId, propertyId) -> possibleState of THAT point
        df = self._discovery_df
        if df is None or df.empty:
            return {"by_tis": by_tis, "by_bbai": by_bbai, "by_point": by_point}

        ps_col  = self._find_col(df, [DiscoveryCols.POSSIBLE_STATE])
        tis_col = self._find_col(df, DiscoveryCols.TIS_ALTS)
        bb_col  = self._find_col(df, ["bbaiPointName"])
        eid_col = self._find_col(df, [DiscoveryCols.EQUIP_ID, "equipmentId"])
        pid_col = self._find_col(df, ["propertyId", "PropertyId", "property_id"])
        if not ps_col:
            return {"by_tis": by_tis, "by_bbai": by_bbai, "by_point": by_point}

        for _, row in df.iterrows():
            val = TagBuilder.safe_str(row.get(ps_col, ""))
            if not val:
                continue
            if eid_col and pid_col:
                e = TagBuilder.safe_str(row.get(eid_col, "")).lower()
                pid = TagBuilder.normalize_id(row.get(pid_col, ""))
                if e and pid:
                    by_point.setdefault((e, pid), val)
            if tis_col:
                key = TagBuilder.safe_str(row.get(tis_col, ""))
                if key:
                    by_tis.setdefault(key.strip().lower(), val)
            if bb_col:
                key = TagBuilder.safe_str(row.get(bb_col, ""))
                if key:
                    by_bbai.setdefault(key.strip().lower(), val)

        return {"by_tis": by_tis, "by_bbai": by_bbai, "by_point": by_point}

    def _verify_enum_from_bms(
        self, tags: List[str], ctrl_val: str, addr_val: str, otype_val: str,
        lookup: Dict[str, Dict], kind_val: str, dis_val: str = "",
    ) -> Tuple[List[str], str, bool]:
        """
        enumConversion of a point checked against the BMS: the Discovery
        possibleState of THIS point (controllerId + pointAddress). States in
        BMS order, numbered like BBAI does: multistate objects (MI/MO/MV) from
        1, binary objects (BI/BO/BV) from 0. A different existing mapping is
        replaced. Returns (tags, note, verified) — verified False when the BMS
        has no states for this point (caller keeps the old behaviour).
        """
        raw = lookup.get("by_point", {}).get(
            ((ctrl_val or "").strip().lower(), TagBuilder.normalize_id(addr_val)), ""
        )
        states = self._parse_possible_state(raw) if raw else {}
        if not states:
            return tags, "", False
        has_enum = any(t.split(":")[0].strip().strip('"').lower() == "enumconversion" for t in tags)
        if not has_enum and kind_val not in ("bool", "enumerate", "enum", "str", "string"):
            return tags, "", True
        old = [t for t in tags if t.split(":")[0].strip().strip('"').lower() == "enumconversion"]
        # OPER_MODE_STS keeps BBAI's standard mode list (e.g. 16 states) when
        # it already contains every BMS state — the multi-state rule then
        # makes the point enumerate / MV (user decision).
        if old and re.search(r"(?:^|-)OPER_MODE_STS(?:-|$)", dis_val or ""):
            old_map = self._extract_enum_mapping(old[0])
            if old_map and set(states) <= set(old_map):
                return tags, (f"OPER_MODE_STS: BBAI standard enumConversion ({len(old_map)} states) kept — "
                              f"includes all BMS states {list(states)}"), True
        base = 1 if (otype_val or "").upper().startswith("M") else 0
        # Occupancy multistate points (OCC_MODE, OCC_MODE_STS, OCC_MODE_FDBACK_*)
        # use BBAI's Trane-standard 5-state list (verified against the BMS /
        # Trane Synchrony): Occupied 1, Unoccupied 2, Occupied Bypass 3,
        # Occupied Standby 4, Auto 5 — whenever every BMS state is in that
        # list. Discovery lists only the states it has seen, in no fixed order.
        if base == 1 and re.search(r"(?:^|-)OCC_MODE(?:_[A-Z_]+)?(?:-|$)", dis_val or ""):
            std = TagBuilder.KNOWN_ENUM_CORRECTIONS[0][1]
            std_l = {k.lower(): k for k in std}
            if all(s.strip().lower() in std_l for s in states):
                std_tag = self._format_enum_conversion_tag(dict(std))
                if old and all(self._extract_enum_mapping(t) == dict(std) for t in old):
                    return tags, "", True
                new_tags = [t for t in tags if t not in old] + [std_tag]
                was = f"; was {self._extract_enum_mapping(old[0])}" if old else ""
                return new_tags, (f"occupancy point: BBAI/Trane standard 5-state enumConversion applied "
                                  f"(BMS states {list(states)} all included){was}"), True
            extra = [s for s in states if s.strip().lower() not in std_l]
            note_extra = (f"occupancy point: BMS state(s) {extra} not in the BBAI 5-state standard — "
                          "enumConversion taken from BMS; verify")
        else:
            note_extra = ""
        want = {s: i + base for s, i in sorted(states.items(), key=lambda kv: kv[1])}
        want_tag = self._format_enum_conversion_tag(want)
        if old and all(self._extract_enum_mapping(t) == want for t in old):
            return tags, note_extra, True
        new_tags = [t for t in tags if t not in old] + [want_tag]
        if old:
            note = (f"enumConversion set from BMS possibleState ({len(want)} states, "
                    f"{'1' if base else '0'}-based for {otype_val or '?'}); was {self._extract_enum_mapping(old[0])}")
        else:
            note = f"enumConversion added from BMS possibleState ({len(want)} states)"
        if note_extra:
            note += "; " + note_extra
        return new_tags, note, True

    @staticmethod
    def _match_possible_state(
        dis_val: str, addr_val: str, lookup: Dict[str, Dict[str, str]]
    ) -> str:
        """
        1. Exact match: PointList ``addressType`` text == Discovery CSV ``tisDisplayName``.
        2. Fallback: longest ``bbaiPointName`` key found as a segment of ``dis``.
        """
        by_tis  = lookup.get("by_tis", {})
        by_bbai = lookup.get("by_bbai", {})

        if addr_val:
            raw = by_tis.get(addr_val.strip().lower())
            if raw:
                return raw

        if dis_val and by_bbai:
            dis_lower = dis_val.lower()
            best_key = ""
            for key in by_bbai:
                if key and key in dis_lower and len(key) > len(best_key):
                    best_key = key
            if best_key:
                return by_bbai[best_key]

        return ""

    @staticmethod
    def _parse_possible_state(raw_ps: str) -> Dict[str, int]:
        """
        Parse Discovery CSV's ``possibleState`` into ``{value: index}``.

        The source CSV frequently double-encodes this field as a JSON string
        containing another JSON string, so decoding is retried until a dict
        is obtained (max 2 attempts).
        """
        if not raw_ps:
            return {}
        data: Any = raw_ps
        for _ in range(2):
            if isinstance(data, dict):
                break
            try:
                data = json.loads(data)
            except (json.JSONDecodeError, TypeError):
                return {}
        if not isinstance(data, dict):
            return {}
        values = data.get("allvalues") or data.get("allValues") or []
        if not isinstance(values, list):
            return {}
        mapping: Dict[str, int] = {}
        for i, v in enumerate(values):
            sv = TagBuilder.fix_enum_key_spelling(TagBuilder.safe_str(v))
            if sv and sv not in mapping:
                mapping[sv] = i
        return mapping

    @staticmethod
    def _format_enum_conversion_tag(mapping: Dict[str, int]) -> str:
        """Canonical tag format: ``"enumConversion:{""Key"":Value,...}"`` (outer + doubled quotes)."""
        body = ",".join(f'""{k}"":{v}' for k, v in mapping.items())
        return f'"enumConversion:{{{body}}}"'

    def _build_enum_conversion_tag(
        self, dis_val: str, addr_val: str, lookup: Dict[str, Dict[str, str]]
    ) -> str:
        """Build a canonical ``enumConversion:{...}`` tag string, or '' if no match."""
        raw_ps = self._match_possible_state(dis_val, addr_val, lookup)
        mapping = self._parse_possible_state(raw_ps)
        if not mapping:
            return ""
        return self._format_enum_conversion_tag(mapping)

    _ENUM_KV_RE = re.compile(r'"+\s*([^":,{}]+?)\s*"+\s*:\s*(-?\d+)')

    @classmethod
    def _extract_enum_mapping(cls, raw: str) -> Dict[str, int]:
        """
        Tolerant ``{key: index}`` extraction from a possibly malformed /
        over-escaped ``enumConversion`` tag value (arbitrary runs of quotes
        around each key are accepted).
        """
        mapping: Dict[str, int] = {}
        for k, v in cls._ENUM_KV_RE.findall(raw):
            k = TagBuilder.fix_enum_key_spelling(k.strip())
            if k and k not in mapping:
                try:
                    mapping[k] = int(v)
                except ValueError:
                    continue
        return mapping

    @classmethod
    def _reformat_enum_conversion_tags(cls, tags: List[str]) -> Tuple[List[str], bool]:
        """Re-serialise any existing ``enumConversion`` tag to the canonical format."""
        changed = False
        new_tags: List[str] = []
        for t in tags:
            key = t.split(":", 1)[0].strip().strip('"').strip()
            if key.lower() == "enumconversion":
                mapping = cls._extract_enum_mapping(t)
                new_tag = cls._format_enum_conversion_tag(mapping) if mapping else t.strip()
                if new_tag != t:
                    changed = True
                new_tags.append(new_tag)
            else:
                new_tags.append(t)
        return new_tags, changed

    # ─────────────────────────────────────────────────────────────────────────
    # Lookup construction & resolution
    # ─────────────────────────────────────────────────────────────────────────

    def _build_flat_lookup(self) -> Dict[str, str]:
        """
        Build ``{lower_key: normalised_fullTagSet}`` from flat_Name_Convention.

        Searches both ``bbPointName`` and ``primaryKey`` columns.
        Tag data is assembled from columns H–O (0-based indices 7–14).
        """
        lookup: Dict[str, str] = {}
        if self._flat_df.empty:
            return lookup

        search_cols = FlatNameConvention.SEARCH_COLS
        tag_indices = FlatNameConvention.TAG_COPY_COLS

        for _, row in self._flat_df.iterrows():
            raw_tags = TagBuilder.tags_from_columns(row, tag_indices)
            if not raw_tags:
                continue
            for col in search_cols:
                if col not in self._flat_df.columns:
                    continue
                key_val = TagBuilder.safe_str(row.get(col, ""))
                if key_val:
                    lookup[key_val.lower()] = raw_tags

        self._info(f"  flat_Name_Convention lookup built: {len(lookup):,} entries")
        return lookup

    def _lookup_tags(
        self,
        lookup: Dict[str, str],
        search_key: str,
        point_dis: str = "",
    ) -> str:
        """Deprecated local shim — delegates to the shared token-aware TagBuilder.lookup_tags."""
        return TagBuilder.lookup_tags(lookup, search_key, point_dis)

    # ─────────────────────────────────────────────────────────────────────────
    # In-place worksheet write-back
    # ─────────────────────────────────────────────────────────────────────────

    def _apply_to_worksheet(
        self,
        ws: Worksheet,
        df: pd.DataFrame,
        corrected_rows: Set[int],
        col_map: Dict[str, int],
        dis_force_write_rows: Optional[Set[int]] = None,
    ) -> None:
        """
        Write only the changed cells back to the worksheet.

        • ValidationNotes column value → written for every row that has one.
        • fullTagSet value       → updated for corrected rows, cell highlighted green.
        • Duplicate rows        → entire row highlighted yellow.
        • dis/objectType/kind/unit → updated ONLY for rows force-corrected by
          the BBAI duplicate fix or a known-point dis override (every other
          row's these columns is left completely untouched, preserving
          original formatting).

        Unchanged cells retain their original value and formatting.
        """
        dis_force_write_rows = dis_force_write_rows or set()
        corr_col_idx = col_map.get(PointListCols.VALIDATION_NOTES)
        # Resolve the actual fullTagSet column name from the live DataFrame columns
        actual_fts_col = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        fts_col_idx    = col_map.get(actual_fts_col) if actual_fts_col else None
        corr_col_name  = PointListCols.VALIDATION_NOTES
        fts_col_name   = actual_fts_col  # may be 'fullTagset', 'fullTagSet', etc.

        writable_col_name = self._find_col(df, ["writable", "Writable"])
        w_col_idx = col_map.get(writable_col_name) if writable_col_name else None

        dis_col_name = self._find_col(df, PointListCols.DIS_ALTS)
        dis_col_idx = col_map.get(dis_col_name) if dis_col_name else None
        otype_col_idx = col_map.get("objectType")

        overridden_col_name = self._find_col(df, PointListCols.OVERRIDDEN_ALTS)
        ov_col_idx = col_map.get(overridden_col_name) if overridden_col_name else None
        mapped_col_name = self._find_col(df, PointListCols.ALREADY_MAPPED_ALTS)
        am_col_idx = col_map.get(mapped_col_name) if mapped_col_name else None

        curval_col_name = self._find_col(df, PointListCols.CUR_VAL_ALTS)
        cv_col_idx = col_map.get(curval_col_name) if curval_col_name else None
        kind_col_name = self._find_col(df, PointListCols.KIND_ALTS)
        kind_col_idx = col_map.get(kind_col_name) if kind_col_name else None

        site_col_name = self._find_col(df, ["siteRef", "SiteRef", "site_ref", "Site Ref"])
        site_col_idx = col_map.get(site_col_name) if site_col_name else None

        for pos, (df_idx, row) in enumerate(df.iterrows()):
            ws_row = pos + 2  # row 1 is the header

            # ── Write ValidationNotes column ──────────────────────────────────
            if corr_col_idx:
                corr_val = TagBuilder.safe_str(row.get(corr_col_name, ""))
                if corr_val:
                    ws.cell(row=ws_row, column=corr_col_idx).value = corr_val

            # ── Update fullTagSet cell if it was corrected ──────────────────
            if int(df_idx) in corrected_rows and fts_col_idx:
                new_fts = TagBuilder.safe_str(row.get(fts_col_name, ""))
                ws.cell(row=ws_row, column=fts_col_idx).value = new_fts
                highlight_cell(ws, ws_row, fts_col_idx, CHANGED_FILL)

            # ── Update writable cell if column exists ───────────────────────
            if w_col_idx and writable_col_name:
                w_val = TagBuilder.safe_str(row.get(writable_col_name, ""))
                if w_val:
                    num_w, is_num = to_numeric_value(w_val)
                    ws.cell(row=ws_row, column=w_col_idx).value = num_w if is_num else w_val

            # ── Standardize siteRef column to Haystack @id format ───────────
            if site_col_idx and site_col_name:
                raw_site = TagBuilder.safe_str(row.get(site_col_name, ""))
                if raw_site:
                    std_site = TagBuilder.format_ref_literal(raw_site)
                    if std_site != raw_site:
                        ws.cell(row=ws_row, column=site_col_idx).value = std_site

            # ── BBAI duplicate fix / known-point dis override: write the
            #    corrected dis/objectType/kind/unit cells (only for rows
            #    this rule actually touched) ────────────────────────────────
            if int(df_idx) in dis_force_write_rows:
                if dis_col_idx:
                    ws.cell(row=ws_row, column=dis_col_idx).value = TagBuilder.safe_str(row.get(dis_col_name, ""))
                if otype_col_idx:
                    ws.cell(row=ws_row, column=otype_col_idx).value = TagBuilder.safe_str(row.get("objectType", ""))
                if kind_col_idx:
                    ws.cell(row=ws_row, column=kind_col_idx).value = TagBuilder.safe_str(row.get(kind_col_name, ""))
                unit_col_idx = col_map.get("unit")
                if unit_col_idx:
                    ws.cell(row=ws_row, column=unit_col_idx).value = TagBuilder.safe_str(row.get("unit", ""))

            # ── Default overridden/already_mapped to FALSE when blank ───────
            if ov_col_idx and not ws.cell(row=ws_row, column=ov_col_idx).value:
                ws.cell(row=ws_row, column=ov_col_idx).value = "FALSE"
            if am_col_idx and not ws.cell(row=ws_row, column=am_col_idx).value:
                ws.cell(row=ws_row, column=am_col_idx).value = "FALSE"

            # ── kind:number points keep curVal as a real number ───────────
            if cv_col_idx and kind_col_idx:
                kind_val = TagBuilder.safe_str(row.get(kind_col_name, "")).strip().lower()
                if kind_val == "number":
                    cv_cell = ws.cell(row=ws_row, column=cv_col_idx)
                    if cv_cell.value not in (None, ""):
                        num_v, num_fmt = to_numeric_value(cv_cell.value)
                        if num_v is not None and not isinstance(num_v, str):
                            cv_cell.value = num_v
                            cv_cell.number_format = num_fmt or "0"

            corr_text = TagBuilder.safe_str(row.get(corr_col_name, ""))

            # ── Highlight writable change in ValidationNotes column ───────────
            if "writable set to" in corr_text and corr_col_idx:
                highlight_cell(ws, ws_row, corr_col_idx, CHANGED_FILL)

            # ── Highlight deletable rows (AddressType (AI) / Config) ────────
            if "candidate for deletion" in corr_text:
                highlight_row(ws, ws_row, ORANGE_FILL)
            # ── Highlight duplicate rows ────────────────────────────────────
            elif "Duplicate Point" in corr_text:
                highlight_row(ws, ws_row, DUPLICATE_FILL)
            # ── Highlight points wrongly mapped under Plant-level equipment ──
            elif "plants should have NO points" in corr_text:
                highlight_row(ws, ws_row, ACTION_FILL)
