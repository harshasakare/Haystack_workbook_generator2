"""
unmapped_processor.py — Rescues points from unmappedPointList into a new
``rescuedPoints`` sheet with the same column structure as PointList.

Algorithm
---------
1. Read ``unmappedPointList`` worksheet.
2. For each row: extract ``tisDisplayName`` from the ``tisDisplayName`` column
   or by parsing the ``point_identifier`` field.
3. Search ``tisDisplayName`` in **both** sheets of master_dictionary_trane_v2.
4. On match   → set ``validation_notes = "rescued"``; build dis/naming from Discovery CSV data.
5. No match   → set ``validation_notes = "not rescued"``.
6. Write ``rescuedPoints`` sheet (green = rescued, red = not rescued).
"""
from __future__ import annotations

import ast
import difflib
import logging
import re
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from config import (
    DiscoveryCols,
    EquipListCols,
    FlatNameConvention,
    MasterDictionary,
    PointListCols,
    SheetNames,
    UnitAbbreviations,
    UnmappedCols,
)
from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.base_processor import BaseProcessor
from utils.excel_formatter import (
    ACTION_FILL,
    CHANGED_FILL,
    DUPLICATE_FILL,
    VERIFY_FILL,
    ORANGE_FILL,
    RED_FILL,
    YELLOW_FILL,
    apply_standard_sheet_formatting,
    format_sheet_numeric_columns,
    highlight_cell,
    highlight_row,
    to_numeric_value,
)
from utils.new_equip_namer import NewEquipNamer, get_equip_abbreviations, get_existing_equip_dis_set
from utils.point_group_planner import (
    ACTION_ATTACH,
    ACTION_CREATE,
    ACTION_ORPHAN,
    PointGroupPlanner,
    construct_point_key,
)
from utils.tag_builder import TagBuilder

# Marker written to ValidationNotes when a raw (non-BBAI) point name was kept;
# the dis cell is highlighted orange for correction.
_NAME_FLAG = "CORRECT POINT NAME"


class UnmappedProcessor(BaseProcessor):
    """
    Builds the ``rescuedPoints`` sheet by attempting to match each unmapped
    point's TIS display name against the master dictionary.
    """

    def __init__(
        self,
        config: ProcessingConfig,
        result: ProcessingResult,
        wb: Workbook,
        master_dfs: List[pd.DataFrame],
        discovery_df: pd.DataFrame,
        flat_df: pd.DataFrame,
        equip_master_df: Optional[pd.DataFrame] = None,
        new_equip_namer: Optional[NewEquipNamer] = None,
    ) -> None:
        super().__init__(config, result)
        self._wb           = wb
        self._master_dfs   = master_dfs     # both sheets of master_dictionary_trane_v2
        self._discovery_df = discovery_df
        self._flat_df      = flat_df        # flat_Name_Convention sheet
        self._equip_master_df = (
            equip_master_df if equip_master_df is not None else pd.DataFrame()
        )
        self._equip_canonical_lookup: Dict[str, str] = {}
        self._equip_id_lookup: Dict[str, str] = {}
        self._equip_to_ctrl_lookup: Dict[str, str] = {}
        self._disc_by_eid_and_key: Dict[Tuple[str, str], pd.Series] = {}
        self._disc_by_ename_and_key: Dict[Tuple[str, str], pd.Series] = {}
        self._disc_by_eid: Dict[str, List[pd.Series]] = {}
        self._disc_by_ename: Dict[str, List[pd.Series]] = {}
        self._disc_global_key: Dict[str, pd.Series] = {}
        self._device_no_prefix: str = ""
        self._master_point_type_lookup: Dict[str, str] = {}
        self._flat_point_type_lookup: Dict[str, str] = {}
        self._pointlist_constants: Dict[str, str] = {}
        # {normalized assetType: [(normalized bbPointName, primaryKey, assetType, bbPointName), ...]}
        self._flat_assettype_groups: Dict[str, List[Tuple[str, str, str, str]]] = {}
        self._flat_exact_lookup: Dict[Tuple[str, str], str] = {}
        self._flat_global_exact_lookup: Dict[str, str] = {}
        self._flat_resolve_cache: Dict[Tuple[str, str, float], str] = {}
        # Discovery equipmentIds confirmed already-mapped via
        # unmappedPointsList's 'mapped_equipment_id' column (points whose
        # equipment already has an EquipList row, even though none of its
        # points made it into PointList). Read by processing_service.py
        # after process() and merged into EquipListProcessor's own
        # covered-equipment check, so that equipment isn't re-added to
        # rescuedEquip as "missing".
        self.extra_covered_equipment_ids: Set[str] = set()
        # Shared with EquipListProcessor (see utils.point_group_planner).
        self.point_group_plan: PointGroupPlanner = PointGroupPlanner()
        # Shared with EquipListProcessor (via processing_service.py) so both
        # rescuedPoints and rescuedEquip agree on the same name for the same
        # newly-discovered equipment. Falls back to a private instance (with
        # its own counters) when run standalone, e.g. in tests.
        self._new_equip_namer = new_equip_namer
        # Resolved properly in process() (matches PointList's own casing, if
        # any); this default only matters if a caller invokes helper methods
        # standalone without running process() first.
        self._corrected_col: str = PointListCols.VALIDATION_NOTES
        # unmapped rows of old Discovery objects that were replaced by a new
        # object — not rescued, recorded in the 'removedPoints' sheet
        self._removed_rows: List[Dict[str, Any]] = []

    # ─────────────────────────────────────────────────────────────────────────
    # Public entry point
    # ─────────────────────────────────────────────────────────────────────────

    def process(self, progress_cb: Optional[Callable[[int, int], None]] = None) -> bool:
        self._info(f"Rescuing unmapped points → '{SheetNames.RESCUED_POINTS}'")

        unmapped_sheet = self._find_sheet(self._wb, SheetNames.UNMAPPED_POINT_LIST)
        if not unmapped_sheet:
            self._warn(
                f"Sheet '{SheetNames.UNMAPPED_POINT_LIST}' not found — skipping rescue. "
                f"Available: {self._wb.sheetnames}"
            )
            return True

        unmapped_ws: Worksheet = self._wb[unmapped_sheet]
        unmapped_df = self._ws_to_df(unmapped_ws)

        if unmapped_df.empty:
            self._info("  unmappedPointList is empty — nothing to rescue.")
            return True

        self._info(f"  unmappedPointList rows: {len(unmapped_df)}")
        self._info(f"  unmappedPointList columns: {list(unmapped_df.columns)}")

        # ── Resolve key columns ───────────────────────────────────────────────
        # Collect ALL TIS/lookup columns that actually exist in this sheet,
        # preserving the priority order defined in MULTI_TIS_ALTS.
        all_tis_cols: List[str] = []
        for col_name in UnmappedCols.MULTI_TIS_ALTS:
            resolved = self._find_col(unmapped_df, [col_name])
            if resolved and resolved not in all_tis_cols:
                all_tis_cols.append(resolved)

        id_col  = self._find_col(unmapped_df, UnmappedCols.ID_ALTS)
        tis_col = all_tis_cols[0] if all_tis_cols else None   # primary column

        # Column-A fallback: if nothing matched by name, use the first column
        if not all_tis_cols and len(unmapped_df.columns) > 0:
            tis_col = unmapped_df.columns[0]
            all_tis_cols = [tis_col]
            self._info(
                f"  No TIS column found by name — falling back to column A: '{tis_col}'"
            )

        self._info(f"  TIS lookup columns found: {all_tis_cols}")
        self._info(f"  point_identifier col: '{id_col}'")

        # Show first 5 values from each TIS column for diagnostics
        for col in all_tis_cols:
            sample = [TagBuilder.safe_str(v) for v in unmapped_df[col].head(5).tolist()]
            self._info(f"  Sample '{col}': {sample}")

        if not all_tis_cols:
            self._warn("  No TIS/ID column resolved. Rescue cannot proceed.")

        # 'mapped_equipment_id' (when the sheet has it) directly names an
        # EquipList row id — the equipment is already known even though none
        # of its points made it into PointList, so it takes priority over
        # every other equip-name resolution path below.
        mapped_equip_id_col = self._find_col(unmapped_df, UnmappedCols.MAPPED_EQUIP_ID_ALTS)
        equiplist_id_to_dis = self._build_equiplist_id_to_dis()
        # 'mapped_equipment_id' (when the sheet has it) directly names an
        # EquipList row id — the equipment is already known even though none
        # of its points made it into PointList, so it takes priority over
        # every other equip-name resolution path below.
        mapped_equip_id_col = self._find_col(unmapped_df, UnmappedCols.MAPPED_EQUIP_ID_ALTS)
        equiplist_id_to_dis = self._build_equiplist_id_to_dis()
        if mapped_equip_id_col:
            self._info(
                f"  'mapped_equipment_id' column found: '{mapped_equip_id_col}' — "
                f"{len(equiplist_id_to_dis)} EquipList id(s) available to match against."
            )

        # Resolve equipment name / identifier / type columns from unmappedPointsList
        equip_name_col = self._find_col(unmapped_df, UnmappedCols.EQUIP_NAME_ALTS)
        equip_id_col   = self._find_col(unmapped_df, UnmappedCols.EQUIP_IDENTIFIERS_ALTS)
        asset_type_col = self._find_col(
            unmapped_df, ["asset_type", "assetType", "equipment_type", "equipmentType"]
        )

        # ── Build lookup tables ───────────────────────────────────────────────
        master_lookup = self._build_master_lookup()
        self._master_lookup = master_lookup
        self._build_discovery_lookup()
        target_cols   = self._get_pointlist_columns()

        # PointList-format fields for rescued points — kind/objectType/unit/
        # writable derived per-point from Discovery CSV + master_dictionary_
        # trane_v2 (see _derive_* helpers); cov/extractionFrequency/
        # maxExtractionFrequency/siteRef are site-wide constants copied from
        # PointList's own values rather than derived per-row.
        self._master_point_type_lookup = self._build_master_point_type_lookup()
        self._flat_point_type_lookup   = self._build_flat_point_type_lookup()
        self._pointlist_constants = {
            col: (TagBuilder.format_ref_literal(self._get_constant_pointlist_value(col))
                  if "ref" in col.lower() else self._get_constant_pointlist_value(col))
            for col in ("cov", "extractionFrequency", "maxExtractionFrequency", "siteRef")
        }
        self._info(f"  PointList-format constants: {self._pointlist_constants}")
        self._flat_assettype_groups = self._build_flat_assettype_groups()

        # PointList itself may already carry a 'ValidationNotes' column (added
        # by PointListProcessor in Stage 2, which runs before this). Reuse
        # whatever case it uses instead of also adding a separate lowercase
        # column, which would duplicate it in rescuedPoints.
        self._corrected_col = next(
            (c for c in target_cols if c.lower() == PointListCols.VALIDATION_NOTES.lower()),
            PointListCols.VALIDATION_NOTES,
        )

        # ── Standard 'dis' naming inputs (mirrors PointList's own convention:
        #    '<device_no>-<canonicalEquip>-<PKEY>-<objectType>-<unit>') ────────
        self._equip_canonical_lookup = self._build_equipment_id_to_canonical_name()
        self._device_no_prefix       = self._get_device_no_prefix()
        self._code_asset_types       = self._build_code_asset_types()
        self._info(
            f"  Standard dis naming — device_no prefix: '{self._device_no_prefix or '(none found)'}', "
            f"canonical equip names resolved via PointList/EquipList join: "
            f"{len(self._equip_canonical_lookup)}"
        )

        # Equipment with no canonical name yet (genuinely new to this site)
        # still gets a clean BB-Equip-Abbreviation-based name (e.g. 'VAV_03')
        # instead of the raw Discovery equipmentName sentence embedded in dis.
        # Uses the shared namer (see __init__) when running through the real
        # pipeline, so this agrees with rescuedEquip's naming; falls back to
        # a private instance when run standalone (e.g. in tests).
        if self._new_equip_namer is None:
            self._new_equip_namer = NewEquipNamer(
                get_equip_abbreviations(self._equip_master_df),
                get_existing_equip_dis_set(self._wb, self._find_sheet(self._wb, SheetNames.EQUIP_LIST)),
            )

        # ── Discovery point-group objects ('BinaryPoints', 'Points', …):
        #    decide once per site whether each one is a point of an existing
        #    unit (ATTACH), a device missing from the site (CREATE — the
        #    equipment row itself is written by EquipListProcessor) or an
        #    orphan. Registered with the shared namer, so the dis equip
        #    segment written here matches the equipment row exactly. ──────
        self.point_group_plan = self._build_point_group_plan()
        pg_counts = self.point_group_plan.summary()
        if self.point_group_plan.decisions:
            self._info(
                f"  Discovery point-group objects: {pg_counts[ACTION_CREATE]} create equipment, "
                f"{pg_counts[ACTION_ATTACH]} attach to existing equipment, "
                f"{pg_counts[ACTION_ORPHAN]} left as orphan points."
            )

        sample_keys = list(master_lookup.keys())[:8]
        self._info(f"  Master dictionary sample keys: {sample_keys}")

        # Pre-resolve Discovery CSV column names once (used in Stage 2 loop)
        disc_equip_col = self._find_col(self._discovery_df, DiscoveryCols.EQUIP_ALTS)
        disc_point_col = self._find_col(self._discovery_df, DiscoveryCols.POINT_ALTS)
        self._info(
            f"  Discovery CSV — equip col: '{disc_equip_col}'  "
            f"point col: '{disc_point_col}'  "
            f"cols: {list(self._discovery_df.columns)}"
        )

        # Equipment-scoped (equipmentId/equip-context + propertyId/point-name)
        # keys of points already present in PointList — used below to flag a
        # rescued point as a true duplicate only when BOTH the equipment AND
        # the specific point match, never by point name alone (which would
        # wrongly collide e.g. "AlarmStatus" across two different boilers).
        pointlist_existing_keys = self._build_pointlist_existing_point_keys()
        seen_unmapped_keys: Set[Tuple[str, str]] = set()

        # ── Process each unmapped point ───────────────────────────────────────
        rescued_rows: List[Dict[str, Any]] = []
        miss_samples: List[str] = []
        total_rows = len(unmapped_df)

        for row_idx, (_, row) in enumerate(unmapped_df.iterrows(), start=1):
            if progress_cb and row_idx % 25 == 0:
                progress_cb(row_idx, total_rows)
            point_id = TagBuilder.safe_str(row[id_col]) if id_col else ""

            # ── Extract equipment context for this unmapped row ──────────────
            equip_name = (
                TagBuilder.safe_str(row.get(equip_name_col, "")) if equip_name_col else ""
            )

            raw_equip_id = (
                TagBuilder.safe_str(row.get(equip_id_col, "")) if equip_id_col else ""
            )
            equip_id_val = ""
            if raw_equip_id.startswith("{"):
                parsed_eid = self._parse_cell_dict(raw_equip_id)
                equip_id_val = TagBuilder.safe_str(
                    parsed_eid.get("equipmentId")
                    or parsed_eid.get("controllerId")
                    or parsed_eid.get("id")
                    or ""
                )
                if not equip_name:
                    equip_name = TagBuilder.safe_str(
                        parsed_eid.get("equipmentName") or parsed_eid.get("equipName") or ""
                    )
            else:
                equip_id_val = raw_equip_id

            mapped_equip_id_val = ""
            mapped_equip_dis = ""
            if mapped_equip_id_col:
                mapped_equip_id_val = TagBuilder.normalize_id(row.get(mapped_equip_id_col, ""))
                if mapped_equip_id_val:
                    mapped_equip_dis = equiplist_id_to_dis.get(mapped_equip_id_val, "")

            asset_type = TagBuilder.safe_str(row.get(asset_type_col, "")) if asset_type_col else ""

            # ── Build search values from ALL TIS columns ─────────────────────
            # Each cell may hold a plain string OR a stringified Python dict
            # such as "{'tisDisplayName': 'Config: Unit Type Trane',
            #           'targetKey': 'UnitTypeTrane'}".
            # In the latter case we parse the dict and add each value
            # individually so the actual names are searched, not the raw string.
            search_vals: List[str] = []
            for col in all_tis_cols:
                raw_val = TagBuilder.safe_str(row.get(col, ""))
                if not raw_val:
                    continue

                if raw_val.startswith("{"):
                    # Parse the Python dict literal inside the cell
                    parsed = self._parse_cell_dict(raw_val)
                    # Prioritise the most useful keys first
                    for key in (
                        "tisDisplayName", "targetKey", "primaryKey",
                        "primary_key", "bbaiPointName", "sourceKey",
                        "sourceDisplayName",
                    ):
                        v = TagBuilder.safe_str(str(parsed.get(key, "")))
                        if v and v not in search_vals:
                            search_vals.append(v)
                    # Append any remaining values not yet added
                    for v in parsed.values():
                        sv = TagBuilder.safe_str(str(v))
                        if sv and sv not in search_vals:
                            search_vals.append(sv)
                else:
                    if raw_val not in search_vals:
                        search_vals.append(raw_val)

            # Also add point_id as a fallback search value
            if point_id and point_id not in search_vals:
                search_vals.append(point_id)

            # Primary tis_name = first non-empty value found
            tis_name = search_vals[0] if search_vals else ""

            # If point_id looks like a compound path, extract the last segment
            if not tis_name and point_id:
                tis_name = self._extract_tis_from_id(point_id)

            # ── The row's own equipment is no longer in the Discovery CSV ─────
            # (e.g. removed from the BMS export). Never borrow another
            # equipment's Discovery row by name/point fallback (which put old
            # 'Boiler 1' points on 'UC600-5 Boiler-1') — not rescued, flagged.
            if (
                equip_id_val
                and self._disc_by_eid
                and equip_id_val.lower() not in self._disc_by_eid
            ):
                new_row = self._build_rescued_row(point_id, tis_name, "", None, target_cols, "none")
                hint = self._replacement_point_hint(mapped_equip_id_val, search_vals, equip_id_val)
                new_row[self._corrected_col] = (
                    f"not rescued; NOT IN DISCOVERY: equipment '{equip_name or equip_id_val}' "
                    f"(equipmentId {equip_id_val}) not in Discovery CSV"
                ) + hint
                if hint:
                    # Old object replaced by a new Discovery object: removed
                    # (recorded in 'removedPoints'), not written to rescuedPoints.
                    new_row[self._corrected_col] = "removed: " + new_row[self._corrected_col]
                    self._removed_rows.append(new_row)
                    continue
                self.result.not_rescued_points += 1
                rescued_rows.append(new_row)
                continue

            # ── Stage 1: master_dictionary lookup (try all search values) ─────
            mapped_name   = ""
            rescue_source = "master_dictionary"

            for val in search_vals:
                mapped_name = master_lookup.get(val.lower(), "")
                if mapped_name:
                    tis_name = val
                    break

            # Find matching Discovery CSV row in the context of this equipment!
            disc_row = self._find_discovery_row(
                search_vals=search_vals,
                point_id=point_id,
                equip_name=equip_name,
                equip_id_val=equip_id_val,
                mapped_equip_id_val=mapped_equip_id_val,
                asset_type=asset_type,
            )

            # ── Stage 2: Recheck master_dictionary and flat_Name_Convention using Discovery keys ──
            if disc_row is not None:
                disc_tkey = TagBuilder.safe_str(disc_row.get("targetKey", ""))
                disc_skey = TagBuilder.safe_str(disc_row.get("sourceKey", ""))
                disc_bbai = TagBuilder.safe_str(disc_row.get("bbaiPointName", ""))
                disc_tis  = TagBuilder.safe_str(disc_row.get("tisDisplayName", ""))
                disc_sdisp = TagBuilder.safe_str(disc_row.get("sourceDisplayName", ""))
                disc_etype = TagBuilder.safe_str(disc_row.get("equipmentType", ""))

                # If mapped_name not found with initial tisDisplayName,
                # recheck master_dictionary with Discovery's targetKey, sourceKey, bbaiPointName, sourceDisplayName
                if not mapped_name:
                    for key_candidate in (disc_tkey, disc_skey, disc_bbai, disc_sdisp, disc_tis):
                        if key_candidate and key_candidate.lower() in master_lookup:
                            mapped_name = master_lookup[key_candidate.lower()]
                            rescue_source = "master_dictionary"
                            break

                # If still not found in master_dictionary, check flat_Name_Convention
                # using targetKey, sourceKey, bbaiPointName, tisDisplayName
                if not mapped_name:
                    for key_candidate in (disc_bbai, disc_tkey, disc_skey, disc_tis):
                        if key_candidate:
                            flat_pkey = self._resolve_point_name_via_flat(disc_etype, key_candidate)
                            if flat_pkey:
                                mapped_name = flat_pkey
                                rescue_source = "flat_Name_Convention"
                                break

            # ── Stage 3: Direct Discovery CSV rescue fallback ──
            if not mapped_name and disc_row is not None:
                prefix = TagBuilder.safe_str(disc_row.get(DiscoveryCols.PREFIX, ""))
                equip  = (
                    TagBuilder.safe_str(disc_row.get("equipmentName", ""))
                    or TagBuilder.safe_str(disc_row.get(disc_equip_col, "") if disc_equip_col else "")
                )
                p_dis  = (
                    TagBuilder.safe_str(disc_row.get("targetKey", ""))
                    or TagBuilder.safe_str(disc_row.get("tisDisplayName", ""))
                    or (TagBuilder.safe_str(disc_row.get(disc_point_col, "")) if disc_point_col else "")
                    or tis_name
                )
                otype = (
                    TagBuilder.safe_str(disc_row.get("targetDataGroup", ""))
                    or TagBuilder.safe_str(disc_row.get(DiscoveryCols.OBJECT_TYPE, ""))
                )
                unit = (
                    TagBuilder.safe_str(disc_row.get("targetMeasureUnit", ""))
                    or TagBuilder.safe_str(disc_row.get(DiscoveryCols.UNIT, ""))
                )
                mapped_name = (
                    TagBuilder.build_point_naming(prefix, equip, p_dis, otype, unit)
                    or tis_name or point_id
                )
                rescue_source = "Discovery CSV"

            # ── mapped_equipment_id override ──────────────────────────────────
            # The equipment is already a known EquipList row, even if none of
            # its points made it into PointList — takes priority over the
            # Discovery-CSV-derived equip name, and its Discovery equipmentId
            # (if known) is recorded so EquipListProcessor never re-adds it to
            # rescuedEquip as "missing".
            if mapped_equip_dis:
                if not mapped_name:
                    mapped_name   = tis_name or point_id
                    rescue_source = "mapped_equipment_id"
                if disc_row is not None:
                    cover_id = TagBuilder.safe_str(disc_row.get("equipmentId", ""))
                    if cover_id:
                        self.extra_covered_equipment_ids.add(cover_id.lower())

            new_row = self._build_rescued_row(
                point_id, tis_name, mapped_name, disc_row, target_cols, rescue_source,
                mapped_equip_dis=mapped_equip_dis, mapped_equip_id_val=mapped_equip_id_val,
            )
            if disc_row is not None and self._is_point_group_object(disc_row):
                if mapped_equip_dis:
                    self._fix_mapped_point_group_name(new_row, disc_row)
                else:
                    self._rename_point_group_point(new_row, disc_row)

            if mapped_name:
                new_row[self._corrected_col] = TagBuilder.append_note(
                    new_row[self._corrected_col], f"rescued ({rescue_source})"
                )
                self.result.rescued_points += 1
            else:
                new_row[self._corrected_col] = "not rescued"
                self.result.not_rescued_points += 1
                if len(miss_samples) < 5 and tis_name:
                    miss_samples.append(tis_name)

            # ── Duplicate detection (equipment-scoped — see dedup key note) ───
            dup_key = self._compute_point_dedup_key(
                equip_id_val, mapped_equip_id_val, equip_name, disc_row, tis_name, point_id,
            )
            if dup_key:
                if dup_key in pointlist_existing_keys:
                    new_row[self._corrected_col] = TagBuilder.append_note(
                        new_row[self._corrected_col],
                        "Duplicate — point already exists in PointList; candidate for deletion",
                    )
                elif dup_key in seen_unmapped_keys:
                    new_row[self._corrected_col] = TagBuilder.append_note(
                        new_row[self._corrected_col],
                        "Duplicate within unmappedPointsList; candidate for deletion",
                    )
                else:
                    seen_unmapped_keys.add(dup_key)

            rescued_rows.append(new_row)

        # Report unmatched samples so the user can diagnose key mismatches
        if miss_samples:
            self._warn(
                f"  {self.result.not_rescued_points} point(s) not rescued. "
                f"Sample unmatched tisDisplayName values tried: {miss_samples}. "
                "Ensure these values appear in the tisDisplayName column of "
                "master_dictionary_trane_v2 with matching spelling/case."
            )

        # ── Build DataFrame and write sheet ───────────────────────────────────
        all_cols = list(target_cols) + (
            [self._corrected_col] if self._corrected_col not in target_cols else []
        )
        rescued_df = (
            pd.DataFrame(rescued_rows, columns=all_cols)
            if rescued_rows
            else pd.DataFrame(columns=all_cols)
        )

        # 'id' must be a unique row identifier, like PointList's own — not
        # Discovery CSV's incidental 'id' column (a per-point property/address
        # id, already excluded above) — so assign a fresh sequential range
        # continuing from PointList's current max.
        if not rescued_df.empty and "id" in rescued_df.columns:
            next_id = self._get_next_id(SheetNames.POINT_LIST)
            rescued_df["id"] = range(next_id, next_id + len(rescued_df))

        # ── Same rules as pointList (PointListProcessor's own functions) ──
        #    dis/objectType renames first, so the tag fill below sees the
        #    standard names (same order as pointList: Step 0 before fill).
        modified_fts_rows: Set[int] = set()
        if not rescued_df.empty:
            rescued_df, renamed = self._apply_pointlist_rules(rescued_df, "renames")
            modified_fts_rows |= renamed

        # ── Fill fullTagset from flat_Name_Convention + enforce required tags ──
        flat_lookup = self._build_flat_lookup()
        if not rescued_df.empty:
            rescued_df, filled = self._fill_rescued_fulltagset(
                rescued_df, flat_lookup
            )
            modified_fts_rows |= filled
            self._info(
                f"  fullTagset filled / updated for "
                f"{len(filled)} rescued point(s)."
            )
            # Duplicate check, fullTagset column corrections, heat exchanger tags
            rescued_df, corrected = self._apply_pointlist_rules(rescued_df, "checks")
            modified_fts_rows |= corrected

        if SheetNames.RESCUED_POINTS in self._wb.sheetnames:
            del self._wb[SheetNames.RESCUED_POINTS]

        ws_rescued: Worksheet = self._wb.create_sheet(SheetNames.RESCUED_POINTS)
        self._write_rescued_sheet(ws_rescued, rescued_df, modified_fts_rows)

        if self._removed_rows:
            from processors.cross_sheet_checks import append_removed_points
            append_removed_points(
                self._wb, unmapped_sheet, all_cols,
                [[r.get(c, "") for c in all_cols] for r in self._removed_rows],
            )
            self._warn(
                f"{len(self._removed_rows)} unmappedPointsList point(s) of old Discovery objects that were "
                "replaced by a new object were not rescued (copies in the 'removedPoints' sheet)."
            )

        # ── pointList: same BBAI point-name check as rescuedPoints ───────────
        self._check_pointlist_point_names(flat_lookup)

        self._info(
            f"  Rescued: {self.result.rescued_points}  |  "
            f"Not rescued: {self.result.not_rescued_points}"
        )
        return True

    def _build_flat_lookup(self) -> Dict[str, str]:
        """
        Build ``{lower_key: normalised_tag_string}`` from flat_Name_Convention.

        Searches both ``bbPointName`` and ``primaryKey`` columns.
        Tag data is assembled from columns H–O (0-based indices 7–14).
        """
        lookup: Dict[str, str] = {}
        if self._flat_df.empty:
            return lookup

        search_cols = FlatNameConvention.SEARCH_COLS   # ["bbPointName", "primaryKey"]
        tag_indices = FlatNameConvention.TAG_COPY_COLS  # [7..14]  (H–O)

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

        self._info(f"  flat_Name_Convention lookup (rescuedPoints): {len(lookup):,} entries")
        return lookup

    # ── Points of Discovery point-group objects ('BinaryPoints', 'Points', …) ─
    # Such an object is a loose point with a generic point name ('Present
    # Value'); its real meaning lives in the OBJECT name ('Security Lights New
    # Wing UC400'). utils.point_group_planner decides per object: points of
    # an existing unit / of a device created from these objects get that
    # equipment's name (see _name_planned_point_group_point); the rest stay
    # orphans — dis equip segment 'UNASSIGNED' and a PKEY derived from the
    # object name instead of an arbitrary master_dictionary hit for 'Present Value'.
    _POINT_GROUP_TYPES = {
        "points", "binarypoints", "multistatepoints", "analogpoints",
        "binaryvalues", "multistatevalues", "analogvalues",
    }
    _UNASSIGNED_EQUIP = "UNASSIGNED"
    _CONTROLLER_SUFFIX_RE = re.compile(
        r"\b(?:uc\s*\d{3,4}|sc\s*\d{3,4}|pm\s*\d{3,4}|mp\s*\d{3,4}|symbio(?:\s*\d{3,4})?|tracer\w*(?:\s*\d{3,4})?)\b",
        re.IGNORECASE,
    )
    _GENERIC_POINT_NAMES = {
        "present value", "value", "binary value", "analog value", "multistate value",
        "presentvalue", "binaryvalue", "analogvalue", "multistatevalue",
    }

    @classmethod
    def _is_point_group_object(cls, disc_row) -> bool:
        etype = TagBuilder.safe_str(disc_row.get("equipmentType", ""))
        return TagBuilder._normalize_for_match(etype) in cls._POINT_GROUP_TYPES

    @classmethod
    def _object_name_candidates(cls, name: str) -> List[str]:
        """
        Lookup keys for a point-group object name: the name without
        controller model tokens (UC400, Symbio 500), then the same name with
        leading location words dropped one at a time ('Gym Space Pressure
        set point' -> 'Space Pressure set point' -> 'Pressure set point'),
        never shorter than 2 words.
        """
        text = cls._CONTROLLER_SUFFIX_RE.sub(" ", name or "")
        words = [w for w in re.split(r"\s+", text.strip()) if w]
        out: List[str] = []
        for i in range(0, max(len(words) - 1, 1)):
            cand = " ".join(words[i:])
            if cand and cand not in out:
                out.append(cand)
        return out

    def _standard_pkey_for(self, candidates: List[str]) -> Tuple[str, str, str]:
        """
        EXACT match only (no fuzzy guessing) of each candidate against
        master_dictionary (tisDisplayName key) and flat_Name_Convention
        (bbPointName / primaryKey). Returns (pkey, source, matched_key) or
        ('', '', '') when no standard name exists.
        """
        master = getattr(self, "_master_lookup", {}) or {}
        flat = getattr(self, "_flat_global_exact_lookup", {}) or {}
        for cand in candidates:
            mapped = master.get(cand.lower(), "")
            if mapped:
                return (mapped.split("-")[-1] if "-" in mapped else mapped), "master_dictionary", cand
            pkey = flat.get(TagBuilder._normalize_for_match(cand), "")
            if pkey:
                return pkey, "flat_Name_Convention", cand
        return "", "", ""

    def _rename_point_group_point(self, row: Dict[str, Any], disc_row) -> None:
        """
        The point's only name is generic ('Present Value'), so its earlier
        master_dictionary hit is meaningless. Re-verify against the standard
        using the OBJECT name: use the master_dictionary / flat_Name_Convention
        point name when one matches exactly; otherwise NO name is invented —
        dis is cleared and the point is flagged for manual naming.
        """
        obj_name = TagBuilder.safe_str(disc_row.get("equipmentName", ""))
        point_name = TagBuilder.safe_str(disc_row.get("tisDisplayName", "")) or "point"
        old_dis = TagBuilder.safe_str(row.get(PointListCols.DIS, ""))
        fts_col = self._find_col(pd.DataFrame(columns=list(row.keys())), PointListCols.FULL_TAG_SET_ALTS)

        dec = self.point_group_plan.get(TagBuilder.safe_str(disc_row.get("equipmentId", "")))
        if dec is not None and dec.action in (ACTION_CREATE, ACTION_ATTACH):
            self._name_planned_point_group_point(row, disc_row, dec, fts_col)
            return

        if point_name.strip().lower() not in self._GENERIC_POINT_NAMES:
            return  # the point has a real name of its own — keep its normal rescue result

        pkey, source, matched = self._standard_pkey_for(self._object_name_candidates(obj_name))
        if fts_col:
            row[fts_col] = ""  # tags came from the generic match; re-filled from the new dis below
        if pkey:
            otype = TagBuilder.safe_str(row.get("objectType", ""))
            unit = TagBuilder.safe_str(row.get("unit", ""))
            row[PointListCols.DIS] = "-".join(
                p for p in (self._device_no_prefix, self._UNASSIGNED_EQUIP, pkey, otype, unit) if p
            )
            note = (
                f"point name '{pkey}' verified in {source} (exact match for '{matched}', from Discovery "
                f"object name '{obj_name}'; its only point '{point_name}' is generic) — was '{old_dis}'. "
                f"Equip segment '{self._UNASSIGNED_EQUIP}' until assigned to its equipment"
            )
        else:
            row[PointListCols.DIS] = ""
            note = (
                f"NO STANDARD POINT NAME: Discovery object '{obj_name}' has only a generic '{point_name}' "
                "point and no exact match in master_dictionary or flat_Name_Convention — dis left blank "
                f"(the earlier '{old_dis}' came from the generic match and is not valid). Name it manually "
                "per BBAI standard or delete the point"
            )
        row[self._corrected_col] = TagBuilder.append_note(row.get(self._corrected_col, ""), note)

    def _build_point_group_plan(self) -> PointGroupPlanner:
        """See utils.point_group_planner — one decision per point-group object."""
        equip_sheet = self._find_sheet(self._wb, SheetNames.EQUIP_LIST)
        equip_df = self._ws_to_df(self._wb[equip_sheet]) if equip_sheet else pd.DataFrame()
        ctrl_to_equip = {
            ctrl: (eid, self._equip_canonical_lookup.get(ctrl, ""))
            for ctrl, eid in self._equip_id_lookup.items()
        }
        known_keys: Set[str] = set()
        pl_sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if pl_sheet:
            for r in self._wb[pl_sheet].iter_rows(min_row=2, max_col=2, values_only=True):
                parts = TagBuilder.safe_str(r[1] if len(r) > 1 else "").split("-")
                if len(parts) >= 4:
                    known_keys.add(parts[2].upper())
        if not self._flat_df.empty:
            for col in ("bbPointName", "primaryKey"):
                if col in self._flat_df.columns:
                    known_keys |= {
                        TagBuilder.safe_str(v).upper() for v in self._flat_df[col] if TagBuilder.safe_str(v)
                    }
        self._known_point_keys = known_keys
        return PointGroupPlanner.build(
            self._discovery_df, equip_df, ctrl_to_equip, self._new_equip_namer, known_keys,
        )

    _BBAI_OBJ_RE = re.compile(r"trane\s*ai|\bbbai\b", re.IGNORECASE)

    def _point_group_point_key(
        self, obj_name: str, point_name: str, generic: bool, old_dis: str, otype: str,
        rule_key: str = "", rule_verify: bool = False,
    ) -> Tuple[str, str, bool]:
        """
        BBAI point name for a point of a point-group object — only from the
        standard, never invented. Returns ``(pkey, how, flagged)``; when no
        BBAI name exists the name is kept exactly as it is and *flagged*.
          0. Trane AI Control Status / Lockout -> BBAI_OVRD_CMD / BBAI_OVRD_STS
          1. explicit pump / fan rule key that exists on this site / in flat_Name_Convention
          2. the point's own standard name (when it isn't a generic 'Present Value')
          3. exact master_dictionary / flat_Name_Convention match of the object name
          4. object name translated word-by-word, accepted ONLY if that key exists in the standard
        """
        known = getattr(self, "_known_point_keys", set())
        if self._BBAI_OBJ_RE.search(obj_name):
            key = "BBAI_OVRD_STS" if re.search(r"lock\s*out", obj_name, re.IGNORECASE) else "BBAI_OVRD_CMD"
            return key, f"BBAI '{key}' (Trane AI Control {'Lockout' if key.endswith('STS') else 'Status'})", False
        if rule_key:
            how = (
                f"BBAI '{rule_key}' (bare device name — assumed start/stop, verify)"
                if rule_verify else f"BBAI '{rule_key}' from the object name"
            )
            return rule_key, how, False
        if not generic and old_dis.count("-") >= 4:
            return old_dis.split("-")[2], "point's own BBAI name", False
        words = re.sub(r"(?i)\b[a-z]{2,5}[\s\-_]*\d{1,3}\b", " ", obj_name)  # drop 'RTU-01' etc.
        found, source, matched = self._standard_pkey_for(self._object_name_candidates(words))
        if found:
            return found, f"BBAI '{found}' verified in {source} (exact match for '{matched}')", False
        built, verified = construct_point_key(obj_name, otype, known)
        if built and verified:
            return built, f"BBAI '{built}' (exists in flat_Name_Convention, from object name words)", False
        return (obj_name if generic else point_name).strip(), "", True

    def _fix_mapped_point_group_name(self, row: Dict[str, Any], disc_row) -> None:
        """
        Point-group point whose equipment is already known (unmappedPointsList
        'mapped_equipment_id'): keep that equipment, but replace a point key
        that only came from the generic 'Present Value' match.
        """
        point_name = TagBuilder.safe_str(disc_row.get("tisDisplayName", "")) or "point"
        if point_name.strip().lower() not in self._GENERIC_POINT_NAMES:
            return
        obj_name = TagBuilder.safe_str(disc_row.get("equipmentName", ""))
        old_dis = TagBuilder.safe_str(row.get(PointListCols.DIS, ""))
        parts = old_dis.split("-")
        if len(parts) < 4:
            return
        otype = TagBuilder.safe_str(row.get("objectType", ""))
        dec = self.point_group_plan.get(TagBuilder.safe_str(disc_row.get("equipmentId", "")))
        pkey, how, flagged = self._point_group_point_key(
            obj_name, point_name, True, old_dis, otype,
            dec.point_key if dec else "", dec.point_key_verify if dec else False,
        )
        new_dis = "-".join(parts[:2] + [pkey] + parts[3:])
        if new_dis == old_dis:
            return
        row[PointListCols.DIS] = new_dis
        fts_col = self._find_col(pd.DataFrame(columns=list(row.keys())), PointListCols.FULL_TAG_SET_ALTS)
        if fts_col:
            row[fts_col] = ""  # re-filled from the new dis
        note = (
            f"{_NAME_FLAG}: no BBAI point name in master_dictionary / flat_Name_Convention for '{pkey}' "
            "— name kept as it is, replace it with the BBAI standard name"
            if flagged else f"point name {how} (generic '{point_name}' point of object '{obj_name}')"
        )
        row[self._corrected_col] = TagBuilder.append_note(
            row.get(self._corrected_col, ""), f"{note}; was '{old_dis}'"
        )

    def _name_planned_point_group_point(
        self, row: Dict[str, Any], disc_row, dec, fts_col: Optional[str],
    ) -> None:
        """
        Point of a point-group object the planner tied to an equipment
        (existing unit, or one created from these objects): dis gets that
        equipment's name and a standard point key when the object name makes
        it clear; equipId is set when the equipment already exists.
        """
        obj_name = TagBuilder.safe_str(disc_row.get("equipmentName", ""))
        point_name = TagBuilder.safe_str(disc_row.get("tisDisplayName", "")) or "point"
        old_dis = TagBuilder.safe_str(row.get(PointListCols.DIS, ""))
        generic = point_name.strip().lower() in self._GENERIC_POINT_NAMES
        equip = self.point_group_plan.equip_name(dec, self._new_equip_namer)

        otype = TagBuilder.safe_str(row.get("objectType", ""))
        pkey, how, flagged = self._point_group_point_key(
            obj_name, point_name, generic, old_dis, otype, dec.point_key, dec.point_key_verify,
        )

        if dec.equip_list_id and "equipId" in row:
            row["equipId"] = dec.equip_list_id
        if generic and fts_col:
            row[fts_col] = ""  # tags came from the generic match; re-filled from the new dis below
        unit = TagBuilder.safe_str(row.get("unit", ""))
        row[PointListCols.DIS] = "-".join(p for p in (self._device_no_prefix, equip, pkey, otype, unit) if p)

        where = (
            f"separate equipment {equip}" if dec.action == ACTION_CREATE
            else f"attached to existing equipment {equip}"
        )
        note = f"{where} — {dec.reason}"
        if flagged:
            note += (
                f"; {_NAME_FLAG}: no BBAI point name in master_dictionary / flat_Name_Convention for "
                f"'{pkey}' — name kept as it is, replace it with the BBAI standard name"
            )
        else:
            note += f"; point name {how}"
        if old_dis and old_dis != row.get(PointListCols.DIS):
            note += f"; was '{old_dis}'"
        row[self._corrected_col] = TagBuilder.append_note(row.get(self._corrected_col, ""), note)

    def _fill_rescued_fulltagset(
        self,
        df: pd.DataFrame,
        flat_lookup: Dict[str, str],
    ) -> Tuple[pd.DataFrame, Set[int]]:
        """
        For every row in the rescued-points DataFrame:

        1. Build a search key from the dis-name segments and look it up in
           flat_Name_Convention (same algorithm as PointListProcessor step 2).
        2. If a match is found and fullTagset is currently empty, fill it.
        3. Regardless of lookup result, ensure
           ``minVal:tobeFilledByAlgo`` and ``maxVal:tobeFilledByAlgo`` are
           present in every non-empty fullTagset cell.

        All modified cells are tracked and later highlighted light green in the sheet.

        Returns
        -------
        (updated_df, set_of_modified_df_indices)
        """
        REQUIRED_TAGS = ["minVal:tobeFilledByAlgo", "maxVal:tobeFilledByAlgo"]

        # Resolve actual column names from the DataFrame
        fts_col   = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        equip_col = self._find_col(df, PointListCols.EQUIP_ALTS)
        dis_col   = self._find_col(df, PointListCols.DIS_ALTS)
        otype_col = "objectType" if "objectType" in df.columns else None
        unit_col  = "unit"       if "unit"       in df.columns else None
        pfx_col   = "prefix"     if "prefix"     in df.columns else None
        # Raw Discovery tisDisplayName (see DISC_TO_POINT) — only source of
        # the ORIGINAL point name once 'dis' has been replaced by a fallback
        # raw/renamed value, needed by the fuzzy tags-only fallback below.
        addr_col  = self._find_col(df, PointListCols.ADDRESS_TYPE_ALTS)

        # Create fullTagset column if it doesn't exist yet
        if not fts_col:
            fts_col = "fullTagset"
            df[fts_col] = ""

        modified: Set[int] = set()

        for idx in df.index:
            row = df.loc[idx]
            current = TagBuilder.safe_str(row.get(fts_col, ""))

            # ── Step A: fill empty fullTagset via flat_Name_Convention ────────
            # (skipped when dis is blank — a point with no verified standard
            # name must not borrow tags from a fuzzy/generic match)
            has_dis = bool(TagBuilder.safe_str(row[dis_col])) if dis_col else True
            # A point that was not rescued (e.g. its equipment is no longer in
            # the Discovery CSV) gets no borrowed tags — only the placeholders.
            notes_col = self._corrected_col if self._corrected_col in df.columns else None
            not_rescued = bool(notes_col) and TagBuilder.safe_str(row.get(notes_col, "")).lower().startswith("not rescued")
            if not current and flat_lookup and has_dis and not not_rescued:
                prefix    = TagBuilder.safe_str(row[pfx_col])   if pfx_col   else ""
                equip     = TagBuilder.safe_str(row[equip_col]) if equip_col else ""
                dis       = TagBuilder.safe_str(row[dis_col])   if dis_col   else ""
                otype     = TagBuilder.safe_str(row[otype_col]) if otype_col else ""
                unit      = TagBuilder.safe_str(row[unit_col])  if unit_col  else ""

                # Tags of THIS equipment type's row first ('<assetType>-<point>',
                # e.g. ReturnFans-RET_FAN_SS) — the name-only lookup below can
                # return another asset type's row for the same point name.
                matched = self._asset_scoped_tags(flat_lookup, dis)
                if not matched:
                    search_key = TagBuilder.build_search_key(prefix, equip, dis, otype, unit)
                    matched    = TagBuilder.lookup_tags(flat_lookup, search_key, dis)

                # Known-point-name override (e.g. compressor per-leg current
                # draw points like "Comp 1A Current Draw Line 1 (%RLA)" ->
                # "COMP_2A_L1_AMP_RLA") — still try flat_Name_Convention for the
                # resolved code first; if it genuinely has no entry, fall
                # back to the project's standard Haystack tag convention for
                # that code family. Either way flagged in ValidationNotes.
                if not matched:
                    raw_name_for_override = TagBuilder.safe_str(row[addr_col]) if addr_col else ""
                    override_code = (
                        TagBuilder.match_known_point_name_override(raw_name_for_override)
                        or TagBuilder.match_known_point_name_override(dis)
                    )
                    if override_code:
                        matched = flat_lookup.get(override_code.lower(), "")
                        if matched:
                            note = (
                                f"fullTagset filled via flat_Name_Convention match for "
                                f"known point name convention '{override_code}'"
                            )
                        else:
                            matched = TagBuilder.standard_tags_for_known_point(override_code)
                            note = (
                                f"'{override_code}' not found in flat_Name_Convention — "
                                "applied project Haystack standard tag convention"
                            )
                        if matched:
                            corr_col = self._corrected_col
                            if corr_col in df.columns:
                                df.at[idx, corr_col] = TagBuilder.append_note(
                                    df.at[idx, corr_col], note
                                )

                # Fallback: the point's standardized name resolution (used
                # to build 'dis') requires a strict >=0.87 match against
                # flat_Name_Convention's bbPointName, so it often fails on
                # real-world tisDisplayName phrasing (e.g. "Fan Operating
                # Mode" vs. bbPointName "FAN_OPER_MODE", ~0.82 similarity —
                # just below that cutoff). Re-try at a looser threshold,
                # scoped to the SAME equipment type, for TAGS ONLY — this
                # never renames 'dis', it only borrows the matched row's
                # tag set, and is flagged in the ValidationNotes column so it's
                # still subject to manual review.
                if not matched:
                    raw_name = TagBuilder.safe_str(row[addr_col]) if addr_col else ""
                    equip_type_guess = re.sub(r"_\d+$", "", equip) if equip else ""
                    for cand in (raw_name, dis):
                        if not cand:
                            continue
                        pkey = self._resolve_point_name_via_flat(
                            equip_type_guess, cand, threshold=0.75
                        )
                        if pkey:
                            matched = flat_lookup.get(pkey.lower(), "")
                            if matched:
                                break
                    if matched:
                        corr_col = self._corrected_col
                        if corr_col in df.columns:
                            df.at[idx, corr_col] = TagBuilder.append_note(
                                df.at[idx, corr_col],
                                "fullTagset filled via fuzzy flat_Name_Convention "
                                "match — verify point name/tags",
                            )

                if matched:
                    current = matched
                    df.at[idx, fts_col] = current
                    modified.add(int(idx))

            # ── Step B: enforce required tags ─────────────────────────────────
            if current:
                updated, changed = TagBuilder.ensure_tags(current, REQUIRED_TAGS)
                if changed:
                    df.at[idx, fts_col] = updated
                    modified.add(int(idx))
            else:
                # Even if lookup found nothing, add required tags as a placeholder
                df.at[idx, fts_col] = ",".join(REQUIRED_TAGS)
                modified.add(int(idx))

        return df, modified

    # ─────────────────────────────────────────────────────────────────────────
    # Lookup builders
    # ─────────────────────────────────────────────────────────────────────────

    def _build_master_lookup(self) -> Dict[str, str]:
        """
        Build ``{name.lower(): mapped_name}`` from master_dictionary_trane_v2.xlsx,
        indexing tisDisplayName (1/2/3), targetKey (1/2), sourceKey,
        Primary Key, and bbaiPointName.
        """
        COL_CANDIDATES = [
            "tisDisplayName", "tisDisplayName_1", "tisDisplayName_2", "tisDisplayName_3",
            "TIS Name", "tis_name", "tisName",
            "targetKey", "targetKey_1", "targetKey_2", "target_key",
            "sourceKey", "source_key", "sourceDisplayName",
            "Primary Key", "primaryKey", "primary_key",
            "mapped_name", "mappedName", "bbaiPointName", "bbai_point_name",
        ]
        lookup: Dict[str, str] = {}
        # Same names indexed per equipment_type ({name: {type norm: (type, mapped)}})
        # for _typed_point_name — the flat lookup above keeps first-wins.
        by_type: Dict[str, Dict[str, Tuple[str, str]]] = {}
        for df in self._master_dfs:
            mapped_col = self._find_col(
                df, ["mapped_name", "mappedName", "Primary Key", "primaryKey", "primary_key"]
            )
            if not mapped_col:
                continue
            type_col = self._find_col(df, ["equipment_type", "equipmentType", "Equipment Type"])
            name_cols = [c for c in COL_CANDIDATES if c in df.columns]
            for _, row in df.iterrows():
                mapp = TagBuilder.safe_str(row[mapped_col])
                if not mapp:
                    continue
                etype = TagBuilder.safe_str(row[type_col]) if type_col else ""
                for name_col in name_cols:
                    val = TagBuilder.safe_str(row[name_col])
                    if val:
                        lookup.setdefault(val.lower(), mapp)
                        if etype:
                            by_type.setdefault(val.lower(), {}).setdefault(self._type_norm(etype), (etype, mapp))
        self._master_by_type = by_type
        self._info(f"  Master dictionary lookup: {len(lookup):,} entries")
        return lookup

    def _build_master_point_type_lookup(self) -> Dict[str, str]:
        """
        Build ``{name.lower(): point_type}`` (input/output/value) from
        master_dictionary_trane_v2.xlsx, indexing all alternate display names,
        target keys, mapped names, and primary keys.
        """
        COL_CANDIDATES = [
            "tisDisplayName", "tisDisplayName_1", "tisDisplayName_2", "tisDisplayName_3",
            "TIS Name", "tis_name", "tisName",
            "targetKey", "targetKey_1", "targetKey_2", "target_key",
            "mapped_name", "mappedName", "Primary Key", "primaryKey", "primary_key",
        ]
        lookup: Dict[str, str] = {}
        for df in self._master_dfs:
            type_col = self._find_col(df, ["point_type", "pointType", "Point Type"])
            if not type_col:
                continue
            name_cols = [c for c in COL_CANDIDATES if c in df.columns]
            if not name_cols:
                continue
            for _, row in df.iterrows():
                ptype = TagBuilder.safe_str(row[type_col])
                if not ptype:
                    continue
                for name_col in name_cols:
                    val = TagBuilder.safe_str(row[name_col])
                    if val:
                        lookup.setdefault(val.lower(), ptype)
        return lookup

    def _build_flat_point_type_lookup(self) -> Dict[str, str]:
        """
        Build ``{primaryKey/bbPointName.lower(): point_type}`` from
        flat_Name_Convention's 'pointTypeOptions' column ('sensor' -> input,
        'cmd' -> output, 'sp' -> value).
        """
        if self._flat_df.empty:
            return {}
        opts_col = self._find_col(self._flat_df, ["pointTypeOptions", "point_type_options"])
        if not opts_col:
            return {}
        lookup: Dict[str, str] = {}
        for _, row in self._flat_df.iterrows():
            opts = TagBuilder.safe_str(row.get(opts_col, "")).lower()
            if not opts:
                continue
            if "cmd" in opts:
                ptype = "output"
            elif opts == "sensor":
                ptype = "input"
            elif opts == "sp":
                ptype = "value"
            else:
                ptype = "value"
            for col_name in ("primaryKey", "bbPointName"):
                if col_name in self._flat_df.columns:
                    val = TagBuilder.safe_str(row.get(col_name, ""))
                    if val:
                        lookup.setdefault(val.lower(), ptype)
        return lookup

    def _get_constant_pointlist_value(self, col_name: str) -> str:
        """
        Return the most common non-empty value of *col_name* across
        PointList — several columns (cov, extractionFrequency,
        maxExtractionFrequency, siteRef) are a single site-wide constant
        rather than something derivable per-point.
        """
        pl_sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if not pl_sheet:
            return ""
        pl_df = self._ws_to_df(self._wb[pl_sheet])
        if pl_df.empty:
            return ""
        col = self._find_col(pl_df, [col_name])
        if not col:
            return ""
        counts: Dict[str, int] = {}
        for v in pl_df[col]:
            sv = TagBuilder.safe_str(v)
            if sv:
                counts[sv] = counts.get(sv, 0) + 1
        return max(counts, key=counts.get) if counts else ""

    @staticmethod
    def _derive_kind(target_data_type: str, target_data_group: str) -> str:
        """Haystack 'kind' from Discovery's targetDataType/targetDataGroup."""
        tdt = (target_data_type or "").strip().lower()
        tdg = (target_data_group or "").strip().lower()
        if tdt in ("float", "integer", "int", "double", "number"):
            return "number"
        if tdg == "binary":
            return "bool"
        if tdg == "multistate":
            return "enumerate"
        return ""

    def _derive_object_type(
        self,
        target_data_group: str,
        point_type: str = "",
        tis_name: str = "",
        target_key: str = "",
        property_type: str = "",
        offerings: str = "",
        mapped_name: str = "",
        kind: str = "",
    ) -> str:
        """
        BACnet-style 2-letter 'objectType' (AI, AO, AV, BI, BO, BV, MI, MO, MV)
        from Discovery's targetDataGroup (Analog/Binary/Multistate) combined with
        point classification (input/output/value) determined from:
          1. Explicit point_type or master_dictionary lookup
          2. flat_Name_Convention pointTypeOptions lookup
          3. Discovery propertyType, offerings, and naming heuristics
          4. Standard BACnet/HVAC default (AV / BV / MV for software/internal points).

        Guarantees that a valid 2-letter BACnet objectType is ALWAYS returned
        (never single letters like 'A', 'B', 'M').
        """
        group = (target_data_group or "").strip().lower()
        if not group and kind:
            k = kind.strip().lower()
            if k == "bool":
                group = "binary"
            elif k == "enumerate":
                group = "multistate"
            elif k == "number":
                group = "analog"

        value_code = {"analog": "A", "binary": "B", "multistate": "M"}.get(group, "A")

        pt = (point_type or "").strip().lower()

        # 1. Master dictionary lookup if not directly provided
        if not pt:
            for k in (tis_name, target_key, mapped_name):
                if k and k.lower() in self._master_point_type_lookup:
                    pt = self._master_point_type_lookup[k.lower()]
                    break

        # 2. flat_Name_Convention lookup
        if not pt:
            for k in (mapped_name, target_key, tis_name):
                if k and k.lower() in self._flat_point_type_lookup:
                    pt = self._flat_point_type_lookup[k.lower()]
                    break

        # 3. Discovery attributes and naming heuristics
        if not pt:
            prop = (property_type or "").strip().lower()
            off = (offerings or "").strip().lower()
            combined_text = f"{tis_name} {target_key}".lower()

            if prop in ("characteristic", "calculated", "recommendation", "feedback"):
                pt = "value"
            elif any(w in combined_text for w in [
                "output", "startstop", "command", "cmd", "valveoutput",
                "pumpoutput", "speedoutput", "damperoutput",
            ]):
                pt = "output"
            elif "command" in off:
                pt = "output"
            elif any(w in combined_text for w in [
                "setpoint", "setpt", "offset", "limit", "ratio", "config",
                "mode", "state", "status", "alarm", "request", "req", "enable",
            ]):
                pt = "value"
            elif any(w in combined_text for w in [
                "temp", "temperature", "press", "flow", "humid", "sensor",
                "input", "voltage", "current", "power", "co2", "refrigerant",
            ]):
                pt = "input"
            else:
                # Standard BACnet / HVAC default for internal/software points
                pt = "value"

        class_code = {"input": "I", "output": "O", "value": "V"}.get(pt, "V")
        return value_code + class_code

    @staticmethod
    def _derive_unit_abbr(raw_unit: str, context_text: str = "") -> str:
        """Abbreviate Discovery's full-word unit (e.g. 'fahrenheit' -> 'F')."""
        key = (raw_unit or "").strip().lower()
        if not key or key == "nan":
            return "N"
        if key == "percent" and "humid" in (context_text or "").lower():
            return "PRH"
        return UnitAbbreviations.MAP.get(key, raw_unit.strip() if raw_unit else "")

    @staticmethod
    def _derive_writable(offerings: str) -> str:
        """'1' only when Discovery's offerings include a BBAI-COMMAND tag, else '0'."""
        return "1" if "command" in (offerings or "").lower() else "0"

    def _build_flat_assettype_groups(self) -> Dict[str, List[Tuple[str, str, str, str]]]:
        """
        Group flat_Name_Convention rows by normalized ``assetType``, and pre-index
        exact lookups for high-performance point name resolution.
        """
        groups: Dict[str, List[Tuple[str, str, str, str]]] = {}
        self._flat_exact_lookup = {}
        self._flat_global_exact_lookup = {}
        self._flat_resolve_cache = {}

        if self._flat_df.empty:
            return groups
        asset_col = self._find_col(self._flat_df, ["assetType"])
        bbp_col   = self._find_col(self._flat_df, ["bbPointName"])
        pkey_col  = self._find_col(self._flat_df, ["primaryKey"])
        if not asset_col or not bbp_col or not pkey_col:
            return groups
        for _, row in self._flat_df.iterrows():
            asset_type = TagBuilder.safe_str(row[asset_col])
            bb_point   = TagBuilder.safe_str(row[bbp_col])
            pkey       = TagBuilder.safe_str(row[pkey_col])
            if not asset_type or not bb_point or not pkey:
                continue
            at_norm  = TagBuilder._normalize_for_match(asset_type)
            bbp_norm = TagBuilder._normalize_for_match(bb_point)
            pk_norm  = TagBuilder._normalize_for_match(pkey)

            groups.setdefault(at_norm, []).append((bbp_norm, pkey, asset_type, bb_point))
            if at_norm:
                self._flat_exact_lookup.setdefault((at_norm, bbp_norm), pkey)
                self._flat_exact_lookup.setdefault((at_norm, pk_norm), pkey)
            self._flat_global_exact_lookup.setdefault(bbp_norm, pkey)
            self._flat_global_exact_lookup.setdefault(pk_norm, pkey)
        return groups

    # Address-type variant suffixes of a point name — same convention as
    # PointListProcessor's readOnly / feedbackRead / feedbackControl tag rule.
    _POINT_VARIANT_SUFFIX_RE = re.compile(r"_(?:F(?:EE)?DBACK_(?:READ|CTRL)|READ)$", re.IGNORECASE)

    @staticmethod
    def _type_norm(equipment_type: str) -> str:
        """Normalized equipment/asset type for comparison ('Pumps' == 'Pump')."""
        n = TagBuilder._normalize_for_match(equipment_type)
        return n[:-1] if n.endswith("s") and len(n) > 3 else n

    def _build_code_asset_types(self) -> Dict[str, str]:
        """
        ``{BB code: asset_type}`` from this workbook's EquipList (e.g.
        RET_FAN -> ReturnFans), only where every row of the code agrees.
        """
        sheet = self._find_sheet(self._wb, SheetNames.EQUIP_LIST)
        if not sheet:
            return {}
        df = self._ws_to_df(self._wb[sheet])
        dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
        at_col = self._find_col(df, ["asset_type", "assetType"])
        if df.empty or not dis_col or not at_col:
            return {}
        seen: Dict[str, Set[str]] = {}
        for _, r in df.iterrows():
            dis = TagBuilder.safe_str(r.get(dis_col, "")).strip().upper()
            at = TagBuilder.safe_str(r.get(at_col, "")).strip()
            if at and re.fullmatch(r"[A-Z0-9_]+", dis):
                seen.setdefault(re.sub(r"(?:_\d+)+$", "", dis), set()).add(at)
        return {code: next(iter(v)) for code, v in seen.items() if len(v) == 1}

    def _equip_asset_type(self, equip_name: str) -> Tuple[str, str]:
        """
        ``(BB code, flat assetType)`` for a BB-coded equipment name (e.g.
        'RET_FAN_25' -> ('RET_FAN', 'ReturnFans')), from this workbook's
        EquipList asset_type; ('', '') when unknown or not a flat assetType.
        """
        name = (equip_name or "").strip().upper()
        if not re.fullmatch(r"[A-Z0-9_]+", name):
            return "", ""
        code = re.sub(r"(?:_\d+)+$", "", name)
        asset = (
            getattr(self, "_code_asset_types", {}).get(code)
            or NewEquipNamer.asset_type_override_for_code(code)
        )
        if not asset or TagBuilder._normalize_for_match(asset) not in self._flat_assettype_groups:
            return "", ""
        return code, asset

    def _flat_point(self, at_norm: str, name: str) -> Optional[Tuple[str, str]]:
        """``(bbPointName, primaryKey)`` of the flat row of this assetType whose bbPointName is *name*."""
        name_norm = TagBuilder._normalize_for_match(name)
        for bbp_norm, pkey, _asset, bb_point in self._flat_assettype_groups.get(at_norm, []):
            if bbp_norm == name_norm:
                return bb_point, pkey
        return None

    # Sibling flat_Name_Convention asset types tried (in order) for a point
    # name the equipment's own asset type doesn't define — same equipment
    # family, so the point means the same thing (keys: normalized assetType).
    _ASSET_FAMILY_FALLBACK: Dict[str, Tuple[str, ...]] = {
        "ReturnFans": ("ExhaustFans", "OutFans", "StratificationFan"),
        "OutFans": ("ExhaustFans", "StratificationFan"),
        "StratificationFan": ("ExhaustFans", "OutFans"),
    }

    @classmethod
    def _family_fallback(cls, asset: str) -> Tuple[str, ...]:
        a = TagBuilder._normalize_for_match(asset or "")
        for key, fams in cls._ASSET_FAMILY_FALLBACK.items():
            if TagBuilder._normalize_for_match(key) == a:
                return fams
        return ()

    def _asset_scoped_tags(self, flat_lookup: Dict[str, str], dis: str) -> str:
        """
        flat_Name_Convention tags of '<assetType>-<point>' for a standard dis
        ('<device_no>-<EQUIP>-<POINT>-<objectType>-<unit>'), or '' — falling
        back to the same equipment family (_ASSET_FAMILY_FALLBACK).
        """
        parts = (dis or "").split("-")
        if self._device_no_prefix and parts and parts[0] == self._device_no_prefix:
            parts = parts[1:]
        if len(parts) < 2:
            return ""
        _, asset = self._equip_asset_type(parts[0])
        if not asset:
            return ""
        tags = flat_lookup.get(f"{asset}-{parts[1]}".lower(), "")
        if not tags:
            for fam_asset in self._family_fallback(asset):
                tags = flat_lookup.get(f"{fam_asset}-{parts[1]}".lower(), "")
                if tags:
                    break
        return tags

    def _flat_description_index(self) -> Dict[Tuple[str, str], Set[str]]:
        """``{(assetType norm, Description norm): {bbPointName}}`` from flat_Name_Convention."""
        if getattr(self, "_flat_desc_index", None) is None:
            index: Dict[Tuple[str, str], Set[str]] = {}
            cols = [self._find_col(self._flat_df, [c]) for c in ("assetType", "bbPointName", "Description")]
            if not self._flat_df.empty and all(cols):
                at_c, bbp_c, desc_c = cols
                for _, r in self._flat_df[[at_c, bbp_c, desc_c]].iterrows():
                    at = TagBuilder._normalize_for_match(TagBuilder.safe_str(r[at_c]))
                    desc = TagBuilder._normalize_for_match(TagBuilder.safe_str(r[desc_c]))
                    bbp = TagBuilder.safe_str(r[bbp_c])
                    if at and desc and bbp:
                        index.setdefault((at, desc), set()).add(bbp)
            self._flat_desc_index = index
        return self._flat_desc_index

    def _valid_for_asset(self, at_norm: str, at_type: str, name: str) -> str:
        """
        *name* (or its flat bbPointName spelling) when it is valid for this
        equipment type: defined for the assetType in flat_Name_Convention
        (directly or as a _READ/_FDBACK_* variant of a defined name), or
        mapped by master_dictionary for this equipment_type; else ''.
        """
        if not name:
            return ""
        hit = self._flat_point(at_norm, name)
        if hit:
            return hit[0]
        base = self._POINT_VARIANT_SUFFIX_RE.sub("", name)
        if base != name and self._flat_point(at_norm, base):
            return name
        for by_type in getattr(self, "_master_by_type", {}).values():
            if by_type.get(at_type, ("", ""))[1] == name:
                return name
        return ""

    def _typed_point_name(
        self, equip_name: str, point_keys: List[str], current: str = ""
    ) -> Tuple[str, str, bool]:
        """
        Point name for a point of *equip_name*, from the reference files and
        scoped to that equipment's own type — the master dictionary lookup
        above is type-blind (e.g. it gave a return fan's 'Start/Stop Output'
        the pump name 'P_SS'). Returns ``(name, note, unresolved)``:

          1. master_dictionary entry for this equipment type;
          2. master_dictionary maps the point only for OTHER types (e.g.
             Pumps-P_SS): the same point function on this equipment,
             '<BB code>_<function>' (RET_FAN_SS), when flat_Name_Convention
             defines it for this assetType;
          3. flat_Name_Convention row of this assetType whose Description
             equals the point name (e.g. 'Failure Status' -> ExhaustFans
             FAIL_STS), or whose bbPointName matches it;
          4. none of these -> ``unresolved`` (flagged; raw name kept).

        ('', '', False) when the equipment's type is unknown — the caller then
        keeps its existing behaviour.
        """
        code, asset = self._equip_asset_type(equip_name)
        if not asset:
            return "", "", False
        at_norm, at_type = TagBuilder._normalize_for_match(asset), self._type_norm(asset)
        # 0. the name the existing lookup chose (*current*) is kept whenever it
        #    is valid for this equipment type — only wrong-type names change.
        current = current.split("-")[-1] if current else ""
        kept = self._valid_for_asset(at_norm, at_type, current)
        if kept:
            return kept, "", False
        keys = list(dict.fromkeys(k for k in point_keys if k))  # caller's priority order
        display = next((k for k in keys if " " in k), keys[0] if keys else "")

        # Keys are tried one at a time in priority order (the first is the
        # name the type-blind master lookup matched), so a later, broader
        # key never overrides the point's own name.
        any_master = False
        for k in keys:
            by_type = getattr(self, "_master_by_type", {}).get(k.lower(), {})
            # Type-blind master match too: a master_dictionary row without an
            # equipment_type (or another file version) is only in this lookup.
            first = getattr(self, "_master_lookup", {}).get(k.lower(), "")
            if not by_type and not first:
                continue
            any_master = True
            if at_type in by_type:
                return by_type[at_type][1], "", False
            masters = list(dict.fromkeys([first] + sorted(m for _, m in by_type.values())))
            masters = [m.split("-")[-1] for m in masters if m]
            used = ", ".join(sorted(f"{t}-{m}" for t, m in by_type.values())) or first
            # (a) the master name is itself defined for this assetType, or is
            #     an address-type variant (_READ / _FDBACK_READ / _FDBACK_CTRL —
            #     the readOnly/feedback tag convention) of a name that is defined
            for m in masters:
                hit = self._flat_point(at_norm, m)
                if hit:
                    return hit[0], "", False
                base = self._POINT_VARIANT_SUFFIX_RE.sub("", m)
                if base != m and self._flat_point(at_norm, base):
                    return m, "", False
            # (b) the same point function on this equipment: '<BB code>_<fn>', then '<fn>'
            functions = sorted({m.rsplit("_", 1)[-1] for m in masters if "_" in m})
            for cand in [f"{code}_{fn}" for fn in functions] + functions:
                hit = self._flat_point(at_norm, cand)
                if hit:
                    return hit[0], (
                        f"point name '{hit[0]}' from flat_Name_Convention '{hit[1]}' — master_dictionary "
                        f"maps this point only for other equipment types ({used})"
                    ), False

        desc_index = self._flat_description_index()
        for k in keys:
            hits = desc_index.get((at_norm, TagBuilder._normalize_for_match(k)), set())
            if len(hits) == 1:
                name = next(iter(hits))
                return name, (
                    f"point name '{name}' from flat_Name_Convention ({asset}) Description '{k}' — "
                    "not in master_dictionary, verify"
                ), False
        # Same equipment family (e.g. ReturnFans -> ExhaustFans): the flat row of
        # a sibling asset type whose Description is this point name, when unique
        # (Failure Status -> ExhaustFans FAIL_STS for a return fan).
        for fam_asset in self._family_fallback(asset):
            fam_norm = TagBuilder._normalize_for_match(fam_asset)
            for k in keys:
                hits = desc_index.get((fam_norm, TagBuilder._normalize_for_match(k)), set())
                if len(hits) == 1:
                    name = next(iter(hits))
                    return name, (
                        f"point name '{name}' from flat_Name_Convention {fam_asset} Description '{k}' "
                        f"(no {asset} entry; same equipment family) — verify"
                    ), False
        for k in keys:
            pkey = self._resolve_point_name_via_flat(asset, k)
            if pkey and TagBuilder._normalize_for_match(pkey.split("-", 1)[0]) == at_norm:
                return pkey.split("-")[-1], "", False

        where = "master_dictionary only maps it for other equipment types" if any_master else "not in master_dictionary"
        return "", (
            f"{_NAME_FLAG}: point '{display}': no {asset} entry in flat_Name_Convention and {where} — "
            "needs manual review (raw name kept)"
        ), True

    def _resolve_flat_assettype_keys(self, equipment_type: str) -> List[str]:
        """
        Resolve a Discovery ``equipmentType`` (e.g. 'VAV-BOX') to matching
        normalized flat_Name_Convention ``assetType`` group key(s) (e.g. 'vav').
        Tries exact normalized equality first, then substring containment
        (min 3 normalized chars, to avoid trivial false positives).
        """
        et_norm = TagBuilder._normalize_for_match(equipment_type)
        if not et_norm:
            return []
        exact = [k for k in self._flat_assettype_groups if k == et_norm]
        if exact:
            return exact
        matches = []
        for k in self._flat_assettype_groups:
            shorter, longer = (k, et_norm) if len(k) <= len(et_norm) else (et_norm, k)
            if len(shorter) >= 3 and shorter in longer:
                matches.append(k)
        return matches

    def _resolve_point_name_via_flat(
        self, equipment_type: str, point_key: str, threshold: float = 0.87
    ) -> str:
        """
        Resolve a rescued point's standardized name to flat_Name_Convention's
        ``primaryKey`` value, restricted to rows whose ``assetType`` matches
        the point's equipment type, requiring an exact or near-exact
        (>= *threshold*) normalized match against ``bbPointName``.
        """
        # threshold is part of the cache key — the same (equipment_type,
        # point_key) pair can legitimately be re-queried at a different
        # (looser) threshold, e.g. by the tags-only fallback below.
        cache_key = (equipment_type, point_key, threshold)
        if cache_key in self._flat_resolve_cache:
            return self._flat_resolve_cache[cache_key]

        key_norm = TagBuilder._normalize_for_match(point_key)
        if not key_norm:
            self._flat_resolve_cache[cache_key] = ""
            return ""

        asset_keys = self._resolve_flat_assettype_keys(equipment_type)

        # 1. O(1) exact match within matching asset type(s)
        for ak in asset_keys:
            res = self._flat_exact_lookup.get((ak, key_norm))
            if res:
                self._flat_resolve_cache[cache_key] = res
                return res

        # 2. O(1) exact match globally across flat_Name_Convention
        res = self._flat_global_exact_lookup.get(key_norm)
        if res:
            self._flat_resolve_cache[cache_key] = res
            return res

        # 3. Fuzzy match within matching asset type(s)
        best_pkey = ""
        best_score = 0.0
        for ak in asset_keys:
            for bbp_norm, pkey, _asset_type, _bbp in self._flat_assettype_groups.get(ak, []):
                score = difflib.SequenceMatcher(None, key_norm, bbp_norm).ratio()
                if score > best_score:
                    best_score = score
                    best_pkey = pkey
                    if score >= 0.99:
                        break

        ans = best_pkey if best_score >= threshold else ""
        self._flat_resolve_cache[cache_key] = ans
        return ans

    # ─────────────────────────────────────────────────────────────────────────
    # Duplicate detection (equipment-scoped)
    # ─────────────────────────────────────────────────────────────────────────

    def _build_pointlist_existing_point_keys(self) -> Set[Tuple[str, str]]:
        """
        Build ``{(controllerId.lower(), pointAddress), ...}`` from PointList's
        CURRENT rows — used to flag a rescued point as "already exists in
        PointList" only when BOTH its equipment AND its specific point
        address match an existing row (never by point name alone).
        """
        keys: Set[Tuple[str, str]] = set()
        pl_sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if not pl_sheet:
            return keys
        pl_df = self._ws_to_df(self._wb[pl_sheet])
        if pl_df.empty or "controllerId" not in pl_df.columns or "pointAddress" not in pl_df.columns:
            return keys
        for _, row in pl_df.iterrows():
            ctrl = TagBuilder.safe_str(row.get("controllerId", "")).lower()
            addr = TagBuilder.normalize_id(row.get("pointAddress", ""))
            if ctrl and addr:
                keys.add((ctrl, addr))
        return keys

    @staticmethod
    def _compute_point_dedup_key(
        equip_id_val: str,
        mapped_equip_id_val: str,
        equip_name: str,
        disc_row: Optional[pd.Series],
        tis_name: str,
        point_id: str,
    ) -> Optional[Tuple[str, str]]:
        """
        Build an (equipment, point) composite key so duplicate checks never
        collide across different equipment sharing the same point name (e.g.
        "AlarmStatus" on Boiler 1 vs. Boiler 2) nor across different points
        on the same equipment (e.g. "STS" vs. "SUP_TEMP" on the same boiler).

        Prefers Discovery CSV's own authoritative ``equipmentId``/``propertyId``
        when a Discovery row was matched; falls back to the unmapped sheet's
        own equipment identifiers/point name otherwise. Returns ``None`` when
        either half of the key can't be reliably determined, so ambiguous
        rows are never flagged (avoids false positives on incomplete data).
        """
        if disc_row is not None:
            equip_key = TagBuilder.safe_str(disc_row.get("equipmentId", "")).lower()
            point_key = TagBuilder.normalize_id(disc_row.get("propertyId", ""))
            if not point_key:
                point_key = TagBuilder.safe_str(disc_row.get("targetKey", "")).strip().lower()
        else:
            equip_key = ""
            point_key = ""

        if not equip_key:
            equip_key = (equip_id_val or mapped_equip_id_val or equip_name or "").strip().lower()
        if not point_key:
            point_key = (tis_name or point_id or "").strip().lower()

        if not equip_key or not point_key:
            return None
        return (equip_key, point_key)

    def _build_discovery_lookup(self) -> None:
        """
        Build multi-tier equipment-scoped and global indices from Discovery CSV.

        Indexes rows by:
          • (equipmentId, point_key)
          • (equipmentName, point_key)
          • (normalized equipmentName, point_key)
          • (normalized equipmentType, point_key)
          • equipmentId -> [rows...]
          • equipmentName -> [rows...]
          • point_key -> first row (global fallback)
        """
        self._disc_by_eid_and_key = {}
        self._disc_by_ename_and_key = {}
        self._disc_by_norm_ename_and_key = {}
        self._disc_by_atype_and_key = {}
        self._disc_norm_enames = []
        self._disc_by_eid = {}
        self._disc_by_ename = {}
        self._disc_global_key = {}

        if self._discovery_df.empty:
            return

        # Start with known alias lists
        index_cols: List[str] = []
        for alt_list in (DiscoveryCols.TIS_ALTS, DiscoveryCols.POINT_ALTS):
            col = self._find_col(self._discovery_df, alt_list)
            if col and col not in index_cols:
                index_cols.append(col)

        # Explicitly add key Discovery CSV columns that mirror unmapped sheet columns
        for explicit_col in (
            "targetKey", "sourceKey", "bbaiPointName", "propertyId",
            "primary_key", "primaryKey", "metadata_tisDisplayName",
        ):
            if explicit_col in self._discovery_df.columns and explicit_col not in index_cols:
                index_cols.append(explicit_col)

        # Also include any column whose name suggests names / identifiers
        for c in self._discovery_df.columns:
            cl = c.lower()
            if (
                any(k in cl for k in ("name", "dis", "ref", "identifier"))
                and c not in index_cols
            ):
                index_cols.append(c)

        for _, row in self._discovery_df.iterrows():
            eid   = TagBuilder.safe_str(row.get("equipmentId", "")).lower()
            ename = TagBuilder.safe_str(row.get("equipmentName", "")).lower()
            ename_norm = TagBuilder._normalize_for_match(ename)
            etype = TagBuilder.safe_str(row.get("equipmentType", "")).lower()
            etype_norm = TagBuilder._normalize_for_match(etype)

            if eid:
                self._disc_by_eid.setdefault(eid, []).append(row)
            if ename:
                self._disc_by_ename.setdefault(ename, []).append(row)
            if ename_norm and eid and (ename_norm, eid) not in self._disc_norm_enames:
                self._disc_norm_enames.append((ename_norm, eid))

            for col in index_cols:
                key = TagBuilder.safe_str(row.get(col, "")).lower()
                if key and len(key) > 1:
                    if eid:
                        self._disc_by_eid_and_key.setdefault((eid, key), row)
                    if ename:
                        self._disc_by_ename_and_key.setdefault((ename, key), row)
                    if ename_norm:
                        self._disc_by_norm_ename_and_key.setdefault((ename_norm, key), row)
                    if etype_norm:
                        self._disc_by_atype_and_key.setdefault((etype_norm, key), row)
                    self._disc_global_key.setdefault(key, row)

        self._info(
            f"  Discovery CSV indexed: {len(self._disc_by_eid):,} equipment IDs, "
            f"{len(self._disc_by_ename):,} equipment names, "
            f"{len(self._disc_global_key):,} global point keys."
        )

    def _replacement_point_hint(
        self, mapped_equip_id_val: str, search_vals: List[str], old_equip_id: str = ""
    ) -> str:
        """
        For a point of equipment that is gone from Discovery: when its EquipList
        row was taken over by a new Discovery object (see
        NewEquipNamer.link_replacement_objects), say whether the SAME point
        exists there — it is then rescued from that object's own row, so this
        old copy is not a loss.
        """
        namer = getattr(self, "_new_equip_namer", None)
        if namer is None:
            return ""
        new_eid = new_name = ""
        # by the old Discovery object the row belongs to, else its EquipList row
        old_obj = (old_equip_id or "").lower()
        for eid, (row_id, _dis, name, old) in namer.replacement_links().items():
            if old_obj and old_obj in {o.strip() for o in old.split(",")}:
                new_eid, new_name = eid, name
                break
        if not new_eid and mapped_equip_id_val:
            objs = [e for e in namer.replaced_rows().get(TagBuilder.normalize_id(mapped_equip_id_val), []) if not e[3]]
            if objs:
                new_eid, new_name = objs[0][0], objs[0][1]
        if not new_eid:
            return ""
        found = any(self._disc_by_eid_and_key.get((new_eid, v.lower())) is not None for v in search_vals if v)
        if found:
            return f"; same point exists on new Discovery object '{new_name}' — rescued from it, this is the old copy"
        return f"; not on new Discovery object '{new_name}' either — point no longer in the BMS export"

    def _find_discovery_row(
        self,
        search_vals: List[str],
        point_id: str = "",
        equip_name: str = "",
        equip_id_val: str = "",
        mapped_equip_id_val: str = "",
        asset_type: str = "",
    ) -> Optional[pd.Series]:
        """
        Find the matching Discovery CSV row for an unmapped point in the context
        of its equipment (preventing duplicate controllerIds from being falsely
        assigned across different equipment).
        """
        if self._discovery_df.empty or not search_vals:
            return None

        # 1. Collect candidate equipmentId GUIDs
        candidate_eids: List[str] = []
        if equip_id_val:
            candidate_eids.append(equip_id_val.lower())
        if mapped_equip_id_val:
            ctrl = self._equip_to_ctrl_lookup.get(mapped_equip_id_val.lower(), "")
            if ctrl and ctrl not in candidate_eids:
                candidate_eids.append(ctrl.lower())

        # 2. Collect candidate equipment names
        candidate_enames: List[str] = []
        if equip_name:
            candidate_enames.append(equip_name.lower())

        # If we have equipment IDs, also look up their Discovery equipmentName
        for eid in candidate_eids:
            rows = self._disc_by_eid.get(eid, [])
            if rows:
                dename = TagBuilder.safe_str(rows[0].get("equipmentName", "")).lower()
                if dename and dename not in candidate_enames:
                    candidate_enames.append(dename)

        # If we have equipment names, also look up their Discovery equipmentId
        for ename in candidate_enames:
            rows = self._disc_by_ename.get(ename, [])
            if rows:
                deid = TagBuilder.safe_str(rows[0].get("equipmentId", "")).lower()
                if deid and deid not in candidate_eids:
                    candidate_eids.append(deid)

        # Tier 1: Search by Equipment ID (GUID) + point key
        for eid in candidate_eids:
            for val in search_vals:
                row = self._disc_by_eid_and_key.get((eid, val.lower()))
                if row is not None:
                    return row

        # Tier 2: Search by Equipment Name + point key
        for ename in candidate_enames:
            for val in search_vals:
                row = self._disc_by_ename_and_key.get((ename, val.lower()))
                if row is not None:
                    return row

        # Tier 3: Search by partial/normalized Equipment Name
        if candidate_enames:
            for ename in candidate_enames:
                ename_norm = TagBuilder._normalize_for_match(ename)
                if not ename_norm:
                    continue
                # Exact normalized match
                for val in search_vals:
                    row = self._disc_by_norm_ename_and_key.get((ename_norm, val.lower()))
                    if row is not None:
                        return row
                # Substring normalized match
                for disc_ename_norm, deid in self._disc_norm_enames:
                    if (
                        ename_norm == disc_ename_norm
                        or (len(ename_norm) >= 4 and ename_norm in disc_ename_norm)
                        or (len(disc_ename_norm) >= 4 and disc_ename_norm in ename_norm)
                    ):
                        for val in search_vals:
                            row = self._disc_by_eid_and_key.get((deid, val.lower()))
                            if row is not None:
                                return row

        # Tier 4: Search by asset_type / equipmentType (O(1) dictionary lookup)
        if asset_type:
            atype_norm = TagBuilder._normalize_for_match(asset_type)
            if atype_norm:
                for val in search_vals:
                    row = self._disc_by_atype_and_key.get((atype_norm, val.lower()))
                    if row is not None:
                        return row

        # Tier 5: Global point key fallback (only if no equipment match found)
        for val in search_vals:
            row = self._disc_global_key.get(val.lower())
            if row is not None:
                return row

        # Tier 6: Substring / partial search fallback
        for val in search_vals:
            row = self._search_discovery_csv(val, point_id)
            if row is not None:
                return row

        return None

        return None

    def _search_discovery_csv(
        self, tis_name: str, point_id: str
    ) -> Optional[pd.Series]:
        """
        Fallback partial / cross-column search in Discovery CSV.

        Used when the exact key lookup in ``discovery_lookup`` fails.
        Scans all string-typed columns for an exact match, then for a
        substring match.  Returns the first matching row or ``None``.
        """
        if self._discovery_df.empty:
            return None

        search_vals = [
            v.lower().strip()
            for v in [tis_name, point_id]
            if v and len(v.strip()) > 2
        ]
        if not search_vals:
            return None

        obj_cols = self._discovery_df.select_dtypes(include="object").columns.tolist()

        # Pass 1 — exact match (fast)
        for col in obj_cols:
            col_lower = (
                self._discovery_df[col].astype(str).str.strip().str.lower()
            )
            for val in search_vals:
                mask = col_lower == val
                if mask.any():
                    return self._discovery_df[mask].iloc[0]

        # Pass 2 — substring containment (slower, less precise)
        for col in obj_cols:
            col_lower = (
                self._discovery_df[col].astype(str).str.strip().str.lower()
            )
            for val in search_vals:
                mask = col_lower.str.contains(val, na=False, regex=False)
                if mask.any():
                    return self._discovery_df[mask].iloc[0]

        return None

    # ─────────────────────────────────────────────────────────────────────────
    # Row construction
    # ─────────────────────────────────────────────────────────────────────────

    def _build_rescued_row(
        self,
        point_id: str,
        tis_name: str,
        mapped_name: str,
        disc_row: Optional[pd.Series],
        target_cols: List[str],
        rescue_source: str = "",
        mapped_equip_dis: str = "",
        mapped_equip_id_val: str = "",
    ) -> Dict[str, Any]:
        """
        Construct a rescued-point row dict aligned to *target_cols*.

        Population strategy (in order):
          1. Direct column-name match (col appears in both disc_row and target_cols).
          2. Explicit Discovery-CSV → PointList field mapping (handles the
             structural difference between the two schemas, e.g.
             ``equipmentName`` → ``equipName``, ``targetMeasureUnit`` → ``unit``).
          3. Constructed dis name from Discovery CSV fields.
        """
        # Explicit Discovery CSV column → PointList column mapping
        # Keys are PointList column names; values are Discovery CSV candidates
        # tried in order.
        DISC_TO_POINT: Dict[str, List[str]] = {
            PointListCols.DIS:         ["tisDisplayName", "sourceDisplayName",
                                        "bbaiPointName", "sourceKey"],
            PointListCols.EQUIP_NAME:  ["equipmentName", "equipName"],
            PointListCols.POINT_DIS:   ["tisDisplayName", "sourceKey",
                                        "sourceDisplayName"],
            "pointAddress":            ["propertyId"],
            "addressType":             ["tisDisplayName"],
            "equipmentType":           ["equipmentType"],
            "sourceKey":               ["sourceKey"],
            "targetKey":               ["targetKey"],
            "minValue":                ["minValue"],
            "maxValue":                ["maxValue"],
            "propertyType":            ["propertyType"],
            "sourceUri":               ["sourceUri"],
            "equipmentId":             ["equipmentId"],
            "bbaiPointName":           ["bbaiPointName"],
        }

        row: Dict[str, Any] = {col: "" for col in target_cols}
        row[self._corrected_col] = ""

        if disc_row is not None:
            # Pass 1 — direct match (column name the same in both schemas).
            # 'id' is deliberately skipped: Discovery CSV happens to have its
            # own 'id' column (a per-point property/address id, unrelated to
            # PointList's row-identity numbering) — copying it verbatim would
            # produce non-unique, meaningless PointList ids. A fresh
            # sequential id is assigned once all rows are collected instead.
            for col in target_cols:
                if col == "id":
                    continue
                disc_val = TagBuilder.safe_str(disc_row.get(col, ""))
                if disc_val:
                    row[col] = disc_val

            # Pass 2 — explicit cross-schema mapping
            for target_col in target_cols:
                if row.get(target_col):
                    continue  # already filled by direct match
                for src_col in DISC_TO_POINT.get(target_col, []):
                    val = TagBuilder.safe_str(disc_row.get(src_col, ""))
                    if val:
                        row[target_col] = val
                        break

            # PointList-format fields derived from Discovery CSV +
            # master_dictionary_trane_v2 — not a verbatim column copy, since
            # Discovery's own values use different vocabularies (e.g. raw
            # 'fahrenheit' vs PointList's abbreviated 'F').
            tis_val = TagBuilder.safe_str(disc_row.get("tisDisplayName", "")) or tis_name
            target_data_type  = TagBuilder.safe_str(disc_row.get("targetDataType", ""))
            target_data_group = TagBuilder.safe_str(disc_row.get("targetDataGroup", ""))
            if "kind" in target_cols:
                row["kind"] = self._derive_kind(target_data_type, target_data_group)
            if "objectType" in target_cols:
                point_type = self._master_point_type_lookup.get(tis_val.lower(), "") if tis_val else ""
                prop_type = TagBuilder.safe_str(disc_row.get("propertyType", ""))
                offerings = TagBuilder.safe_str(disc_row.get("offerings", ""))
                target_key = TagBuilder.safe_str(disc_row.get("targetKey", ""))
                row["objectType"] = self._derive_object_type(
                    target_data_group,
                    point_type=point_type,
                    tis_name=tis_val,
                    target_key=target_key,
                    property_type=prop_type,
                    offerings=offerings,
                    mapped_name=mapped_name,
                    kind=row.get("kind", ""),
                )
            if "unit" in target_cols:
                raw_unit = (
                    TagBuilder.safe_str(disc_row.get("targetMeasureUnit", ""))
                    or TagBuilder.safe_str(disc_row.get("sourceMeasureUnit", ""))
                )
                row["unit"] = self._derive_unit_abbr(raw_unit, tis_val)
            if "writable" in target_cols:
                row["writable"] = self._derive_writable(TagBuilder.safe_str(disc_row.get("offerings", "")))

        if "objectType" in target_cols and not row.get("objectType"):
            row["objectType"] = self._derive_object_type(
                target_data_group="",
                point_type="",
                tis_name=tis_name,
                target_key="",
                property_type="",
                offerings="",
                mapped_name=mapped_name,
                kind=row.get("kind", ""),
            )

        # "Occupancy: Active" is always objectType 'MV'/kind 'enumerate' per
        # project Haystack standard, never 'BI'/'bool', regardless of
        # whatever the generic derivation above produced.
        if re.match(r"^occupancy\s*:\s*active$", TagBuilder.safe_str(row.get("addressType", "")).strip(), re.IGNORECASE):
            row["objectType"] = "MV"
            if "kind" in target_cols:
                row["kind"] = "enumerate"
            row[self._corrected_col] = TagBuilder.append_note(
                row[self._corrected_col],
                "'Occupancy: Active' standardized: objectType BI->MV, kind bool->enumerate",
            )

        # Site-wide constants (same for every PointList row) rather than
        # anything derivable per-point.
        for const_col, const_val in self._pointlist_constants.items():
            if const_col in target_cols and const_val:
                row[const_col] = const_val

        # Traceability columns, filled whenever a Discovery row is known —
        # 'controllerId' is the raw equipmentId; 'equipId' is known now either
        # from an explicit 'mapped_equipment_id' (highest priority — the
        # equipment is already a known EquipList row) or from the equipment
        # already resolved via PointList's controllerId join. New equipment's
        # id is backfilled later by EquipListProcessor, once rescuedEquip
        # assigns it one — see equiplist_processor.py.
        equip_id = TagBuilder.safe_str(disc_row.get("equipmentId", "")) if disc_row is not None else ""
        if "controllerId" in target_cols:
            if equip_id:
                row["controllerId"] = equip_id
            elif mapped_equip_id_val:
                known_ctrl = self._equip_to_ctrl_lookup.get(mapped_equip_id_val.lower(), "")
                if known_ctrl:
                    row["controllerId"] = known_ctrl

        if "equipId" in target_cols:
            if mapped_equip_id_val:
                row["equipId"] = mapped_equip_id_val
            elif equip_id:
                looked_up_id = self._equip_id_lookup.get(equip_id.lower(), "")
                if looked_up_id:
                    row["equipId"] = looked_up_id

        # Build / overwrite the dis (display name) field, following PointList's
        # standard '<device_no>-<canonicalEquip>-<PKEY>-<objectType>-<unit>'
        # convention rather than embedding raw Discovery strings verbatim.
        #
        # Known-point-name override, checked against the raw tis_name ALONE
        # (used only by the no-disc_row fallback branches below — the
        # disc_row-present branch recomputes its own richer candidate list).
        # Bug fixed here: this override previously only ran inside the
        # 'disc_row is not None' branch, so a point whose Discovery-CSV row
        # couldn't be matched (e.g. equipment known only via
        # 'mapped_equipment_id') silently used the raw tis_name verbatim —
        # e.g. "Comp 1A Starts" never became "COMP_SS_1A" whenever Discovery
        # lookup failed for that exact point, even though the override
        # pattern matched the raw name just fine.
        tis_override_pkey = TagBuilder.match_known_point_name_override(tis_name) if tis_name else ""
        if "addressType" in target_cols and not row.get("addressType") and tis_name:
            row["addressType"] = tis_name

        if mapped_name:
            if disc_row is not None:
                canonical_equip = (
                    self._equip_canonical_lookup.get(equip_id.lower(), "")
                    if equip_id else ""
                )
                raw_equip_name = (
                    TagBuilder.safe_str(disc_row.get("equipmentName", ""))
                    or TagBuilder.safe_str(disc_row.get("equipName", ""))
                )
                # 'mapped_equipment_id' (already-known EquipList row) beats
                # both the controllerId-join canonical name and the
                # new-equipment abbreviation fallback.
                equip, _name_note = (
                    (mapped_equip_dis, "")
                    if mapped_equip_dis
                    else (canonical_equip, "")
                    if canonical_equip
                    else self._new_equip_namer.resolve(
                        equip_id,
                        TagBuilder.safe_str(disc_row.get("equipmentType", "")),
                        raw_equip_name,
                    )
                )
                # PKEY: a known-point-name override (e.g. compressor per-leg
                # points like "Comp 1A Starts"/"Comp 1A Current Draw Line 1
                # (%RLA)") ALWAYS wins first, even over a master_dictionary/
                # flat_Name_Convention 'mapped_name' hit — these raw names
                # are generic enough that master_dictionary fuzzy-matching
                # can land on an unrelated or template-placeholder entry
                # (e.g. a literal "(X)" leg placeholder, or the SAME row for
                # every line number), silently collapsing distinct points
                # (1A/1B, L1/L2/L3) down to one duplicate dis. Otherwise,
                # prefer master_dictionary/flat_Name_Convention's canonical
                # mapped_name; if neither matched, attempt resolution via
                # flat_Name_Convention using all Discovery key aliases
                # (bbaiPointName, targetKey, sourceKey, tisDisplayName).
                # Falls back to the raw point name/targetKey only when no
                # standard match is found, and flags the row for manual review.
                equip_type_raw = TagBuilder.safe_str(disc_row.get("equipmentType", ""))
                point_keys = [
                    TagBuilder.safe_str(disc_row.get("bbaiPointName", "")),
                    TagBuilder.safe_str(disc_row.get("targetKey", "")),
                    TagBuilder.safe_str(disc_row.get("sourceKey", "")),
                    TagBuilder.safe_str(disc_row.get("tisDisplayName", "")),
                    tis_name,
                ]
                override_pkey = ""
                for pk_cand in point_keys:
                    if pk_cand:
                        override_pkey = TagBuilder.match_known_point_name_override(pk_cand)
                        if override_pkey:
                            break

                typed_name, typed_note, typed_unresolved = (
                    ("", "", False) if override_pkey else self._typed_point_name(
                        equip, [tis_name] + point_keys,
                        current=mapped_name if rescue_source in ("master_dictionary", "flat_Name_Convention") else "",
                    )
                )
                if typed_note:
                    row[self._corrected_col] = TagBuilder.append_note(row[self._corrected_col], typed_note)
                if override_pkey:
                    p_dis = override_pkey
                elif typed_name:
                    p_dis = typed_name
                elif typed_unresolved:
                    p_dis = (
                        TagBuilder.safe_str(disc_row.get("targetKey", ""))
                        or TagBuilder.safe_str(disc_row.get("tisDisplayName", ""))
                        or tis_name
                    )
                elif mapped_name and rescue_source in ("master_dictionary", "flat_Name_Convention"):
                    p_dis = mapped_name.split("-")[-1] if "-" in mapped_name else mapped_name
                else:
                    p_dis = ""
                    for pk_cand in point_keys:
                        if pk_cand:
                            resolved = self._resolve_point_name_via_flat(equip_type_raw, pk_cand)
                            if resolved:
                                p_dis = resolved.split("-")[-1] if "-" in resolved else resolved
                                break
                    if not p_dis:
                        p_dis = (
                            TagBuilder.safe_str(disc_row.get("targetKey", ""))
                            or TagBuilder.safe_str(disc_row.get("tisDisplayName", ""))
                            or tis_name
                        )
                        row[self._corrected_col] = TagBuilder.append_note(
                            row[self._corrected_col],
                            "point name not found in flat_Name_Convention primaryKey — needs manual review",
                        )
                otype = TagBuilder.safe_str(row.get("objectType", ""))
                unit  = TagBuilder.safe_str(row.get("unit", ""))
                naming = "-".join(
                    p for p in (self._device_no_prefix, equip, p_dis, otype, unit) if p
                )
                row[PointListCols.DIS] = naming or mapped_name
            elif mapped_equip_dis:
                # No Discovery CSV row at all, but the equipment is still
                # known via 'mapped_equipment_id' — build a standard dis
                # using the unmapped sheet's own point name as the PKEY,
                # unless a known-point-name override matches the raw name.
                typed_name, typed_note, _ = (
                    ("", "", False) if tis_override_pkey else self._typed_point_name(
                        mapped_equip_dis, [tis_name],
                        current=mapped_name if rescue_source in ("master_dictionary", "flat_Name_Convention") else "",
                    )
                )
                if typed_note:
                    row[self._corrected_col] = TagBuilder.append_note(row[self._corrected_col], typed_note)
                naming = "-".join(
                    p for p in (self._device_no_prefix, mapped_equip_dis, tis_override_pkey or typed_name or tis_name) if p
                )
                row[PointListCols.DIS] = naming or mapped_name
            else:
                row[PointListCols.DIS] = mapped_name
        elif mapped_equip_dis and tis_name:
            row[PointListCols.DIS] = "-".join(
                p for p in (self._device_no_prefix, mapped_equip_dis, tis_override_pkey or tis_name) if p
            )
        elif tis_name:
            row[PointListCols.DIS] = tis_override_pkey or tis_name

        # Traceability: keep the original identifier
        row["point_identifier_original"] = point_id

        # Default flag values — only when the columns exist and are blank.
        empty_cols = pd.DataFrame(columns=target_cols)
        ov_col = self._find_col(empty_cols, PointListCols.OVERRIDDEN_ALTS)
        if ov_col and not row.get(ov_col):
            row[ov_col] = "FALSE"
        am_col = self._find_col(empty_cols, PointListCols.ALREADY_MAPPED_ALTS)
        if am_col and not row.get(am_col):
            row[am_col] = "FALSE"

        return row

    # ─────────────────────────────────────────────────────────────────────────
    # Standard 'dis' naming helpers
    # ─────────────────────────────────────────────────────────────────────────

    def _build_equipment_id_to_canonical_name(self) -> Dict[str, str]:
        """
        Map ``{Discovery equipmentId.lower(): EquipList canonical 'dis' name}``.
        Also populates ``self._equip_id_lookup`` with the matching EquipList
        row id, for rescuedPoints' 'equipId' column.

        PointList retains the join: ``controllerId`` is the raw Discovery
        equipmentId, ``equipId`` is the row id of the EquipList entry it was
        resolved to. Without this, rescued points would embed the raw
        Discovery ``equipmentName`` sentence instead of the standardized
        equipment name (e.g. 'AHU_01') that real PointList rows use.
        """
        pl_sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        eq_sheet = self._find_sheet(self._wb, SheetNames.EQUIP_LIST)
        if not pl_sheet or not eq_sheet:
            return {}

        pl_df = self._ws_to_df(self._wb[pl_sheet])
        eq_df = self._ws_to_df(self._wb[eq_sheet])
        if pl_df.empty or eq_df.empty:
            return {}

        ctrl_col    = self._find_col(pl_df, ["controllerId", "ControllerId", "controller_id"])
        equipid_col = self._find_col(pl_df, ["equipId", "EquipId", "equip_id"])
        eq_id_col   = self._find_col(eq_df, ["id", "Id", "ID"])
        eq_dis_col  = self._find_col(eq_df, EquipListCols.EQUIP_ALTS)
        if not (ctrl_col and equipid_col and eq_id_col and eq_dis_col):
            return {}

        id_to_dis = {
            TagBuilder.safe_str(row[eq_id_col]): TagBuilder.safe_str(row[eq_dis_col])
            for _, row in eq_df.iterrows()
        }

        lookup: Dict[str, str] = {}
        for _, row in pl_df.iterrows():
            ctrl = TagBuilder.safe_str(row.get(ctrl_col, "")).lower()
            eqid = TagBuilder.normalize_id(row.get(equipid_col, ""))
            if ctrl and eqid:
                self._equip_id_lookup.setdefault(ctrl, eqid)
                self._equip_to_ctrl_lookup.setdefault(eqid.lower(), ctrl)
                if eqid in id_to_dis:
                    lookup.setdefault(ctrl, id_to_dis[eqid])

        eq_ctrl_col = self._find_col(eq_df, ["controllerId", "ControllerId", "controller_id"])
        if eq_ctrl_col:
            for _, row in eq_df.iterrows():
                ctrl = TagBuilder.safe_str(row.get(eq_ctrl_col, "")).lower()
                eqid = TagBuilder.normalize_id(row.get(eq_id_col, ""))
                if ctrl and eqid:
                    self._equip_id_lookup.setdefault(ctrl, eqid)
                    self._equip_to_ctrl_lookup.setdefault(eqid.lower(), ctrl)
                    if eqid in id_to_dis:
                        lookup.setdefault(ctrl, id_to_dis[eqid])
        return lookup

    def _build_equiplist_id_to_dis(self) -> Dict[str, str]:
        """Map ``{EquipList row id: dis}`` directly, for 'mapped_equipment_id' lookups."""
        eq_sheet = self._find_sheet(self._wb, SheetNames.EQUIP_LIST)
        if not eq_sheet:
            return {}
        eq_df = self._ws_to_df(self._wb[eq_sheet])
        if eq_df.empty:
            return {}
        eq_id_col  = self._find_col(eq_df, ["id", "Id", "ID"])
        eq_dis_col = self._find_col(eq_df, EquipListCols.EQUIP_ALTS)
        if not (eq_id_col and eq_dis_col):
            return {}
        return {
            TagBuilder.normalize_id(row[eq_id_col]): TagBuilder.safe_str(row[eq_dis_col])
            for _, row in eq_df.iterrows()
        }

    def _get_next_id(self, sheet_name: str) -> int:
        """Next sequential integer id, continuing *sheet_name*'s own 'id' numbering."""
        sheet = self._find_sheet(self._wb, sheet_name)
        if not sheet:
            return 1
        ws = self._wb[sheet]
        header_row = next(ws.iter_rows(min_row=1, max_row=1), None)
        if not header_row:
            return 1
        headers = [c.value for c in header_row]
        if "id" not in headers:
            return 1
        id_idx = headers.index("id")
        max_id = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            val = row[id_idx] if id_idx < len(row) else None
            try:
                max_id = max(max_id, int(val))
            except (TypeError, ValueError):
                continue
        return max_id + 1

    def _get_device_no_prefix(self) -> str:
        """
        Derive the leading numeric device-number token PointList's own
        ``dis`` values use (e.g. '100' in '100-AHU_01-COOL_MOD_MAX_SP-AV-P'),
        rather than hard-coding a project-specific constant.
        """
        pl_sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if not pl_sheet:
            return ""
        ws = self._wb[pl_sheet]
        header_row = next(ws.iter_rows(min_row=1, max_row=1), None)
        if not header_row:
            return ""
        headers = [c.value for c in header_row]
        if "dis" not in headers:
            return ""
        dis_idx = headers.index("dis")
        for row in ws.iter_rows(min_row=2, max_row=50, values_only=True):
            val = TagBuilder.safe_str(row[dis_idx]) if dis_idx < len(row) else ""
            if val and "-" in val:
                head = val.split("-", 1)[0]
                if head.isdigit():
                    return head
        return ""
        return ""

    def _get_pointlist_columns(self) -> List[str]:
        """
        Return the column list from the PointList sheet (for structural parity).
        Falls back to a sensible default list when PointList is absent.
        """
        pl_sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if pl_sheet:
            ws = self._wb[pl_sheet]
            headers = [
                c.value
                for c in next(ws.iter_rows(min_row=1, max_row=1))
            ]
            return [str(h) for h in headers if h is not None]
        return [
            "dis", "fullTagSet", "equipName", "pointDisName",
            "objectType", "unit", "prefix",
        ]

    # ─────────────────────────────────────────────────────────────────────────
    # Sheet writer
    # ─────────────────────────────────────────────────────────────────────────

    def _apply_pointlist_rules(self, df: pd.DataFrame, phase: str) -> Tuple[pd.DataFrame, Set[int]]:
        """
        Run pointList's own rules (PointListProcessor methods, unchanged) on
        the rescued rows, so both sheets follow the same rules:

        * ``renames`` — Trane AI duplicate fix, known point name overrides,
          'Occupancy: Active' -> MV/enumerate, RTU Space Temp names,
          'Occupancy: Detailed' duplicate flag, points under a Plant flag.
        * ``checks``  — 'Duplicate Point' check, fullTagset column
          corrections ((AI)/Config deletion candidate, DP writable=1 (TIS untouched),
          sensor|sp, readOnly/feedbackControl/feedbackRead, cmd conflicts,
          minVal/maxVal, enumConversion, Ref format, duplicate tags) and
          heat exchanger point tags.

        'not rescued' rows are skipped. A separate result object keeps
        pointList's own counters unchanged. Returns (df, changed df indices).
        """
        from processors.pointlist_processor import PointListProcessor

        notes_col = self._corrected_col
        if df.empty or notes_col not in df.columns:
            return df, set()
        mask = ~df[notes_col].fillna("").astype(str).str.lower().str.startswith("not rescued")
        if not mask.any():
            return df, set()

        sub = df.loc[mask].copy()
        renamed_notes = notes_col != PointListCols.VALIDATION_NOTES
        if renamed_notes:
            sub = sub.rename(columns={notes_col: PointListCols.VALIDATION_NOTES})

        pl = PointListProcessor(
            self.config, ProcessingResult(), self._wb, self._flat_df, self._discovery_df
        )
        changed: Set[int] = set()
        if phase == "renames":
            self._info("  Applying pointList rules to rescuedPoints (names)…")
            for fn in (
                pl._correct_bbai_duplicate_points,
                pl._correct_known_point_dis_overrides,
                pl._correct_occupancy_active_points,
                pl._correct_rtu_space_temp_points,
                pl._flag_occupancy_detailed_duplicate,
                pl._flag_points_under_plant_equipment,
            ):
                sub, rows = fn(sub)
                changed |= rows
        else:
            self._info("  Applying pointList rules to rescuedPoints (checks / fullTagset)…")
            if self.config.enable_duplicate_detection:
                sub = pl._detect_duplicates(sub)
            if self.config.enable_fulltagset_column_correction:
                sub, rows = pl._correct_fulltagset_columns(sub)
                changed |= rows
            sub, rows = pl._tag_heat_exchanger_points(sub)
            changed |= rows
            sub, rows = pl._correct_multistate_bool_points(sub)
            changed |= rows

        if renamed_notes:
            sub = sub.rename(columns={PointListCols.VALIDATION_NOTES: notes_col})
        df = df.astype(object)
        for col in sub.columns:
            if col in df.columns:
                df.loc[sub.index, col] = sub[col].astype(object)
        return df, {int(i) for i in changed}

    def _is_known_point_name(self, seg: str, known: Set[str]) -> bool:
        """A BBAI name from the reference files, or a _READ / _FDBACK_* variant of one."""
        s = (seg or "").strip().upper()
        if not s:
            return True
        if s in known:
            return True
        base = self._POINT_VARIANT_SUFFIX_RE.sub("", s)
        return base != s and base in known

    def _check_pointlist_point_names(self, flat_lookup: Dict[str, str]) -> None:
        """
        Every pointList point whose dis point name is not a BBAI name in
        master_dictionary / flat_Name_Convention is either
          * corrected — when the type-aware lookup (_typed_point_name, the
            same one rescuedPoints uses) gives the BBAI name for this
            equipment type: dis renamed, dis cell light green, missing flat tags
            of the new name added, noted; or
          * flagged  — 'CORRECT POINT NAME' note, dis cell orange.
        Names made by the tool's own rules (_READ / _FDBACK_* variants of a
        BBAI name, e.g. ROOM_TEMP_READ) count as valid. Never renames onto a
        dis that already exists (flagged instead).
        """
        known = self._known_bbai_point_names()
        sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if not known or not sheet:
            return
        ws = self._wb[sheet]
        headers = [TagBuilder.safe_str(c.value) for c in ws[1]]
        lower = {h.lower(): i + 1 for i, h in enumerate(headers) if h}
        dis_c = next((lower[a.lower()] for a in PointListCols.DIS_ALTS if a.lower() in lower), None)
        addr_c = next((lower[a.lower()] for a in PointListCols.ADDRESS_TYPE_ALTS if a.lower() in lower), None)
        fts_c = next((lower[a.lower()] for a in PointListCols.FULL_TAG_SET_ALTS if a.lower() in lower), None)
        if not dis_c:
            return
        notes_c = lower.get(PointListCols.VALIDATION_NOTES.lower())
        if not notes_c:
            notes_c = ws.max_column + 1
            ws.cell(row=1, column=notes_c, value=PointListCols.VALIDATION_NOTES)

        existing_dis = {
            TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value)
            for r in range(2, ws.max_row + 1)
        }
        renamed = flagged = 0
        for r in range(2, ws.max_row + 1):
            dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_c).value)
            parts = dis.split("-")
            start = 1 if parts and parts[0].strip().isdigit() else 0
            if len(parts) < start + 3:
                continue
            equip, seg = parts[start].strip(), parts[start + 1].strip()
            addr = TagBuilder.safe_str(ws.cell(row=r, column=addr_c).value) if addr_c else ""
            note_cell = ws.cell(row=r, column=notes_c)
            # A known point naming rule (e.g. 'Compressor 1A Status' ->
            # COMP_1A_STS) wins over the master/flat lookup below.
            rule_name = TagBuilder.match_known_point_name_override(addr) if addr else ""
            if rule_name:
                if seg != rule_name:
                    rule_dis = "-".join(parts[: start + 1] + [rule_name] + parts[start + 2:])
                    if rule_dis not in existing_dis:
                        ws.cell(row=r, column=dis_c, value=rule_dis)
                        highlight_cell(ws, r, dis_c, CHANGED_FILL)
                        existing_dis.add(rule_dis)
                        note_cell.value = TagBuilder.append_note(
                            TagBuilder.safe_str(note_cell.value),
                            f"point name set by naming rule '{rule_name}' for '{addr}' (was '{dis}')",
                        )
                        renamed += 1
                continue
            if self._is_known_point_name(seg, known):
                continue
            new_name, how, _ = self._typed_point_name(equip, [addr, seg], current="")
            new_dis = "-".join(parts[: start + 1] + [new_name] + parts[start + 2:]) if new_name else ""
            if new_name and new_name != seg and new_dis not in existing_dis:
                ws.cell(row=r, column=dis_c, value=new_dis)
                highlight_cell(ws, r, dis_c, CHANGED_FILL)
                existing_dis.add(new_dis)
                note = f"point name corrected to BBAI standard '{new_name}' (was '{dis}')"
                if how:
                    note += f" — {how}"
                if fts_c:
                    new_tags = self._asset_scoped_tags(flat_lookup, new_dis)
                    if new_tags:
                        cur = TagBuilder.safe_str(ws.cell(row=r, column=fts_c).value)
                        merged, changed = TagBuilder.merge_preserving_existing(
                            TagBuilder.split_tags(cur), TagBuilder.split_tags(new_tags)
                        )
                        if changed:
                            ws.cell(row=r, column=fts_c, value=",".join(TagBuilder.dedupe_tags(merged)))
                            note += "; missing flat_Name_Convention tags of the new name added"
                note_cell.value = TagBuilder.append_note(TagBuilder.safe_str(note_cell.value), note)
                renamed += 1
                continue
            reason = (
                f"BBAI name '{new_name}' would duplicate an existing dis" if new_name and new_name != seg
                else "not a BBAI point name in master_dictionary / flat_Name_Convention for this equipment type"
            )
            note_cell.value = TagBuilder.append_note(
                TagBuilder.safe_str(note_cell.value),
                f"{_NAME_FLAG}: '{seg}' — {reason}; replace it with the BBAI standard name",
            )
            highlight_cell(ws, r, dis_c, ORANGE_FILL)
            flagged += 1
        if renamed or flagged:
            self._info(
                f"  pointList point names: {renamed} corrected to the BBAI standard name, "
                f"{flagged} flagged '{_NAME_FLAG}' (orange)."
            )
            self.result.add_warning(
                f"pointList: {renamed} point name(s) corrected to BBAI standard (light-green dis), "
                f"{flagged} non-standard point name(s) flagged '{_NAME_FLAG}' (orange dis)."
            )

    @staticmethod
    def _dis_point_segment(dis: str) -> str:
        """Point part of a dis like '100-FCU_07_37-ROOM_TEMP-AI-F' (-> 'ROOM_TEMP')."""
        parts = [p for p in (dis or "").split("-")]
        if len(parts) < 3:
            return ""
        start = 1 if parts[0].strip().isdigit() else 0
        # <prefix>-<equip>-<point>-<objectType>[-<unit>]
        return parts[start + 1].strip() if len(parts) > start + 2 else ""

    def _known_bbai_point_names(self) -> Set[str]:
        """
        Upper-cased BBAI point names defined in the reference files:
        master_dictionary mapped names / primary keys and flat_Name_Convention
        bbPointName / primaryKey (last '-' segment). Empty when neither file
        is loaded, so nothing is flagged without a reference.
        """
        cached = getattr(self, "_known_bbai_names_cache", None)
        if cached is not None:
            return cached
        names: Set[str] = set()

        def _add(val: str) -> None:
            val = TagBuilder.safe_str(val)
            if val:
                names.add(val.split("-")[-1].strip().upper())
                names.add(val.strip().upper())

        for df in getattr(self, "_master_dfs", None) or []:
            for col in ("mapped_name", "mappedName", "Primary Key", "primaryKey", "primary_key",
                        "bbaiPointName", "bbai_point_name"):
                if col in df.columns:
                    for v in df[col].tolist():
                        _add(v)
        flat_df = getattr(self, "_flat_df", None)
        if flat_df is not None and not flat_df.empty:
            for col in ("bbPointName", "primaryKey"):
                if col in flat_df.columns:
                    for v in flat_df[col].tolist():
                        _add(v)
        names.discard("")
        self._known_bbai_names_cache = names
        return names

    def _write_rescued_sheet(
        self,
        ws: Worksheet,
        df: pd.DataFrame,
        modified_fts_rows: Optional[Set[int]] = None,
    ) -> None:
        """
        Write rescued-points DataFrame with highlights:
          • Not-rescued rows    → red row background
          • fullTagset cells that were auto-filled / updated → light green (overrides row colour)
        """
        modified_fts_rows = modified_fts_rows or set()

        if df.empty:
            ws.append(["No rescued points found"])
            return

        headers = list(df.columns)
        ws.append(headers)

        # Locate column worksheet indices (1-based) for special cell formatting
        fts_col_name     = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS)
        fts_ws_idx       = (headers.index(fts_col_name) + 1) if fts_col_name else None
        dis_col_name     = self._find_col(df, PointListCols.DIS_ALTS)
        dis_ws_idx       = (headers.index(dis_col_name) + 1) if dis_col_name else None
        equipid_col_name = self._find_col(df, ["equipId", "EquipId", "equip_id"])
        equipid_ws_idx   = (headers.index(equipid_col_name) + 1) if equipid_col_name else None
        id_col_name      = self._find_col(df, ["id", "Id", "ID"])
        id_ws_idx        = (headers.index(id_col_name) + 1) if id_col_name else None
        curval_col_name  = self._find_col(df, PointListCols.CUR_VAL_ALTS)
        curval_ws_idx    = (headers.index(curval_col_name) + 1) if curval_col_name else None
        kind_col_name    = self._find_col(df, PointListCols.KIND_ALTS)

        status_col = self._corrected_col
        known_names = self._known_bbai_point_names()
        for i, (df_idx, row) in enumerate(df.iterrows(), start=2):
            # Safety net: any rescued point whose dis point segment is not a
            # BBAI name in master_dictionary / flat_Name_Convention gets the
            # CORRECT POINT NAME flag (orange dis), whatever path named it.
            if known_names and dis_col_name and status_col in df.columns:
                cur_status = TagBuilder.safe_str(row.get(status_col, ""))
                seg = self._dis_point_segment(TagBuilder.safe_str(row.get(dis_col_name, "")))
                at_col_name = self._find_col(df, PointListCols.ADDRESS_TYPE_ALTS)
                rule_name = TagBuilder.match_known_point_name_override(
                    TagBuilder.safe_str(row.get(at_col_name, "")) if at_col_name else ""
                )
                if (
                    seg
                    and seg != rule_name
                    and not self._is_known_point_name(seg, known_names)
                    and _NAME_FLAG.lower() not in cur_status.lower()
                    and "not rescued" not in cur_status.lower()
                ):
                    row = row.copy()
                    row[status_col] = TagBuilder.append_note(
                        cur_status,
                        f"{_NAME_FLAG}: '{seg}' is not a BBAI point name in "
                        "master_dictionary / flat_Name_Convention — replace it with the BBAI standard name",
                    )
                    df.at[df_idx, status_col] = row[status_col]
            row_vals = []
            for col in headers:
                val = row[col]
                if val is None or val == "":
                    row_vals.append("")
                elif col in (equipid_col_name, id_col_name):
                    sval = TagBuilder.safe_str(val)
                    if sval:
                        try:
                            fval = float(sval)
                            row_vals.append(int(fval) if fval.is_integer() else fval)
                        except (ValueError, TypeError):
                            row_vals.append(sval)
                    else:
                        row_vals.append("")
                else:
                    row_vals.append(str(val))
            ws.append(row_vals)

            if equipid_ws_idx:
                ws.cell(row=i, column=equipid_ws_idx).number_format = '0'
            if id_ws_idx:
                ws.cell(row=i, column=id_ws_idx).number_format = '0'

            # ── kind:number points keep curVal as a real number ───────────
            if curval_ws_idx and kind_col_name:
                kind_val = TagBuilder.safe_str(row.get(kind_col_name, "")).strip().lower()
                if kind_val == "number":
                    cv_cell = ws.cell(row=i, column=curval_ws_idx)
                    if cv_cell.value not in (None, ""):
                        num_v, num_fmt = to_numeric_value(cv_cell.value)
                        if num_v is not None and not isinstance(num_v, str):
                            cv_cell.value = num_v
                            cv_cell.number_format = num_fmt or "0"

            status = str(row.get(status_col, "")).lower()
            if "not rescued" in status:
                highlight_row(ws, i, RED_FILL)
            elif "candidate for deletion" in status:
                highlight_row(ws, i, ORANGE_FILL)
            # Same colours as pointList for the shared pointList rules
            elif "duplicate point" in status:
                highlight_row(ws, i, DUPLICATE_FILL)
            elif "plants should have no points" in status:
                highlight_row(ws, i, ACTION_FILL)
            if "writable set to" in status and status_col in headers:
                highlight_cell(ws, i, headers.index(status_col) + 1, CHANGED_FILL)

            # Light green on any fullTagset cell that was auto-filled / tag-enforced
            if int(df_idx) in modified_fts_rows and fts_ws_idx:
                highlight_cell(ws, i, fts_ws_idx, CHANGED_FILL)

            # Pink (verify) on dis cell if point name not found in flat_Name_Convention primaryKey
            if "point name not found in flat_name_convention primarykey" in status and dis_ws_idx:
                highlight_cell(ws, i, dis_ws_idx, VERIFY_FILL)

            # Orange on dis cell when a raw (non-BBAI) name was kept — correct it
            if _NAME_FLAG.lower() in status and dis_ws_idx:
                highlight_cell(ws, i, dis_ws_idx, ORANGE_FILL)

        # ── Ensure numeric columns (writable, pointAddress, cov, etc.) have
        #    proper number types/format, same as PointList ───────────────────
        format_sheet_numeric_columns(ws)

        apply_standard_sheet_formatting(ws)

    # ─────────────────────────────────────────────────────────────────────────
    # Utilities
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _parse_cell_dict(raw: str) -> Dict[str, str]:
        """
        Parse a cell value that is a Python dict literal, e.g.::

            {'tisDisplayName': 'Config: Unit Type Trane', 'targetKey': 'UnitTypeTrane'}

        Uses ``ast.literal_eval`` for safety.  Returns an empty dict on
        any parse failure.
        """
        try:
            result = ast.literal_eval(raw.strip())
            if isinstance(result, dict):
                return {str(k): str(v) for k, v in result.items()}
        except (ValueError, SyntaxError, TypeError):
            pass
        return {}

    @staticmethod
    def _extract_tis_from_id(point_id: str) -> str:
        """
        Extract a TIS display name from a composite point identifier.

        The value in ``point_identifiers`` column is often already the plain
        display name (e.g. ``'Config: Unit Type Trane'``).  In that case we
        return the whole string unchanged.

        Only split on path separators ('/', '\\', '|') that indicate a
        compound key.  Colons are NOT treated as separators because they are
        part of display names like ``'Config: Unit Type Trane'``.
        """
        # If no path separator is present, the whole value is the display name
        for sep in ("/", "\\", "|"):
            if sep in point_id:
                parts = point_id.split(sep)
                if len(parts) >= 2:
                    return parts[-1].strip()
        # No path separator — return the full value as-is
        return point_id.strip()
