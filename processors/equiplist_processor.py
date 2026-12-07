"""
equiplist_processor.py — Finds equipment present in the Discovery CSV but
missing from EquipList, and writes them to a new ``rescuedEquip`` sheet.

Also optionally generates / updates ``fullTagSet`` for equipment rows using
the Equipment Master sheet of flat_Name_Convention.xlsx, applying openpyxl
rich-text formatting to highlight bracket terms such as ``[cooling]`` in gold.
"""
from __future__ import annotations

import logging
import re
from typing import Any, Dict, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.worksheet.worksheet import Worksheet

from config import DiscoveryCols, EquipListCols, FlatNameConvention, PointListCols, SheetNames
from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.base_processor import BaseProcessor
from utils.excel_formatter import (
    ACTION_FILL,
    ADDED_FILL,
    CHANGED_FILL,
    VERIFY_FILL,
    GREEN_FILL,
    LIGHT_GREEN_FILL,
    ORANGE_FILL,
    RED_FILL,
    YELLOW_FILL,
    solid_fill,
    apply_standard_sheet_formatting,
    build_bracket_rich_text,
    highlight_cell,
    highlight_row,
)
from utils.heating_cooling_tags import HeatingCoolingTagger
from utils.point_group_planner import (
    ACTION_ATTACH,
    ACTION_CREATE,
    PointGroupPlanner,
)
from utils.new_equip_namer import NewEquipNamer, get_equip_abbreviations, get_existing_equip_dis_set
from utils.tag_builder import TagBuilder


class EquipListProcessor(BaseProcessor):
    """
    Compares EquipList against Discovery CSV, rescues missing equipment, and
    (optionally) enriches equipment fullTagSet with rich-text bracket highlighting.
    """

    # Discovery 'equipmentType' values that are containers of loose points
    # (normalized: lowercase alphanumerics), never real equipment.
    _POINT_GROUP_TYPES: Set[str] = {
        "points", "binarypoints", "multistatepoints", "analogpoints",
        "binaryvalues", "multistatevalues", "analogvalues",
    }

    # ReviewNotes marker for an equipment kept under its raw Discovery name.
    _EQUIP_NAME_FLAG = "CORRECT EQUIPMENT NAME"

    def __init__(
        self,
        config: ProcessingConfig,
        result: ProcessingResult,
        wb: Workbook,
        discovery_df: pd.DataFrame,
        equip_master_df: pd.DataFrame,
        new_equip_namer: Optional[NewEquipNamer] = None,
        extra_covered_equipment_ids: Optional[Set[str]] = None,
        point_group_plan: Optional[PointGroupPlanner] = None,
    ) -> None:
        super().__init__(config, result)
        # Decisions for Discovery point-group objects, shared with
        # UnmappedProcessor (see utils.point_group_planner).
        self._point_group_plan = point_group_plan or PointGroupPlanner()
        self._wb              = wb
        self._discovery_df    = discovery_df
        self._equip_master_df = equip_master_df
        # Shared with UnmappedProcessor (via processing_service.py) so both
        # rescuedEquip and rescuedPoints agree on the same name for the same
        # newly-discovered equipment. Falls back to a private instance when
        # run standalone, e.g. in tests.
        self._new_equip_namer = new_equip_namer
        # Equipment confirmed already-mapped via unmappedPointsList's
        # 'mapped_equipment_id' column (UnmappedProcessor.extra_covered_equipment_ids)
        # — merged into the controllerId-based covered check below so it's
        # never re-added to rescuedEquip as "missing".
        self._extra_covered_equipment_ids: Set[str] = extra_covered_equipment_ids or set()

    # ─────────────────────────────────────────────────────────────────────────
    # Public entry point
    # ─────────────────────────────────────────────────────────────────────────

    def process(self) -> bool:
        self._info(f"Processing EquipList → '{SheetNames.RESCUED_EQUIP}'")

        equip_sheet = self._find_sheet(self._wb, SheetNames.EQUIP_LIST)
        if not equip_sheet:
            self._warn(
                f"Sheet '{SheetNames.EQUIP_LIST}' not found — skipping equip rescue. "
                f"Available: {self._wb.sheetnames}"
            )
            return True

        equip_ws: Worksheet = self._wb[equip_sheet]
        equip_df = self._ws_to_df(equip_ws)

        # ── Always add a 'controllerId' column to EquipList (traceability
        #    back to the Discovery equipmentId), sourced from PointList's
        #    controllerId/equipId join ─────────────────────────────────────
        ctrl_filled = self._add_controller_id_column(equip_ws, equip_df)
        if ctrl_filled:
            self._info(f"  Added 'controllerId' to EquipList — filled {ctrl_filled} row(s).")
            # Refresh equip_df to include newly added controllerId
            equip_df = self._ws_to_df(equip_ws)

        # ── Reverse check: EquipList / PointList rows whose equipment or
        #    point is no longer in the Discovery CSV — flag only ─────────
        if self._flag_rows_missing_from_discovery(equip_ws):
            equip_df = self._ws_to_df(equip_ws)

        # ── Waterside Mapping Guidelines 'Dummy Systems': add any missing
        #    Plant/Loop rows FIRST, so every later step (rescued-equipment
        #    id numbering, naming, plant/loop ref resolution) sees them ────
        if self.config.enable_waterside_dummies:
            dummies_added = self._add_waterside_dummy_systems(equip_ws)
            if dummies_added:
                self._info(
                    f"  Added {dummies_added} dummy waterside Plant/Loop system row(s) to EquipList "
                    "(Waterside Mapping Guidelines)."
                )
                equip_df = self._ws_to_df(equip_ws)

        # ── Flag EXISTING EquipList rows whose own sequence number no
        #    longer matches Discovery CSV's raw equipmentName numbering for
        #    the same controller — review-only, never auto-rewritten ──────
        self._flag_equip_number_mismatches(equip_ws, equip_df)

        # ── Flag plant-ref tags (hotWaterPlantRef/chilledWaterPlantRef/...)
        #    pointing at an equipment of the WRONG plant category (e.g. a
        #    chilledWaterPlantRef pointing at a Boiler) — review-only ──────
        self._flag_plant_ref_type_mismatches(equip_ws, equip_df)

        # ── 'Rescue missing equipment' option — gates the Discovery-vs-EquipList
        #    comparison and the rescuedEquip sheet only (dedupe/fullTagSet below
        #    still run unconditionally since they fix the existing EquipList) ──
        if not self.config.enable_equip_rescue:
            self._info("  Equipment rescue disabled by user — skipping missing-equipment detection.")
            self.result.rescued_equips = 0
        else:
            # ── Find existing equip names ───────────────────────────────────────
            existing_equips: Set[str] = self._get_equip_name_set(equip_df)
            self._info(f"  Existing EquipList entries: {len(existing_equips)}")

            # ── Find equipment already linked to an EquipList row ───────────────
            # EquipList's 'dis' is a standardized name (e.g. 'AHU_01') that rarely
            # matches Discovery CSV's raw 'equipmentName' (e.g. 'FCU-01 ServerRoom')
            # for the same physical asset, so a name-only comparison would
            # re-rescue equipment that's already present. PointList retains the
            # original Discovery equipmentId in 'controllerId' alongside the
            # EquipList row it was resolved to in 'equipId', so that join gives
            # the authoritative "already listed" check.
            covered_equipment_ids: Set[str] = self._get_covered_equipment_ids(equip_df)
            if self._extra_covered_equipment_ids:
                covered_equipment_ids |= self._extra_covered_equipment_ids
                self._info(
                    f"  Equipment already linked via PointList: "
                    f"{len(covered_equipment_ids) - len(self._extra_covered_equipment_ids)}  |  "
                    f"via unmappedPointsList 'mapped_equipment_id': {len(self._extra_covered_equipment_ids)}"
                )
            else:
                self._info(f"  Equipment already linked via PointList: {len(covered_equipment_ids)}")

            # ── Identify Discovery equips missing from EquipList ────────────────
            disc_equip_col = self._find_col(self._discovery_df, DiscoveryCols.EQUIP_ALTS)

            if not disc_equip_col:
                self._warn(
                    f"Discovery CSV has no recognisable equipment column \u2014 "
                    f"skipping equip rescue. "
                    f"Tried: {DiscoveryCols.EQUIP_ALTS}. "
                    f"Actual CSV columns: {list(self._discovery_df.columns)}"
                )
                return True

            disc_equip_id_col = self._find_col(
                self._discovery_df, [DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id"]
            )
            disc_type_col = self._find_col(
                self._discovery_df, [DiscoveryCols.EQUIP_TYPE, "EquipmentType", "equipment_type"]
            )

            # Get exact header list from equip_ws to guarantee 100% column parity
            equip_headers = [
                str(c.value)
                for c in next(equip_ws.iter_rows(min_row=1, max_row=1))
                if c.value is not None
            ]

            # 'siteRef' is a single site-wide constant across EquipList, with fallback to PointList
            site_ref_const = self._get_constant_equip_value(equip_df, "siteRef")
            if not site_ref_const:
                site_ref_const = self._get_site_ref_from_pointlist()
            site_ref_const = TagBuilder.format_ref_literal(site_ref_const)

            # Precalculate constants for all columns in equipList
            equip_constants: Dict[str, str] = {}
            for col in equip_headers:
                if col.lower() not in ("id", "dis", "reviewnotes", "controllerid", "fulltagset"):
                    c_val = self._get_constant_equip_value(equip_df, col)
                    if c_val:
                        equip_constants[col] = c_val

            # Target columns for rescuedEquip: all equipList headers + ReviewNotes
            rescued_cols = list(equip_headers)
            corr_col_name = EquipListCols.REVIEW_NOTES
            if corr_col_name not in rescued_cols and corr_col_name.lower() not in [c.lower() for c in rescued_cols]:
                rescued_cols.append(corr_col_name)
            else:
                corr_col_name = next(c for c in rescued_cols if c.lower() == corr_col_name.lower())

            # ── Clean canonical naming for newly-rescued equipment, via
            #    Equipment Master's 'BB Equip Abbreviation' (e.g. 'VAV_03')
            #    instead of the raw Discovery equipmentName sentence ────────
            namer = self._get_namer()
            namer.register_existing_dis(existing_equips)

            missing_rows: List[Dict[str, Any]] = []
            seen_missing: Set[str]             = set()
            inference_notes: Dict[int, str]    = {}
            skipped_point_groups: List[str]    = []
            point_group_ids: Dict[str, str]    = {}   # Discovery equipmentId -> 'name (type)'
            pg_targets: Dict[str, Any]         = {}   # point-group equipmentId -> decision (attach / merged)
            created_from_point_groups: List[str] = []
            singleton_redirect: Dict[str, str] = {}   # Discovery equipmentId -> existing EquipList id
            merged_into_existing: List[str]    = []
            # existing EquipList id -> [(Discovery equipmentId, name)] merged into it
            merged_duplicate_objects: Dict[str, List[Tuple[str, str]]] = {}
            controller_view_objects: Dict[str, List[Tuple[str, str]]] = {}
            # controller views of equipment rescued this run: view id -> (target id, name, detail)
            pending_views: Dict[str, Tuple[str, str, str]] = {}
            existing_singleton_loops: Dict[str, str] = {}
            _dis_c = self._find_col(equip_df, EquipListCols.EQUIP_ALTS)
            _id_c = self._find_col(equip_df, ["id", "Id", "ID"])
            if _dis_c and _id_c:
                for _, _r in equip_df.iterrows():
                    _d = TagBuilder.safe_str(_r.get(_dis_c, "")).strip().lower()
                    if _d in ("hot_w", "chilled_w", "cool_w"):
                        existing_singleton_loops.setdefault(_d, TagBuilder.normalize_id(_r.get(_id_c, "")))

            for _, row in self._discovery_df.iterrows():
                equip_name = TagBuilder.safe_str(row[disc_equip_col])
                if not equip_name:
                    continue
                equip_id_raw = (
                    TagBuilder.safe_str(row.get(disc_equip_id_col, ""))
                    if disc_equip_id_col else ""
                )
                equip_id = equip_id_raw.lower()
                dedup_key = equip_id or equip_name.lower()
                if dedup_key in seen_missing:
                    continue
                already_present = (
                    (equip_id and equip_id in covered_equipment_ids)
                    or equip_name.lower() in existing_equips
                )
                if already_present:
                    continue
                seen_missing.add(dedup_key)
                equip_type = TagBuilder.safe_str(row.get(disc_type_col, "")) if disc_type_col else ""
                # Discovery point-group containers (e.g. type 'BinaryPoints'
                # holding 'HWP New Wing Status UC400') are loose points. The
                # shared point-group plan decides per object: CREATE (a device
                # missing from the site — the primary object becomes the
                # equipment row, other objects of the same device are merged
                # into it), ATTACH (a point of an existing unit) or orphan.
                pg_created_note = ""
                pg_kind = ""
                raw_disc_type = equip_type
                if TagBuilder._normalize_for_match(equip_type) in self._POINT_GROUP_TYPES:
                    dec = self._point_group_plan.get(equip_id)
                    if dec is not None and dec.action == ACTION_CREATE and dec.primary:
                        pg_kind = dec.kind
                        pg_created_note = (
                            "created from Discovery point-group object(s) "
                            + ", ".join(repr(m) for m in dec.members)
                            + f" ({equip_type}) — {dec.reason}"
                        )
                        if not dec.code:
                            pg_created_note = (
                                f"{self._EQUIP_NAME_FLAG}: no BBAI equipment code — Discovery name "
                                f"'{equip_name}' kept as it is, rename it; " + pg_created_note
                            )
                        # Generic point-group object, not a BBAI equipment:
                        # keep Discovery's own type (only lighting is labelled).
                        if dec.kind == "lighting":
                            equip_type = "Lighting"
                    elif dec is not None and dec.action in (ACTION_CREATE, ACTION_ATTACH):
                        pg_targets[equip_id] = dec
                        continue
                    else:
                        skipped_point_groups.append(f"{equip_name} ({equip_type})")
                        if equip_id:
                            point_group_ids[equip_id] = f"{equip_name} ({equip_type})"
                        continue
                # Second Discovery object of a fan already in EquipList (linked
                # up front by the shared namer): its points go to that row.
                # Re-exported object / controller view of an existing row
                # (linked up front by the shared namer): its points go there.
                view_of_new = self._new_equip_namer.view_alias(equip_id) if equip_id else None
                if view_of_new:
                    pending_views[equip_id] = view_of_new
                    continue
                replacement = self._new_equip_namer.replacement_for(equip_id) if equip_id else None
                if replacement:
                    singleton_redirect[equip_id] = replacement[0]
                    merged_into_existing.append(f"{equip_name} -> {replacement[1]} (id {replacement[0]})")
                    if any(e[0] == equip_id and e[3] for e in self._new_equip_namer.replaced_rows().get(replacement[0], [])):
                        controller_view_objects.setdefault(replacement[0], []).append((equip_id, equip_name))
                    continue
                fan_link = self._new_equip_namer.linked_duplicate(equip_id) if equip_id else None
                if fan_link:
                    singleton_redirect[equip_id] = fan_link[0]
                    merged_into_existing.append(f"{equip_name} -> {fan_link[1]} (id {fan_link[0]})")
                    merged_duplicate_objects.setdefault(fan_link[0], []).append((equip_id, equip_name))
                    continue
                resolved_name, name_note = self._new_equip_namer.resolve(
                    equip_id, raw_disc_type, equip_name
                )
                # Unnumbered singleton loop (HOT_W / CHILLED_W / COOL_W) that
                # EquipList ALREADY has — e.g. a Discovery 'CWS' object for the
                # same chilled water loop: never a second loop row; its points
                # are attached to the existing loop instead.
                existing_loop_id = existing_singleton_loops.get(resolved_name.strip().lower())
                if existing_loop_id and equip_id:
                    singleton_redirect[equip_id] = existing_loop_id
                    merged_into_existing.append(f"{equip_name} -> {resolved_name} (id {existing_loop_id})")
                    continue
                # A known resolved BB code can force a corrected asset_type/
                # equipment_type (e.g. 'UH' equipment resolving to 'AIR_HEAT'
                # should be labeled 'UnitHeater', not Discovery's raw type).
                code_prefix = re.match(r"^(.+?)_\d+$", resolved_name)
                forced_type = NewEquipNamer.asset_type_override_for_code(
                    code_prefix.group(1) if code_prefix else resolved_name
                )
                built_row = self._build_equip_row(
                    row, rescued_cols, resolved_name,
                    equip_type=forced_type or equip_type, site_ref=site_ref_const,
                    equip_constants=equip_constants,
                )
                forced_equipment_type = NewEquipNamer.equipment_type_override_for_code(
                    code_prefix.group(1) if code_prefix else resolved_name
                )
                if forced_equipment_type:
                    for _col in rescued_cols:
                        if _col.lower().replace(" ", "").replace("_", "") == "equipmenttype":
                            built_row[_col] = forced_equipment_type
                ctrl_col = self._find_col(pd.DataFrame(columns=rescued_cols), ["controllerId", "controller_id", "ControllerId"])
                if ctrl_col:
                    built_row[ctrl_col] = equip_id_raw
                built_row[corr_col_name] = name_note
                inferred = self._new_equip_namer.inferred_pump(equip_id)
                if inferred and inferred.code and inferred.note:
                    # Attached AFTER sorting below, so an inferred pump/bank
                    # still sorts with the cleanly-matched equipment.
                    inference_notes[id(built_row)] = inferred.note
                if pg_created_note:
                    if pg_kind == "lighting":
                        light_tags = self._equip_master_tags("LIGHTING")
                        fts_c = self._find_col(pd.DataFrame(columns=rescued_cols), [
                            "fullTagSet", "FullTagSet", "fullTagset", "Fulltagset", "full_tag_set",
                        ])
                        if light_tags and fts_c:
                            built_row[fts_c] = light_tags
                    # Same reason: sorts with the matched equipment, not the
                    # 'no BB code' group at the end.
                    built_row[corr_col_name] = ""
                    inference_notes[id(built_row)] = pg_created_note
                    created_from_point_groups.append(f"{resolved_name} <- {equip_name}")
                missing_rows.append(built_row)

            if merged_into_existing:
                self._info(
                    "  Not rescued — same equipment already in EquipList, points attached to it: "
                    + ", ".join(merged_into_existing)
                )
            if created_from_point_groups:
                self._info(
                    f"  Created {len(created_from_point_groups)} equipment from Discovery point-group "
                    f"object(s): {', '.join(created_from_point_groups)}"
                )
            if pg_targets:
                self._info(
                    f"  Attached {len(pg_targets)} Discovery point-group object(s) to equipment: "
                    + ", ".join(
                        f"{d.object_name} -> {self._point_group_plan.equip_name(d, self._new_equip_namer)}"
                        for d in pg_targets.values()
                    )
                )
            if skipped_point_groups:
                self._info(
                    f"  Skipped {len(skipped_point_groups)} Discovery point-group object(s) — "
                    f"points, not equipment: {', '.join(skipped_point_groups)}"
                )
            self.result.rescued_equips = len(missing_rows)
            self._info(f"  Rescued equipment: {self.result.rescued_equips}")

            # ── Project-specific: 'DL' and 'CWS' typed equipment resolving
            #    to the same singleton 'CHILLED_W' name are the SAME
            #    physical loop exposed as two Discovery objects — merge the
            #    CWS row(s) into the surviving DL row rather than writing a
            #    Haystack-invalid duplicate-named rescuedEquip entry ───────
            missing_rows, controller_redirect = self._merge_dl_cws_chilled_w_duplicates(
                missing_rows, rescued_cols
            )

            # ── Sort rescued equipment: same-type equipment grouped together
            #    in serial order (e.g. all VAV_01, VAV_02... then AHU_01...),
            #    with unmatched (with a 'ReviewNotes' note) at the very end ──
            dis_col = self._find_col(pd.DataFrame(columns=rescued_cols), EquipListCols.EQUIP_ALTS)

            def _equip_sort_key(row: Dict[str, Any]) -> Tuple[str, int, str]:
                dis_val = TagBuilder.safe_str(row.get(dis_col, "")) if dis_col else ""
                m = re.match(r"^(.+?)_(\d+)$", dis_val)
                if m:
                    return (m.group(1).lower(), int(m.group(2)), dis_val.lower())
                return (dis_val.lower(), 0, dis_val.lower())

            # 'VAS' (clustered-point grouping, not real standalone equipment)
            # is pinned to the very last row(s) of the unmatched group itself
            # — not just "somewhere unmatched" — since it's an even weaker
            # equipment candidate than LoadValve/PumpBank sub-components.
            _unmatched_note_type_re = re.compile(r"equipment type '(.+?)'", re.IGNORECASE)

            def _unmatched_sort_key(row: Dict[str, Any]) -> bool:
                note = TagBuilder.safe_str(row.get(corr_col_name, ""))
                m = _unmatched_note_type_re.search(note)
                etype = m.group(1).strip().lower() if m else ""
                return etype == "vas"

            matched_rows = [r for r in missing_rows if not r.get(corr_col_name)]
            unmatched_rows = [r for r in missing_rows if r.get(corr_col_name)]
            matched_rows.sort(key=_equip_sort_key)
            unmatched_rows.sort(key=_unmatched_sort_key)
            ordered_missing_rows = matched_rows + unmatched_rows
            # Equipment with no BBAI equipment code (raw Discovery name kept,
            # 'CORRECT EQUIPMENT NAME' / 'No BB Equip Abbreviation') always last,
            # so everything the user still has to rename sits together.
            def _no_bbai_code(r: Dict[str, Any]) -> bool:
                text = f"{r.get(corr_col_name, '')} {inference_notes.get(id(r), '')}"
                return self._EQUIP_NAME_FLAG in text or "No BB Equip Abbreviation" in text
            # BB-coded equipment: airside first, then waterside, then other
            # (meters, lighting, BBAI …); order within each group is kept.
            coded = [r for r in ordered_missing_rows if not _no_bbai_code(r)]
            coded.sort(key=lambda r: self._equip_side_rank(
                TagBuilder.safe_str(r.get(dis_col, "")) if dis_col else ""
            ))
            ordered_missing_rows = (
                coded
                + sorted(
                    (r for r in ordered_missing_rows if _no_bbai_code(r)),
                    key=lambda r: TagBuilder.safe_str(r.get(dis_col, "")).lower() if dis_col else "",
                )
            )
            for r in ordered_missing_rows:
                extra = inference_notes.get(id(r))
                if extra:
                    r[corr_col_name] = TagBuilder.append_note(r.get(corr_col_name, ""), extra)

            # ── Write rescuedEquip sheet ─────────────────────────────────────────
            if SheetNames.RESCUED_EQUIP in self._wb.sheetnames:
                del self._wb[SheetNames.RESCUED_EQUIP]

            ws_rescued: Worksheet = self._wb.create_sheet(SheetNames.RESCUED_EQUIP)
            rescued_df = (
                pd.DataFrame(ordered_missing_rows, columns=rescued_cols)
                if ordered_missing_rows
                else pd.DataFrame(columns=rescued_cols)
            )
            # 'id' must be a unique row identifier, like EquipList's own — not
            # Discovery CSV's incidental 'id' column (a per-point
            # property/address id, already excluded in _build_equip_row) — so
            # assign a fresh sequential range continuing from EquipList's max.
            id_col = self._find_col(rescued_df, ["id", "Id", "ID"])
            if not rescued_df.empty and id_col:
                next_id = self._get_next_id(equip_df)
                rescued_df[id_col] = range(next_id, next_id + len(rescued_df))
            # Controller views of equipment rescued this run -> that row.
            if pending_views and not rescued_df.empty and id_col:
                r_ctrl = self._find_col(rescued_df, ["controllerId", "controller_id", "ControllerId"])
                r_notes = self._find_col(rescued_df, [corr_col_name])
                for view_id, (target_id, view_name, detail) in pending_views.items():
                    hit = rescued_df.index[rescued_df[r_ctrl].astype(str).str.lower() == target_id] if r_ctrl else []
                    if len(hit) != 1:
                        continue
                    i = hit[0]
                    row_id = TagBuilder.normalize_id(rescued_df.at[i, id_col])
                    singleton_redirect[view_id] = row_id
                    controller_view_objects.setdefault(row_id, []).append((view_id, view_name))
                    merged_into_existing.append(f"{view_name} -> {rescued_df.at[i, dis_col]} (controller view)")
                    if r_notes:
                        rescued_df.at[i, r_notes] = TagBuilder.append_note(
                            TagBuilder.safe_str(rescued_df.at[i, r_notes]),
                            f"controller view '{view_name}' ({view_id}) attached here — its points repeat "
                            f"points of '{detail}'; not a separate equipment",
                        )
            self._write_rescued_equip_sheet(ws_rescued, rescued_df)

            # ── fullTagset for rescued equipment, from Equipment Master —
            #    same lookup-by-resolved-name logic used for EquipList itself.
            if (
                self.config.enable_equip_fulltagset
                and not self._equip_master_df.empty
                and not rescued_df.empty
            ):
                self._apply_equip_fulltagset(ws_rescued, rescued_df)
                apply_standard_sheet_formatting(ws_rescued)

            # ── Waterside Mapping Guidelines 'Loop' layer tags, scoped to
            #    rescuedEquip (cross-checked against EquipList's own plants) ──
            if not rescued_df.empty:
                loop_applied = self._apply_loop_tags(ws_rescued, self._ws_to_df(ws_rescued))
                if loop_applied:
                    self._info(f"  Applied water-loop Haystack tags to {loop_applied} rescued equipment row(s).")

            # ── Same plant-ref type-mismatch check, scoped to rescuedEquip
            #    (cross-checked against EquipList's own categories too) ─────
            #    Re-read from the worksheet, not the stale in-memory
            #    `rescued_df` — `_apply_equip_fulltagset` above wrote fresh
            #    fullTagSet values straight to the worksheet cells, not back
            #    into the DataFrame.
            if not rescued_df.empty:
                self._flag_plant_ref_type_mismatches(
                    ws_rescued, self._ws_to_df(ws_rescued), other_df=equip_df
                )

            # ── Own spaceList row + spaceRef for rescued equipment of the
            #    codes that carry one in this project (e.g. RET_FAN) ───────
            if not rescued_df.empty:
                spaces_added = self._add_space_refs_for_rescued(ws_rescued, site_ref_const)
                if spaces_added:
                    self._info(
                        f"  Added {spaces_added} spaceList row(s) and spaceRef tag(s) for rescued equipment."
                    )

            # ── Backfill rescuedPoints' 'equipId' for newly-rescued equipment ──
            # rescuedPoints was written earlier (UnmappedProcessor) before
            # these equipment ids existed, so its 'equipId' for genuinely-new
            # equipment was left blank — fill it in now via controllerId.
            if controller_redirect:
                redirected = self._redirect_points_controller_ids(controller_redirect, SheetNames.RESCUED_POINTS)
                redirected += self._redirect_points_controller_ids(controller_redirect, SheetNames.POINT_LIST)
                if redirected:
                    self._info(
                        f"  Redirected {redirected} PointList/rescuedPoints row(s) from a merged "
                        "CWS controllerId to the surviving DL equipment."
                    )
            orphaned = self._flag_point_group_points(point_group_ids)
            if orphaned:
                self._warn(
                    f"  {orphaned} rescued point(s) come from Discovery point-group objects (not equipment) — "
                    "left without equipId, colour-coded by category in rescuedPoints with site-specific "
                    "suggestions in ValidationNotes."
                )
            pg_linked = self._point_group_equip_ids(pg_targets, rescued_df, equip_df)
            singleton_redirect.update(pg_linked)
            backfilled = self._backfill_rescued_points_equip_id(rescued_df, singleton_redirect)
            self._report_blank_equip_ids()
            if backfilled:
                self._info(f"  Backfilled rescuedPoints 'equipId' for {backfilled} point row(s).")
            if merged_duplicate_objects or controller_view_objects:
                if merged_duplicate_objects:
                    self._note_merged_duplicate_objects(equip_ws, merged_duplicate_objects)
                second_objects: Dict[str, List[Tuple[str, str]]] = {}
                for src in (merged_duplicate_objects, controller_view_objects):
                    for row_id, objs in src.items():
                        second_objects.setdefault(row_id, []).extend(objs)
                dup_points = self._flag_merged_duplicate_points(second_objects)
                if dup_points:
                    self._warn(
                        f"  {dup_points} rescued point(s) from a second Discovery object / controller view have "
                        "the same 'dis' as a point already on that equipment — flagged 'candidate for deletion' (orange)."
                    )
                equip_df = self._ws_to_df(equip_ws)

        # ── Optionally enrich EquipList fullTagSet ─────────────────────────────
        if self.config.enable_equip_fulltagset and not self._equip_master_df.empty:
            self._apply_equip_fulltagset(equip_ws, equip_df)
            equip_df = self._ws_to_df(equip_ws)

        # ── Waterside Mapping Guidelines 'Loop' layer tags (general water-loop
        #    tags, Primary/Secondary/Tertiary level, Plant Ref) ───────────────
        loop_applied = self._apply_loop_tags(equip_ws, equip_df)
        if loop_applied:
            self._info(f"  Applied water-loop Haystack tags to {loop_applied} equipment row(s) (Waterside Mapping Guidelines).")
            equip_df = self._ws_to_df(equip_ws)

        # ── Always de-duplicate EquipList fullTagSet tags (Haystack rejects
        #    equipment records with duplicate tags — including pre-existing
        #    duplicates already present in the source workbook) ────────────────
        deduped_count = self._dedupe_equip_fulltagset(equip_ws, equip_df)
        if deduped_count:
            self._info(f"  Removed duplicate tag(s) / standardized Ref tag(s) from {deduped_count} equipment row(s).")

        # ── Heating / cooling tags (dxCool, hotWaterReheat, elecHeat, coolOnly...)
        #    from each unit's own points + site context. Runs BEFORE the coil
        #    ref step below so chilledWaterCool/hotWaterHeat get their coil refs ──
        if self.config.enable_heating_cooling_tags:
            HeatingCoolingTagger(
                self._wb, self._discovery_df, self._equip_master_df, log=self._info
            ).run()

        # ── BBAI standard loop / coil refs on EVERY pump and water-fed airside
        #    unit — including rows whose fullTagSet was already filled in the
        #    source workbook and so never carried a bare ref tag to resolve ──
        ref_fixed = self._ensure_waterside_loop_refs()
        if ref_fixed:
            self._info(f"  Added/corrected loop & coil Ref tags on {ref_fixed} equipment row(s) (BBAI standard).")
            equip_df = self._ws_to_df(equip_ws)

        # ── Non-waterside equipment: add the marker tags Equipment Master
        #    lists as essential for its BB code (waterside rules untouched) ──
        em_fixed = self._verify_equipment_master_tags()
        if em_fixed:
            self._info(
                f"  Added missing Equipment Master essential tags to {em_fixed} non-waterside "
                "equipment row(s) (light-green fullTagset, see ReviewNotes)."
            )
            equip_df = self._ws_to_df(equip_ws)

        # ── Water loops / plants: asset_type & equipment_type per
        #    flat_Name_Convention 'assetType' (HHWS / CHWS / CDWS / CNWS) ─────
        wt_fixed = self._standardize_water_system_types()
        if wt_fixed:
            self._info(
                f"  Set water-system type (HHWS/CHWS/CDWS/CNWS, per flat_Name_Convention assetType) "
                f"on {wt_fixed} loop / plant row(s)."
            )
            equip_df = self._ws_to_df(equip_ws)

        # ── Standardize siteRef column in EquipList per Haystack standard ─────
        site_col = self._find_col(equip_df, ["siteRef", "SiteRef", "site_ref", "Site Ref"])
        if site_col:
            equip_ws_headers = [c.value for c in next(equip_ws.iter_rows(min_row=1, max_row=1))]
            if site_col in equip_ws_headers:
                site_ws_idx = equip_ws_headers.index(site_col) + 1
                for pos, (_, row) in enumerate(equip_df.iterrows()):
                    val = TagBuilder.safe_str(row.get(site_col, ""))
                    if val:
                        std_val = TagBuilder.format_ref_literal(val)
                        if std_val != val:
                            equip_ws.cell(row=pos + 2, column=site_ws_idx).value = std_val

        if self.config.enable_equip_fulltagset and not self._equip_master_df.empty:
            apply_standard_sheet_formatting(equip_ws)

        # ── Waterside Mapping Guidelines compliance pass — flags any
        #    deviation found on EquipList AND rescuedEquip, after all other
        #    enrichment above has had a chance to resolve tags normally.
        #    Re-reads worksheets fresh since several steps above write
        #    straight to cells without updating the in-memory DataFrames. ──
        pump_tagged = self._add_waterside_pump_tag(equip_ws, self._ws_to_df(equip_ws))
        rescued_sheet_p = self._find_sheet(self._wb, SheetNames.RESCUED_EQUIP)
        if rescued_sheet_p:
            ws_rp = self._wb[rescued_sheet_p]
            pump_tagged += self._add_waterside_pump_tag(ws_rp, self._ws_to_df(ws_rp))
        if pump_tagged:
            self._info(f"  Waterside Mapping Guidelines: added 'pump' tag to {pump_tagged} water pump row(s).")

        points_by_equip = self._count_points_by_equip_id()
        equip_df_final = self._ws_to_df(equip_ws)
        plant_points_flagged = self._flag_plant_points_on_equip_sheet(equip_ws, equip_df_final, points_by_equip)
        tag_variations_flagged = self._flag_waterside_required_tags(equip_ws, equip_df_final)
        rescued_sheet = self._find_sheet(self._wb, SheetNames.RESCUED_EQUIP)
        if rescued_sheet:
            ws_rescued_final = self._wb[rescued_sheet]
            rescued_df_final = self._ws_to_df(ws_rescued_final)
            if not rescued_df_final.empty:
                plant_points_flagged += self._flag_plant_points_on_equip_sheet(
                    ws_rescued_final, rescued_df_final, points_by_equip
                )
                tag_variations_flagged += self._flag_waterside_required_tags(ws_rescued_final, rescued_df_final)
        if plant_points_flagged:
            self._info(
                f"  Waterside Mapping Guidelines: flagged {plant_points_flagged} Plant-level "
                "equipment row(s) with points mapped to them."
            )
        if tag_variations_flagged:
            self._info(
                f"  Waterside Mapping Guidelines: flagged {tag_variations_flagged} equipment "
                "row(s) missing a required Plant/Loop tag."
            )

        return True

    # ─────────────────────────────────────────────────────────────────────────
    # Equipment fullTagSet generation with rich-text bracket highlighting
    # ─────────────────────────────────────────────────────────────────────────

    def _apply_equip_fulltagset(
        self, ws: Worksheet, df: pd.DataFrame
    ) -> None:
        """
        For each equipment row whose fullTagSet is empty, look up the tag
        string from the Equipment Master reference sheet. Falls back to a
        hardcoded project-standard tag set (see
        ``TagBuilder.standard_tags_for_known_equip_code``) for known BB
        codes with no Equipment Master entry at all (e.g. 'ELEC_METER'),
        flagged in ReviewNotes either way.
        Terms inside [...] brackets are highlighted gold via openpyxl rich text.
        """
        fts_col   = self._find_col(df, ["fullTagSet", "FullTagSet", "full_tag_set", "fullTagset", "FullTagset", "tags", "Tags", "Full_Tag_Set"])
        tags_col  = FlatNameConvention.EQUIP_TAGS_COL
        equip_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
        id_col    = self._find_col(df, ["id", "Id", "ID"])

        if not fts_col:
            return

        # Build {equip_type.lower(): raw_tag_string} lookup from Equipment
        # Master — tolerated being empty/missing, since the known-code
        # standard-tag fallback below can still apply without it.
        equip_tags_lookup: Dict[str, str] = {}
        if tags_col in self._equip_master_df.columns:
            type_col = self._find_col(self._equip_master_df, FlatNameConvention.EQUIP_TYPE_ALTS)
            for _, row in self._equip_master_df.iterrows():
                etype = TagBuilder.safe_str(row[type_col]) if type_col else ""
                tags  = TagBuilder.safe_str(row.get(tags_col, ""))
                if etype and tags:
                    equip_tags_lookup[etype.lower()] = tags
            if not equip_tags_lookup:
                self._warn("Equipment Master lookup is empty.")
        else:
            self._warn(
                f"Column '{tags_col}' not found in Equipment Master — lookup "
                "skipped (known-code standard-tag fallback still applied)."
            )

        # Find the worksheet column index for fullTagSet (1-based)
        ws_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        try:
            fts_ws_idx = ws_headers.index(fts_col) + 1
        except ValueError:
            return

        corr_idx: Optional[int] = None

        # Computed once (they scan both equipment sheets), not per row.
        plants = self._find_project_plants(df)
        loops = self._find_project_loops(df)
        loop_levels = self._find_loop_levels(df)

        for pos, (_, row) in enumerate(df.iterrows()):
            ws_row = pos + 2
            existing_fts = TagBuilder.safe_str(row.get(fts_col, ""))
            if existing_fts:
                continue  # already has fullTagSet

            equip_name = (
                TagBuilder.safe_str(row.get(equip_col, "")) if equip_col else ""
            )
            name_lower = equip_name.lower()
            code_lower = re.sub(r"_\d+$", "", name_lower)
            tags_raw = equip_tags_lookup.get(name_lower, "") or equip_tags_lookup.get(code_lower, "")

            # Known BBAI code with its own project standard tag set (pumps
            # HOT_W_P/CHILLED_W_P/COOL_W_P, plants HOT_WATER_PLANT, ...) wins
            # over the loose partial match below — otherwise 'hot_w' (the
            # loop row) matches inside 'hot_w_p_01' / 'hot_water_plant' and
            # a pump/plant inherits the LOOP's tags.
            used_standard_fallback = False
            if not tags_raw:
                tags_raw = TagBuilder.standard_tags_for_known_equip_code(equip_name)
                used_standard_fallback = bool(tags_raw)

            if not tags_raw and equip_name:
                # Partial match fallback — longest key first, so the most
                # specific Equipment Master code wins (e.g. HOT_W_SEC over HOT_W).
                for k, v in sorted(equip_tags_lookup.items(), key=lambda kv: -len(kv[0])):
                    if k in name_lower or name_lower in k:
                        tags_raw = v
                        break

            if tags_raw:
                # De-duplicate tags, resolve plant refs (hotWaterPlantRef/
                # chilledWaterPlantRef/condenserWaterPlantRef) and loop refs
                # (hotLoopRef/chilledLoopRef/condenserLoopRef), and standardize.
                row_id = TagBuilder.normalize_id(row.get(id_col, "")) if id_col else ""
                tags_split = TagBuilder.drop_column_backed_refs(TagBuilder.split_tags(tags_raw))
                tags_split, plant_notes, _ = TagBuilder.resolve_plant_refs_in_tags(tags_split, plants, exclude_id=row_id)
                tags_split, loop_notes, _ = TagBuilder.resolve_loop_refs_in_tags(
                    tags_split, loops, exclude_id=row_id,
                    loop_levels=loop_levels, own_level=self._equip_loop_level(equip_name),
                )
                deduped = TagBuilder.dedupe_tags(tags_split)
                tags_raw = ",".join(deduped)
                rich_val = build_bracket_rich_text(
                    tags_raw, bracket_color="FFD700"
                )
                setattr(ws.cell(row=ws_row, column=fts_ws_idx), "value", rich_val)

                ref_notes = plant_notes + loop_notes
                if used_standard_fallback or ref_notes:
                    if corr_idx is None:
                        corr_col_name = EquipListCols.REVIEW_NOTES
                        if corr_col_name in ws_headers:
                            corr_idx = ws_headers.index(corr_col_name) + 1
                        else:
                            corr_idx = len(ws_headers) + 1
                            ws.cell(row=1, column=corr_idx, value=corr_col_name)
                            ws_headers.append(corr_col_name)
                    notes: List[str] = []
                    if used_standard_fallback:
                        note = (
                            f"fullTagSet not found in Equipment Master for '{equip_name}' — "
                            "applied project Haystack standard tag convention"
                        )
                        code_norm = re.sub(r"_\d+$", "", equip_name).lower()
                        if code_norm == "air_heat":
                            note += (
                                "; verify BMS graphics — if a hot water valve is present, "
                                "manually add hotWaterPlantRef tag pointing to the hot water plant"
                            )
                        notes.append(note)
                    notes.extend(ref_notes)
                    existing_note = TagBuilder.safe_str(ws.cell(row=ws_row, column=corr_idx).value)
                    ws.cell(row=ws_row, column=corr_idx, value=TagBuilder.append_note(existing_note, "; ".join(notes)))

        self._info("  Equipment fullTagSet generation applied.")

    def _dedupe_equip_fulltagset(self, ws: Worksheet, df: pd.DataFrame) -> int:
        """
        Remove duplicate tags from every EquipList row's fullTagSet, including
        duplicates already present in the source workbook (Haystack import
        rejects equipment records with a duplicate tag).
        """
        fts_col = self._find_col(df, ["fullTagSet", "FullTagSet", "full_tag_set", "fullTagset", "FullTagset", "tags", "Tags", "Full_Tag_Set"])
        if not fts_col or df.empty:
            return 0

        ws_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        try:
            fts_ws_idx = ws_headers.index(fts_col) + 1
        except ValueError:
            return 0

        plants = self._find_project_plants(df)
        loops = self._find_project_loops(df)
        loop_levels = self._find_loop_levels(df)
        id_col = self._find_col(df, ["id", "Id", "ID"])
        dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
        corr_col_name = EquipListCols.REVIEW_NOTES
        corr_idx = (ws_headers.index(corr_col_name) + 1) if corr_col_name in ws_headers else None

        fixed = 0
        for pos, (_, row) in enumerate(df.iterrows()):
            existing_fts = TagBuilder.safe_str(row.get(fts_col, ""))
            if not existing_fts:
                continue
            row_id = TagBuilder.normalize_id(row.get(id_col, "")) if id_col else ""
            dis_val = TagBuilder.safe_str(row.get(dis_col, "")) if dis_col else ""
            tags = TagBuilder.split_tags(existing_fts)
            tags, plant_notes, plant_changed = TagBuilder.resolve_plant_refs_in_tags(tags, plants, exclude_id=row_id)
            tags, loop_notes, loop_changed = TagBuilder.resolve_loop_refs_in_tags(
                tags, loops, exclude_id=row_id,
                loop_levels=loop_levels, own_level=self._equip_loop_level(dis_val),
            )
            deduped = ",".join(TagBuilder.dedupe_tags(tags))
            if deduped != existing_fts:
                ws_row = pos + 2
                rich_deduped = (
                    build_bracket_rich_text(deduped, bracket_color="FFD700")
                    if "[" in deduped else deduped
                )
                setattr(ws.cell(row=ws_row, column=fts_ws_idx), "value", rich_deduped)
                all_notes = plant_notes + loop_notes
                if all_notes and corr_idx:
                    note_str = "; ".join(all_notes)
                    curr_note = TagBuilder.safe_str(ws.cell(row=ws_row, column=corr_idx).value)
                    ws.cell(row=ws_row, column=corr_idx, value=TagBuilder.append_note(curr_note, note_str))
                fixed += 1
        return fixed

    def _water_system_cols(self, df: pd.DataFrame) -> Tuple[Optional[str], Optional[str], Optional[str]]:
        dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
        type_col = self._find_col(df, ["equipment_type", "asset_type", "equipmentType"])
        id_col = self._find_col(df, ["id", "Id", "ID"])
        return dis_col, type_col, id_col

    def _index_df(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        *df* combined with the workbook's EquipList AND rescuedEquip sheets
        (de-duplicated by id, *df*'s own rows winning) — so a rescued pump
        can reference a Plant/Loop that lives in EquipList (e.g. a dummy
        HOT_WATER_PLANT) and vice versa. Only dis/id/type are used from it.
        """
        frames = [df] if df is not None and not df.empty else []
        for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
            actual = self._find_sheet(self._wb, sheet_name)
            if not actual:
                continue
            other = self._ws_to_df(self._wb[actual])
            if not other.empty:
                frames.append(other)
        if not frames:
            return df
        if len(frames) == 1:
            return frames[0]
        try:
            combined = pd.concat(frames, ignore_index=True, sort=False)
        except Exception:  # e.g. duplicate header names — fall back to df alone
            return df
        id_col = self._find_col(combined, ["id", "Id", "ID"])
        if id_col:
            keys = combined[id_col].map(TagBuilder.normalize_id)
            combined = combined[(keys == "") | ~keys.duplicated()]
        return combined

    def _find_project_plants(
        self, df: pd.DataFrame, prefer_dedicated: bool = True,
    ) -> Dict[str, List[str]]:
        """
        Scan EquipList + rescuedEquip to find real equipment IDs for PLANTS
        across the project:
          - hotWaterPlant: Boiler or Hot Water Plant
          - chilledWaterPlant: Chiller or Chilled Water Plant
          - condenserWaterPlant: Cooling Tower or Condenser Water Plant
          - steamPlant: Steam Boiler or Steam Plant
        When a dedicated Plant row exists (e.g. dummy HOT_WATER_PLANT) and
        *prefer_dedicated* is set, it is the only id returned for that
        category. Uses the shared ``TagBuilder.build_water_system_index``
        classifier so a Loop-named equipment (e.g. 'CHILLED_W_01') is never
        mistaken for its Plant.
        """
        src = self._index_df(df)
        dis_col, type_col, id_col = self._water_system_cols(src)
        if not id_col or not dis_col:
            return {"hotWaterPlant": [], "chilledWaterPlant": [], "condenserWaterPlant": [], "steamPlant": []}
        index = TagBuilder.build_water_system_index(
            src, dis_col, id_col, type_col or "", prefer_dedicated_plants=prefer_dedicated,
        )
        return {k: index.get(k, []) for k in ("hotWaterPlant", "chilledWaterPlant", "condenserWaterPlant", "steamPlant")}

    def _find_project_loops(self, df: pd.DataFrame) -> Dict[str, List[str]]:
        """
        Scan EquipList + rescuedEquip to find real equipment IDs for water
        distribution LOOPS (Waterside Mapping Guidelines 'Loop' layer) —
        hotWaterLoop / chilledWaterLoop / condenserWaterLoop. Same shared
        classifier as ``_find_project_plants``.
        """
        src = self._index_df(df)
        dis_col, type_col, id_col = self._water_system_cols(src)
        if not id_col or not dis_col:
            return {"hotWaterLoop": [], "chilledWaterLoop": [], "condenserWaterLoop": []}
        index = TagBuilder.build_water_system_index(src, dis_col, id_col, type_col or "")
        return {k: index.get(k, []) for k in ("hotWaterLoop", "chilledWaterLoop", "condenserWaterLoop")}

    _DOMESTIC_RE = re.compile(r"(?<![a-z])dom(estic)?(?![a-z])", re.IGNORECASE)

    @classmethod
    def _equip_loop_level(cls, text: str) -> str:
        """
        Loop level an equipment/loop belongs to, from its own wording:
        'domestic' for a domestic hot water loop/pump (e.g. HOT_W_DOM_01),
        else plantPrimaryLoop/plantSecondaryLoop/plantTertiaryLoop
        (default primary — e.g. HOT_W_P_01 is a primary-loop pump).
        """
        if cls._DOMESTIC_RE.search(text or ""):
            return "domestic"
        return TagBuilder.detect_loop_level_tag(text)

    def _find_loop_levels(self, df: pd.DataFrame) -> Dict[str, str]:
        """``{loop equipment id: level}`` (see ``_equip_loop_level``) across both equip sheets."""
        src = self._index_df(df)
        dis_col, type_col, id_col = self._water_system_cols(src)
        levels: Dict[str, str] = {}
        if not id_col or not dis_col or src is None or src.empty:
            return levels
        for _, row in src.iterrows():
            rid = TagBuilder.normalize_id(row.get(id_col, ""))
            if not rid:
                continue
            dis_val = TagBuilder.safe_str(row.get(dis_col, ""))
            type_val = TagBuilder.safe_str(row.get(type_col, "")) if type_col else ""
            if any(c.endswith("Loop") for c in TagBuilder.classify_water_system(dis_val, type_val)):
                levels[rid] = self._equip_loop_level(f"{dis_val} {type_val}")
        return levels

    # General Haystack tags + Plant Ref token applied to any equipment row
    # classified as a water distribution Loop — merged in (never replacing
    # existing tags), then the bare Plant Ref token is resolved the same way
    # as everywhere else. The loop's own Primary/Secondary/Tertiary level tag
    # is appended separately via ``TagBuilder.detect_loop_level_tag``.
    _LOOP_GENERAL_TAGS: Dict[str, str] = {
        "hotWaterLoop": "hvac,hot,water,hotWaterPlantRef",
        "chilledWaterLoop": "hvac,chilled,water,chilledWaterPlantRef",
        "condenserWaterLoop": "hvac,condenser,water,condenserWaterPlantRef",
    }

    def _apply_loop_tags(self, ws: Worksheet, df: pd.DataFrame) -> int:
        """
        Waterside Mapping Guidelines 'Loop' layer: any equipment row
        identified as a water distribution loop gets (merged, never
        overwritten) the general water-loop Haystack tags, its detected
        Primary/Secondary/Tertiary level tag, and a Plant Ref token —
        immediately resolved to the real plant id when exactly one
        unambiguous candidate exists in the project (same policy as
        ``resolve_plant_refs_in_tags`` everywhere else).
        """
        fts_col = self._find_col(df, ["fullTagSet", "FullTagSet", "full_tag_set", "fullTagset", "FullTagset", "tags", "Tags", "Full_Tag_Set"])
        dis_col, type_col, id_col = self._water_system_cols(df)
        if not fts_col or not id_col or df.empty:
            return 0

        loops = self._find_project_loops(df)
        id_to_categories: Dict[str, Set[str]] = {}
        for category, ids in loops.items():
            for eid in ids:
                id_to_categories.setdefault(eid, set()).add(category)
        if not id_to_categories:
            return 0

        plants = self._find_project_plants(df)
        loop_levels = self._find_loop_levels(df)

        ws_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        try:
            fts_ws_idx = ws_headers.index(fts_col) + 1
        except ValueError:
            return 0
        corr_col_name = EquipListCols.REVIEW_NOTES
        if corr_col_name in ws_headers:
            corr_idx = ws_headers.index(corr_col_name) + 1
        else:
            corr_idx = len(ws_headers) + 1
            ws.cell(row=1, column=corr_idx, value=corr_col_name)

        applied = 0
        for pos, (_, row) in enumerate(df.iterrows()):
            own_id = TagBuilder.normalize_id(row.get(id_col, ""))
            categories = id_to_categories.get(own_id)
            if not categories:
                continue
            category = sorted(categories)[0]
            general_tags = self._LOOP_GENERAL_TAGS.get(category, "")
            if not general_tags:
                continue
            dis_val = TagBuilder.safe_str(row.get(dis_col, "")) if dis_col else ""
            etype_val = TagBuilder.safe_str(row.get(type_col, "")) if type_col else ""
            own_level = self._equip_loop_level(f"{dis_val} {etype_val}")
            # Domestic hot water loop: 'domestic' + plantPrimaryLoop (per guideline sample sheet)
            level_tag = "plantPrimaryLoop" if own_level == "domestic" else own_level
            existing_fts = TagBuilder.safe_str(row.get(fts_col, ""))
            existing_tags = TagBuilder.split_tags(existing_fts)
            new_tags = TagBuilder.split_tags(general_tags) + [level_tag]
            if own_level == "domestic":
                new_tags.append("domestic")
            # Secondary loop -> Tag Loop Ref to the primary loop; tertiary ->
            # to the secondary loop (guideline: HOT_W_SEC_01 hotLoopRef:<HOT_W_01>).
            parent_notes: List[str] = []
            parent_level = self._PARENT_LOOP_LEVEL.get(level_tag)
            loop_ref_key = self._LOOP_REF_KEY.get(category, "")
            existing_keys = {t.split(":")[0].strip().lower() for t in existing_tags}
            if parent_level and loop_ref_key and loop_ref_key.lower() not in existing_keys:
                parents = [
                    i for i in loops.get(category, [])
                    if i != own_id and loop_levels.get(i) == parent_level
                ]
                if len(parents) == 1:
                    new_tags.append(f"{loop_ref_key}:{parents[0]}")
                else:
                    new_tags.append(loop_ref_key)
                    parent_notes.append(
                        f"{loop_ref_key}: {'multiple' if parents else 'no'} parent "
                        f"{parent_level} loop(s) found — verify which loop this one connects to"
                    )
            merged, fts_changed = TagBuilder.merge_preserving_existing(existing_tags, new_tags)
            if not fts_changed:
                continue
            merged, plant_notes, _ = TagBuilder.resolve_plant_refs_in_tags(merged, plants, exclude_id=own_id)
            deduped = ",".join(TagBuilder.dedupe_tags(merged))
            ws_row = pos + 2
            ws.cell(row=ws_row, column=fts_ws_idx, value=deduped)
            notes = [f"applied water-loop tags per Waterside Mapping Guidelines ({category}, {level_tag})"] + plant_notes + parent_notes
            existing_note = TagBuilder.safe_str(ws.cell(row=ws_row, column=corr_idx).value)
            ws.cell(row=ws_row, column=corr_idx, value=TagBuilder.append_note(existing_note, "; ".join(notes)))
            applied += 1
        return applied

    # ─────────────────────────────────────────────────────────────────────────
    # Waterside Mapping Guidelines — 'Dummy Systems'
    # ─────────────────────────────────────────────────────────────────────────

    _LOOP_REF_KEY: Dict[str, str] = {
        "hotWaterLoop": "hotLoopRef",
        "chilledWaterLoop": "chilledLoopRef",
        "condenserWaterLoop": "condenserLoopRef",
    }
    _PARENT_LOOP_LEVEL: Dict[str, str] = TagBuilder._PARENT_LOOP_LEVEL
    _LOOP_LEVEL_ORDER: Tuple[str, ...] = ("plantPrimaryLoop", "plantSecondaryLoop", "plantTertiaryLoop")
    _LOOP_LEVEL_SUFFIX: Dict[str, str] = {
        "plantPrimaryLoop": "", "plantSecondaryLoop": "_SEC", "plantTertiaryLoop": "_TER",
    }
    # BBAI names / assetType / tags per the guideline's sample equipList sheets.
    _WATERSIDE_DUMMY_SPECS: Dict[str, Dict[str, str]] = {
        "hot": {
            "plant_dis": "HOT_WATER_PLANT", "asset_type": "HHWS",
            "plant_tags": "hvac,hotWaterPlant", "plant_cat": "hotWaterPlant",
            "loop_code": "HOT_W", "loop_tags": "equip,hvac,hot,water", "loop_cat": "hotWaterLoop",
            "plant_ref": "hotWaterPlantRef", "loop_ref": "hotLoopRef",
        },
        "chilled": {
            "plant_dis": "CHILLED_WATER_PLANT", "asset_type": "CHWS",
            "plant_tags": "hvac,chilledWaterPlant", "plant_cat": "chilledWaterPlant",
            "loop_code": "CHILLED_W", "loop_tags": "equip,hvac,chilled,water", "loop_cat": "chilledWaterLoop",
            "plant_ref": "chilledWaterPlantRef", "loop_ref": "chilledLoopRef",
        },
        "condenser": {
            "plant_dis": "COOL_WATER_PLANT", "asset_type": "CDWS",
            "plant_tags": "hvac,condenserWaterPlant", "plant_cat": "condenserWaterPlant",
            "loop_code": "COOL_W", "loop_tags": "equip,hvac,condenser,water", "loop_cat": "condenserWaterLoop",
            "plant_ref": "condenserWaterPlantRef", "loop_ref": "condenserLoopRef",
        },
    }
    _PUMP_RE = re.compile(r"pump|(?<![a-z])(hwp|chwp|cwp)", re.IGNORECASE)
    _COMPONENT_RE = re.compile(r"valve|vlv|meter|tank|heat\s*exchanger|(?<![a-z])hex(?![a-z])", re.IGNORECASE)
    _AIRSIDE_RE = re.compile(
        r"(?<![a-z])(ahu|vav|fcu|rtu|mau|uh|doas|air_heat)(?![a-z])|fan\s*coil|unit\s*heater|air\s*handl",
        re.IGNORECASE,
    )

    # BBAI pump codes: HOT_W_P_01, HOT_W_SEC_P_01, CHILLED_W_P_02, COOL_W_P_01 ...
    _PUMP_CODE_RE = re.compile(r"^(hot|chilled|cool)_w(?:_(sec|ter|dom))?_p(?:_\d+)?$", re.IGNORECASE)
    _LOOP_CODE_RE = re.compile(r"^(hot|chilled|cool)_w(?:_(sec|ter|dom))?(?:_\d+)?$", re.IGNORECASE)
    _TANK_CODE_RE = re.compile(r"^tank_(hot|cool)_w(?:_\d+)?$", re.IGNORECASE)
    _SIDE_REFS: Dict[str, Tuple[str, str, str, str]] = {
        # side: (loop category, loop ref key, plant category, plant ref key)
        "hot": ("hotWaterLoop", "hotLoopRef", "hotWaterPlant", "hotWaterPlantRef"),
        "chilled": ("chilledWaterLoop", "chilledLoopRef", "chilledWaterPlant", "chilledWaterPlantRef"),
        "cool": ("condenserWaterLoop", "condenserLoopRef", "condenserWaterPlant", "condenserWaterPlantRef"),
    }
    _LEVEL_BY_SUFFIX: Dict[str, str] = {
        "": "plantPrimaryLoop", "sec": "plantSecondaryLoop", "ter": "plantTertiaryLoop", "dom": "domestic",
    }
    # Airside cooling/heating-type tag -> coil ref it requires (BBAI standard:
    # AHU_01 'chilledWaterCool,...,chilledCoilRef:<CHILLED_W id>').
    _COIL_REF_BY_TAG: Dict[str, Tuple[str, str]] = {
        "chilledwatercool": ("chilledCoilRef", "chilledWaterLoop"),
        "hotwaterheat": ("hotCoilRef", "hotWaterLoop"),
        "hotwaterreheat": ("hotCoilRef", "hotWaterLoop"),
    }

    def _ensure_waterside_loop_refs(self) -> int:
        """
        BBAI standard (project reference equipList):
          • every pump (HOT_W_P / CHILLED_W_P / COOL_W_P, incl. _SEC/_TER)
            carries its loop ref + plant ref, e.g.
            CHILLED_W_P_01 -> chilledLoopRef:<CHILLED_W id>, chilledWaterPlantRef:<CHILLED_WATER_PLANT id>;
          • every airside unit tagged chilledWaterCool / hotWaterHeat /
            hotWaterReheat carries chilledCoilRef / hotCoilRef -> that loop.
        The ref is ADDED when missing (rows whose fullTagSet was already
        filled in the source never had a bare tag to resolve), resolved when
        bare, and CORRECTED when its value isn't a loop of the right water
        side. The target is the loop of the pump's own level (primary pump
        -> primary loop, HOT_W_SEC_P -> HOT_W_SEC); left bare + flagged when
        that isn't unique. Loops, tanks, plants, boilers, chillers get no
        loop ref (matches the reference rows).
        """
        equip_sheet = self._find_sheet(self._wb, SheetNames.EQUIP_LIST)
        if not equip_sheet:
            return 0
        base_df = self._ws_to_df(self._wb[equip_sheet])
        loops = self._find_project_loops(base_df)
        loop_levels = self._find_loop_levels(base_df)
        plants = self._find_project_plants(base_df)

        def _pick_loop(category: str, level: str, own: str) -> Tuple[str, str]:
            cands = [i for i in loops.get(category, []) if i and i != own]
            same = [i for i in cands if loop_levels.get(i) == level]
            if len(same) == 1:
                return same[0], ""
            if not same and len(cands) == 1 and level == "plantPrimaryLoop":
                return cands[0], ""
            if not cands:
                return "", f"no {category} in project"
            return "", f"{len(same) or len(cands)} candidate {category}(s) {same or cands} for {level} — verify"

        def _pick_plant(category: str, own: str) -> str:
            ids = [i for i in plants.get(category, []) if i and i != own]
            return ids[0] if len(ids) == 1 else ""

        def _apply(tags: List[str], key: str, target: str, valid: Set[str], why: str) -> Tuple[List[str], List[str], bool]:
            """Add / resolve / correct one ref key. Returns (tags, notes, changed)."""
            notes: List[str] = []
            idx = next((i for i, t in enumerate(tags) if t.split(":", 1)[0].strip().lower() == key.lower()), None)
            if idx is None:
                tags = tags + [f"{key}:{target}" if target else key]
                notes.append(f"added {key}:{target}" if target else f"added bare {key} ({why})")
                return tags, notes, True
            cur = tags[idx].split(":", 1)[1].strip().lstrip("@") if ":" in tags[idx] else ""
            if cur and (cur in valid or not target):
                if cur not in valid:
                    notes.append(f"{key}:{cur} is not a known loop/plant of that water side — verify")
                return tags, notes, False
            if not target:
                if not cur:
                    notes.append(f"{key} left bare ({why})")
                return tags, notes, False
            if cur == target:
                return tags, notes, False
            tags = list(tags)
            tags[idx] = f"{key}:{target}"
            notes.append(f"corrected {key}:{cur} -> {target}" if cur else f"filled {key}:{target}")
            return tags, notes, True

        fixed = 0
        for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
            actual = self._find_sheet(self._wb, sheet_name)
            if not actual:
                continue
            ws = self._wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            id_col = self._find_col(df, ["id", "Id", "ID"])
            fts_col = self._find_col(df, ["fullTagSet", "FullTagSet", "full_tag_set", "fullTagset", "FullTagset", "tags", "Tags", "Full_Tag_Set"])
            if not dis_col or not fts_col:
                continue
            headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
            fts_idx = headers.index(fts_col) + 1
            if EquipListCols.REVIEW_NOTES in headers:
                notes_idx = headers.index(EquipListCols.REVIEW_NOTES) + 1
            else:
                notes_idx = len(headers) + 1
                ws.cell(row=1, column=notes_idx, value=EquipListCols.REVIEW_NOTES)
                headers.append(EquipListCols.REVIEW_NOTES)

            for pos, (_, row) in enumerate(df.iterrows()):
                dis = TagBuilder.safe_str(row.get(dis_col, ""))
                own = TagBuilder.normalize_id(row.get(id_col, "")) if id_col else ""
                tags = TagBuilder.split_tags(TagBuilder.safe_str(row.get(fts_col, "")))
                notes: List[str] = []
                changed = False

                code = dis.strip()
                m = self._PUMP_CODE_RE.match(code)
                lm = self._LOOP_CODE_RE.match(code)
                tm = self._TANK_CODE_RE.match(code)
                if m or lm or tm:
                    side = (m or lm).group(1).lower() if (m or lm) else ("chilled" if tm.group(1).lower() == "cool" else "hot")
                    loop_cat, loop_key, plant_cat, plant_key = self._SIDE_REFS[side]
                    # Plant ref first (reference order: ...,<x>WaterPlantRef:N,<x>LoopRef:M).
                    # Valid targets = the dedicated plant when one exists.
                    ptarget = _pick_plant(plant_cat, own)
                    tags, n, c = _apply(tags, plant_key, ptarget, set(plants.get(plant_cat, [])),
                                        f"no unique {plant_cat}")
                    notes += n; changed |= c
                    if m:  # only PUMPS carry a loop ref (loops/tanks don't, per reference)
                        level = self._LEVEL_BY_SUFFIX[(m.group(2) or "").lower()]
                        target, why = _pick_loop(loop_cat, level, own)
                        tags, n, c = _apply(tags, loop_key, target, set(loops.get(loop_cat, [])), why)
                        notes += n; changed |= c
                elif not TagBuilder.classify_water_system(dis, ""):
                    tag_keys = {t.split(":", 1)[0].strip().lower() for t in tags}
                    for marker, (coil_key, loop_cat) in self._COIL_REF_BY_TAG.items():
                        if marker not in tag_keys:
                            continue
                        target, why = _pick_loop(loop_cat, "plantPrimaryLoop", own)
                        tags, n, c = _apply(tags, coil_key, target, set(loops.get(loop_cat, [])), why)
                        notes += n; changed |= c
                        # Reference AHU row: '...,chilledCoilRef:66,chilledWaterPlantRef:60'.
                        plant_cat, plant_key = (
                            ("chilledWaterPlant", "chilledWaterPlantRef") if loop_cat == "chilledWaterLoop"
                            else ("hotWaterPlant", "hotWaterPlantRef")
                        )
                        tags, n, c = _apply(tags, plant_key, _pick_plant(plant_cat, own),
                                            set(plants.get(plant_cat, [])), f"no unique {plant_cat}")
                        notes += n; changed |= c

                if not changed and not notes:
                    continue
                ws_row = pos + 2
                if changed:
                    tags, _ = TagBuilder.standardize_ref_tags(tags)
                    new_fts = ",".join(TagBuilder.dedupe_tags(tags))
                    ws.cell(row=ws_row, column=fts_idx, value=(
                        build_bracket_rich_text(new_fts, bracket_color="FFD700") if "[" in new_fts else new_fts
                    ))
                    highlight_cell(ws, ws_row, fts_idx, CHANGED_FILL)
                    fixed += 1
                note_cell = ws.cell(row=ws_row, column=notes_idx)
                note_cell.value = TagBuilder.append_note(
                    TagBuilder.safe_str(note_cell.value), "BBAI loop/coil refs: " + "; ".join(dict.fromkeys(notes))
                )
        return fixed

    def _waterside_candidates(self, df: pd.DataFrame) -> List[Tuple[str, str, str]]:
        """
        ``(dis, type, id)`` for every EquipList row, plus every distinct
        Discovery CSV equipment (id '') when equipment rescue is enabled —
        those will become rescuedEquip rows later in this same run, so they
        count both as evidence a plant is needed and as already-existing
        Plants/Loops. Discovery names go through the same project-specific
        type overrides the namer uses (e.g. type 'CP' -> CHILLED_WATER_PLANT).
        """
        dis_col, type_col, id_col = self._water_system_cols(df)
        out: List[Tuple[str, str, str]] = []
        if dis_col:
            for _, row in df.iterrows():
                dis_val = TagBuilder.safe_str(row.get(dis_col, ""))
                if not dis_val:
                    continue
                type_val = TagBuilder.safe_str(row.get(type_col, "")) if type_col else ""
                rid = TagBuilder.normalize_id(row.get(id_col, "")) if id_col else ""
                out.append((dis_val, type_val, rid))

        disc = self._discovery_df
        if self.config.enable_equip_rescue and disc is not None and not disc.empty:
            namer = self._get_namer()
            name_col = self._find_col(disc, DiscoveryCols.EQUIP_ALTS)
            dtype_col = self._find_col(disc, [DiscoveryCols.EQUIP_TYPE, "EquipmentType", "equipment_type"])
            eid_col = self._find_col(disc, [DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id"])
            if name_col:
                cols = [c for c in (name_col, dtype_col, eid_col) if c]
                for _, r in disc[cols].drop_duplicates().iterrows():
                    name = TagBuilder.safe_str(r.get(name_col, ""))
                    if not name:
                        continue
                    dtype = TagBuilder.safe_str(r.get(dtype_col, "")) if dtype_col else ""
                    if TagBuilder._normalize_for_match(dtype) in self._POINT_GROUP_TYPES:
                        continue  # never rescued — not equipment
                    eid = TagBuilder.safe_str(r.get(eid_col, "")) if eid_col else ""
                    # The BB code this equipment WILL be rescued as, so the
                    # BBAI-code classification applies exactly as it will to
                    # the rescued row (e.g. type 'CP' -> CHILLED_WATER_PLANT,
                    # 'CRK-1 Pump Bank 1-2' -> HOT_W loop, 'Boiler-1' -> BOILER).
                    code, _ = NewEquipNamer._match_known_equip_name_override(name, dtype)
                    if not code:
                        inferred = namer.inferred_pump(eid)
                        code = inferred.code if inferred and inferred.code else ""
                    if not code:
                        code = TagBuilder.match_equip_abbreviation(dtype, namer.abbreviations, name)
                    out.append((code, "", "") if code else (name, dtype, ""))
        return out

    def _get_namer(self) -> NewEquipNamer:
        """
        The shared NewEquipNamer (wired up by processing_service.py), or a
        private one when run standalone — then also given the generic
        pump/pump-bank water-side inference the service normally registers.
        """
        if self._new_equip_namer is None:
            from utils.pump_side_inference import infer_pump_mapping
            equip_sheet = self._find_sheet(self._wb, SheetNames.EQUIP_LIST)
            equip_df = self._ws_to_df(self._wb[equip_sheet]) if equip_sheet else pd.DataFrame()
            self._new_equip_namer = NewEquipNamer(
                get_equip_abbreviations(self._equip_master_df), self._get_equip_name_set(equip_df)
            )
            dis_col, type_col, _ = self._water_system_cols(equip_df)
            pairs = [
                (TagBuilder.safe_str(r.get(dis_col, "")), TagBuilder.safe_str(r.get(type_col, "")) if type_col else "")
                for _, r in equip_df.iterrows()
            ] if dis_col else []
            self._new_equip_namer.set_inferred_pump_mapping(infer_pump_mapping(self._discovery_df, pairs))
        return self._new_equip_namer

    def _add_waterside_dummy_systems(self, ws: Worksheet) -> int:
        """
        Waterside Mapping Guidelines 'Dummy Systems': "System added in the
        equipList to create linkages between other systems, but do not have
        any points in the pointList (e.g. water plants or water Loops)".

        For each water side the project actually has (hot: boilers/hot
        water pumps/loops; chilled: chillers/CHW pumps/loops; condenser:
        cooling towers/CW pumps/loops) appends to EquipList whatever is
        missing of:
          • the Plant row — HOT_WATER_PLANT / CHILLED_WATER_PLANT /
            COOL_WATER_PLANT (tags 'hvac,<x>WaterPlant'),
          • the Primary loop — HOT_W_01 / CHILLED_W_01 / COOL_W_01,
          • a Secondary (…_SEC_01) / Tertiary (…_TER_01) loop, only when a
            secondary/tertiary pump shows that level exists,
        with assetType HHWS/CHWS/CDWS, the loop's level tag, its Tag Loop
        Ref to the parent loop and its Plant Ref — filled with the real id
        whenever the target is unambiguous, otherwise left bare + noted.
        Existing Plant/Loop rows are never duplicated, renamed or moved.
        New rows get fresh ids after EquipList's max id, are highlighted
        light green and carry a ReviewNotes explanation. The other
        equipment's plant/loop refs are then resolved to these rows by the
        normal ref-resolution steps later in ``process``.
        """
        df = self._ws_to_df(ws)
        dis_col, type_col, id_col = self._water_system_cols(df)
        if df.empty or not dis_col or not id_col:
            return 0

        sides_needed: Set[str] = set()
        plant_ids: Dict[str, List[str]] = {}
        plant_exists: Set[str] = set()
        loops_found: Dict[Tuple[str, str], List[str]] = {}
        levels_needed: Dict[str, Set[str]] = {}
        existing_dis: Set[str] = set()

        for dis_val, type_val, rid in self._waterside_candidates(df):
            existing_dis.add(dis_val.strip().lower())
            text = f"{dis_val} {type_val}"
            # Airside units (e.g. 'FCU-1 CHW', 'VAV hot water reheat') are
            # served BY a plant — never evidence of / a plant or loop themselves.
            if self._AIRSIDE_RE.search(text):
                continue
            sides = TagBuilder.detect_water_sides(dis_val, type_val)
            if not sides:
                continue
            cats = TagBuilder.classify_water_system(dis_val, type_val)
            level = self._equip_loop_level(text)
            code_prefix = re.sub(r"_\d+$", "", dis_val.strip()).lower()
            is_pump = bool(self._PUMP_RE.search(text)) or code_prefix.endswith("_p")
            is_component = is_pump or bool(self._COMPONENT_RE.search(text))
            is_plant_obj = TagBuilder.is_dedicated_plant_object(dis_val, type_val) and not is_component
            # Loop wording the shared classifier may not tie to a side
            # (e.g. Discovery 'CHW Distribution Loop') still counts as a loop.
            is_loopish = not is_component and bool(re.search(r"loop|distribution", text, re.IGNORECASE))
            for side in sides:
                spec = self._WATERSIDE_DUMMY_SPECS[side]
                sides_needed.add(side)
                if is_plant_obj:
                    plant_exists.add(side)
                    if rid:
                        plant_ids.setdefault(side, []).append(rid)
                elif spec["loop_cat"] in cats or is_loopish:
                    loops_found.setdefault((side, level), []).append(rid)
                if is_pump and level in ("plantSecondaryLoop", "plantTertiaryLoop"):
                    levels_needed.setdefault(side, set()).add(level)

        if not sides_needed:
            return 0

        next_id = self._get_next_id(df)
        new_rows: List[Tuple[int, str, str, str, str]] = []  # (id, dis, assetType, tags, note)
        # Names the shared namer already handed out (e.g. to rescuedPoints
        # in the earlier Unmapped stage) are taken too.
        if self._new_equip_namer is not None:
            existing_dis |= self._new_equip_namer.assigned_names()

        def _unique_dis(code: str) -> str:
            # Project BBAI reference: primary loops unnumbered (HOT_W, CHILLED_W, COOL_W).
            if code.lower() in ("hot_w", "chilled_w", "cool_w") and code.lower() not in existing_dis:
                existing_dis.add(code.lower())
                return code
            n = 1
            while f"{code}_{n:02d}".lower() in existing_dis:
                n += 1
            name = f"{code}_{n:02d}"
            existing_dis.add(name.lower())
            return name

        for side in ("hot", "chilled", "condenser"):
            if side not in sides_needed:
                continue
            spec = self._WATERSIDE_DUMMY_SPECS[side]

            # ── Plant ──
            if side in plant_exists:
                ids = plant_ids.get(side, [])
                plant_id = ids[0] if len(ids) == 1 else ""
            else:
                plant_id = str(next_id)
                new_rows.append((
                    next_id, spec["plant_dis"], spec["asset_type"], spec["plant_tags"],
                    "dummy Plant system added per Waterside Mapping Guidelines — "
                    "links this side's loops/equipment; must have NO points in pointList",
                ))
                existing_dis.add(spec["plant_dis"].lower())
                next_id += 1
            plant_ref = f"{spec['plant_ref']}:{plant_id}" if plant_id else spec["plant_ref"]

            # ── Loops: primary always; secondary/tertiary only when evidenced ──
            wanted = {"plantPrimaryLoop"} | levels_needed.get(side, set())
            if "plantTertiaryLoop" in wanted:
                wanted.add("plantSecondaryLoop")
            parent_id = ""
            for level in self._LOOP_LEVEL_ORDER:
                if level not in wanted:
                    continue
                found = loops_found.get((side, level), [])
                if found:
                    real = [i for i in found if i]
                    parent_id = real[0] if len(real) == 1 and len(found) == 1 else ""
                    continue
                loop_dis = _unique_dis(f"{spec['loop_code']}{self._LOOP_LEVEL_SUFFIX[level]}")
                tags = TagBuilder.split_tags(spec["loop_tags"]) + [level]
                notes = [
                    f"dummy {level} system added per Waterside Mapping Guidelines — "
                    "must have NO points in pointList"
                ]
                # When the parent loop / plant isn't a known EquipList id yet
                # (e.g. it's only in Discovery, about to be rescued), the ref
                # is left for the later loop-tag / ref-resolution passes,
                # which see rescuedEquip too and write their own notes.
                if level != "plantPrimaryLoop" and parent_id:
                    tags.append(f"{spec['loop_ref']}:{parent_id}")
                tags.append(plant_ref)
                new_rows.append((next_id, loop_dis, spec["asset_type"], ",".join(tags), "; ".join(notes)))
                parent_id = str(next_id)
                next_id += 1

        if not new_rows:
            return 0

        # ── Write rows at the end of EquipList ──
        headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]

        def _col_idx(alternatives: List[str]) -> Optional[int]:
            col = self._find_col(pd.DataFrame(columns=[str(h) if h is not None else "" for h in headers]), alternatives)
            return headers.index(col) + 1 if col in headers else None

        id_idx = _col_idx(["id", "Id", "ID"])
        dis_idx = headers.index(dis_col) + 1 if dis_col in headers else None
        asset_idx = _col_idx(["assetType", "asset_type", "AssetType", "Asset Type"])
        equip_type_idx = _col_idx(["equipment_type", "equipmentType", "EquipmentType", "Equipment Type"])
        site_idx = _col_idx(["siteRef", "SiteRef", "site_ref", "Site Ref"])
        fts_idx = _col_idx(["fullTagSet", "FullTagSet", "full_tag_set", "fullTagset", "FullTagset", "tags", "Tags", "Full_Tag_Set"])
        if fts_idx is None:
            fts_idx = len(headers) + 1
            ws.cell(row=1, column=fts_idx, value="fullTagSet")
            headers.append("fullTagSet")
        notes_idx = _col_idx([EquipListCols.REVIEW_NOTES])
        if notes_idx is None:
            notes_idx = len(headers) + 1
            ws.cell(row=1, column=notes_idx, value=EquipListCols.REVIEW_NOTES)
            headers.append(EquipListCols.REVIEW_NOTES)

        site_ref = self._get_constant_equip_value(df, "siteRef") or self._get_site_ref_from_pointlist()
        site_ref = TagBuilder.format_ref_literal(site_ref) if site_ref else ""

        first_row = len(df) + 2
        for k, (rid, dis_val, asset_type, tags, note) in enumerate(new_rows):
            r = first_row + k
            if id_idx:
                ws.cell(row=r, column=id_idx, value=rid)
            if dis_idx:
                ws.cell(row=r, column=dis_idx, value=dis_val)
            # Project convention for point-less dummy systems:
            # asset_type 'dummy', equipment_type = water system (HHWS/CHWS/CDWS).
            # (Loops keep the water-system code in both columns, e.g. HOT_W | HHWS | HHWS.)
            if asset_idx:
                ws.cell(row=r, column=asset_idx, value="dummy" if dis_val.upper().endswith("_PLANT") else asset_type)
            if equip_type_idx:
                ws.cell(row=r, column=equip_type_idx, value=asset_type)
            if site_idx and site_ref:
                ws.cell(row=r, column=site_idx, value=site_ref)
            ws.cell(row=r, column=fts_idx, value=tags)
            ws.cell(row=r, column=notes_idx, value=note)
            highlight_row(ws, r, ADDED_FILL)
            self._info(f"    + dummy waterside system '{dis_val}' (id {rid}): {tags}")
        if self._new_equip_namer is not None:
            self._new_equip_namer.register_existing_dis([d for _, d, _, _, _ in new_rows])
        return len(new_rows)

    # ─────────────────────────────────────────────────────────────────────────
    # Helpers
    # ─────────────────────────────────────────────────────────────────────────

    # Above this share of PointList controllers missing from Discovery, the
    # CSV is almost certainly for another site / export — nothing is flagged.
    _MISSING_DISCOVERY_ABORT_SHARE = 0.5
    _NOT_IN_DISCOVERY = "NOT IN DISCOVERY"

    def _flag_rows_missing_from_discovery(self, equip_ws: Worksheet) -> int:
        """
        Flag (never delete) workbook rows whose source is no longer in the
        Discovery CSV — e.g. equipment / points removed from the BMS export:

          * PointList: controllerId not in Discovery equipmentId ->
            equipment missing; controllerId present but (controllerId,
            pointAddress) not in Discovery (equipmentId, propertyId) ->
            point missing.
          * EquipList: own controllerId not in Discovery, or every one of its
            PointList points flagged as equipment missing.

        Orange row + note (PointList 'ValidationNotes', EquipList
        'ReviewNotes'). Rows without a controllerId (dummy plants/loops,
        BBAI, manual rows) are not checked. Returns the number of EquipList
        rows flagged.
        """
        disc = self._discovery_df
        id_c = self._find_col(disc, [DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id"])
        prop_c = self._find_col(disc, ["propertyId", "PropertyId", "property_id"])
        if disc is None or disc.empty or not id_c:
            self._warn("Discovery CSV has no equipmentId column — 'not in Discovery' check skipped.")
            return 0
        disc_equips = {TagBuilder.safe_str(v).lower() for v in disc[id_c] if TagBuilder.safe_str(v)}
        disc_points: Set[Tuple[str, str]] = set()
        if prop_c:
            disc_points = {
                (TagBuilder.safe_str(e).lower(), TagBuilder.normalize_id(p))
                for e, p in zip(disc[id_c], disc[prop_c])
                if TagBuilder.safe_str(e) and TagBuilder.safe_str(p)
            }

        pl_sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if not pl_sheet:
            return 0
        pl_ws = self._wb[pl_sheet]
        pl_df = self._ws_to_df(pl_ws)
        ctrl_c = self._find_col(pl_df, ["controllerId", "ControllerId", "controller_id"])
        addr_c = self._find_col(pl_df, ["pointAddress", "PointAddress", "point_address"])
        eqid_c = self._find_col(pl_df, ["equipId", "EquipId", "equip_id"])
        if pl_df.empty or not ctrl_c:
            return 0

        controllers = {TagBuilder.safe_str(v).lower() for v in pl_df[ctrl_c] if TagBuilder.safe_str(v)}
        missing_ctrls = controllers - disc_equips
        if controllers and len(missing_ctrls) / len(controllers) > self._MISSING_DISCOVERY_ABORT_SHARE:
            self._warn(
                f"{len(missing_ctrls)} of {len(controllers)} PointList controllers are not in the Discovery "
                "CSV — the CSV looks like it is for another site/export; 'not in Discovery' check skipped."
            )
            return 0

        pl_headers = [c.value for c in next(pl_ws.iter_rows(min_row=1, max_row=1))]
        note_col = next(
            (h for h in pl_headers if str(h).lower() == PointListCols.VALIDATION_NOTES.lower()),
            PointListCols.VALIDATION_NOTES,
        )
        if note_col in pl_headers:
            pl_note_idx = pl_headers.index(note_col) + 1
        else:
            pl_note_idx = len(pl_headers) + 1
            pl_ws.cell(row=1, column=pl_note_idx, value=note_col)

        # Rows taken over by a re-exported Discovery object (see
        # NewEquipNamer.link_replacement_objects) — alive, not flagged.
        namer = getattr(self, "_new_equip_namer", None)
        replaced = namer.replaced_rows() if namer is not None else {}
        equip_missing_pts: Dict[str, int] = {}
        equip_total_pts: Dict[str, int] = {}
        n_equip_pts = n_point_pts = 0
        remove_rows: List[int] = []  # old copies of re-exported equipment (removed, kept in removedPoints)
        for pos, (_, row) in enumerate(pl_df.iterrows()):
            ctrl = TagBuilder.safe_str(row.get(ctrl_c, "")).lower()
            if not ctrl:
                continue
            eq = TagBuilder.normalize_id(row.get(eqid_c, "")) if eqid_c else ""
            if eq:
                equip_total_pts[eq] = equip_total_pts.get(eq, 0) + 1
            addr = TagBuilder.normalize_id(row.get(addr_c, "")) if addr_c else ""
            if ctrl not in disc_equips:
                note = (
                    f"{self._NOT_IN_DISCOVERY}: equipment (controllerId {ctrl}) not in Discovery CSV — "
                    "verify; remove if it no longer exists on site"
                )
                new_obj = next((e for e in replaced.get(eq, []) if not e[3]), None)
                if new_obj:
                    # The equipment row is kept and paired with the new Discovery
                    # object; points of the old (gone) object are removed — their
                    # current copies come from the new object (rescuedPoints).
                    ws_row = pos + 2
                    cell = pl_ws.cell(row=ws_row, column=pl_note_idx)
                    cell.value = TagBuilder.append_note(
                        TagBuilder.safe_str(cell.value),
                        f"removed: old Discovery object (controllerId {ctrl}) no longer in Discovery CSV — "
                        f"equipment is now Discovery object '{new_obj[1]}' ({new_obj[0]})",
                    )
                    remove_rows.append(ws_row)
                    continue
                n_equip_pts += 1
                if eq:
                    equip_missing_pts[eq] = equip_missing_pts.get(eq, 0) + 1
            elif disc_points and addr and (ctrl, addr) not in disc_points:
                note = (
                    f"{self._NOT_IN_DISCOVERY}: point (pointAddress {addr}) not in Discovery CSV for this "
                    "controller — verify; remove if it no longer exists"
                )
                n_point_pts += 1
            else:
                continue
            ws_row = pos + 2
            cell = pl_ws.cell(row=ws_row, column=pl_note_idx)
            cell.value = TagBuilder.append_note(TagBuilder.safe_str(cell.value), note)
            highlight_row(pl_ws, ws_row, ORANGE_FILL)

        if remove_rows:
            from processors.cross_sheet_checks import append_removed_points
            hdrs = [TagBuilder.safe_str(c.value) for c in pl_ws[1]]
            append_removed_points(
                self._wb, pl_sheet, hdrs,
                [[pl_ws.cell(row=r, column=c).value for c in range(1, len(hdrs) + 1)] for r in remove_rows],
            )
            for r in sorted(remove_rows, reverse=True):
                pl_ws.delete_rows(r, 1)
            self._warn(
                f"Removed {len(remove_rows)} PointList point(s) of old Discovery objects that are no longer in the "
                "Discovery CSV and were replaced by a new object (their equipment rows are kept and paired with "
                "the new object). Copies are in the 'removedPoints' sheet."
            )

        # EquipList rows
        eq_headers = [c.value for c in next(equip_ws.iter_rows(min_row=1, max_row=1))]
        if "id" not in eq_headers:
            return 0
        id_idx = eq_headers.index("id") + 1
        eq_ctrl_idx = eq_headers.index("controllerId") + 1 if "controllerId" in eq_headers else None
        eq_dis_col = self._find_col(
            pd.DataFrame(columns=[str(h) if h is not None else "" for h in eq_headers]), EquipListCols.EQUIP_ALTS
        )
        eq_dis_idx = eq_headers.index(eq_dis_col) + 1 if eq_dis_col else id_idx
        rn_col = EquipListCols.REVIEW_NOTES
        if rn_col in eq_headers:
            rn_idx = eq_headers.index(rn_col) + 1
        else:
            rn_idx = len(eq_headers) + 1
            equip_ws.cell(row=1, column=rn_idx, value=rn_col)
        flagged_equips: List[str] = []
        for r in range(2, equip_ws.max_row + 1):
            row_id = TagBuilder.normalize_id(equip_ws.cell(row=r, column=id_idx).value)
            ctrl = TagBuilder.safe_str(equip_ws.cell(row=r, column=eq_ctrl_idx).value).lower() if eq_ctrl_idx else ""
            all_pts_missing = (
                row_id in equip_missing_pts and equip_missing_pts[row_id] == equip_total_pts.get(row_id, 0)
            )
            if row_id in replaced:
                cell = equip_ws.cell(row=r, column=rn_idx)
                for new_eid, new_name, detail, is_view in replaced[row_id]:
                    if is_view:
                        text = (f"controller view '{new_name}' ({new_eid}) attached here — its points repeat "
                                f"points of '{detail}'; not a separate equipment")
                    else:
                        if eq_ctrl_idx:
                            equip_ws.cell(row=r, column=eq_ctrl_idx).value = new_eid
                        text = (f"old Discovery object ({ctrl or 'unknown'}) no longer in Discovery CSV — now "
                                f"Discovery object '{new_name}' ({new_eid}): controllerId updated, its points attached")
                    cell.value = TagBuilder.append_note(TagBuilder.safe_str(cell.value), text)
                if any(not e[3] for e in replaced[row_id]):
                    continue
            if not ((ctrl and ctrl not in disc_equips) or all_pts_missing):
                continue
            cell = equip_ws.cell(row=r, column=rn_idx)
            cell.value = TagBuilder.append_note(
                TagBuilder.safe_str(cell.value),
                f"{self._NOT_IN_DISCOVERY}: equipment not in Discovery CSV"
                + (f" (controllerId {ctrl})" if ctrl else "")
                + f"; {equip_missing_pts.get(row_id, 0)} of its PointList point(s) also missing — "
                "verify; remove it (and its points) if it no longer exists on site",
            )
            highlight_row(equip_ws, r, ORANGE_FILL)
            flagged_equips.append(TagBuilder.safe_str(equip_ws.cell(row=r, column=eq_dis_idx).value) or row_id)

        if flagged_equips or n_equip_pts or n_point_pts:
            self._warn(
                f"Not in Discovery CSV — EquipList: {len(flagged_equips)} equipment "
                f"({', '.join(flagged_equips[:10])}{'…' if len(flagged_equips) > 10 else ''}); "
                f"PointList: {n_equip_pts} point(s) of missing equipment, {n_point_pts} missing point(s) "
                "of existing equipment. Flagged orange for review, nothing deleted."
            )
        return len(flagged_equips)

    def _get_equip_id_to_controller_id(self) -> Dict[str, str]:
        """
        Map ``{EquipList row id: controllerId}`` from PointList's own
        ``controllerId``/``equipId`` columns, so EquipList can carry a
        'controllerId' column back to the Discovery equipmentId it came from.
        """
        pl_sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if not pl_sheet:
            return {}
        pl_df = self._ws_to_df(self._wb[pl_sheet])
        if pl_df.empty:
            return {}
        ctrl_col    = self._find_col(pl_df, ["controllerId", "ControllerId", "controller_id"])
        equipid_col = self._find_col(pl_df, ["equipId", "EquipId", "equip_id"])
        if not (ctrl_col and equipid_col):
            return {}
        mapping: Dict[str, str] = {}
        for _, row in pl_df.iterrows():
            eqid = TagBuilder.safe_str(row.get(equipid_col, ""))
            ctrl = TagBuilder.safe_str(row.get(ctrl_col, ""))
            if eqid and ctrl:
                mapping.setdefault(eqid, ctrl)
        return mapping

    def _add_controller_id_column(self, ws: Worksheet, df: pd.DataFrame) -> int:
        """
        Append a 'controllerId' column to EquipList (skipped if one already
        exists), populated via PointList's controllerId/equipId join.
        Returns the number of rows filled.
        """
        if "controllerId" in df.columns or df.empty:
            return 0
        id_col = self._find_col(df, ["id", "Id", "ID"])
        if not id_col:
            return 0
        id_to_ctrl = self._get_equip_id_to_controller_id()
        if not id_to_ctrl:
            return 0

        ws_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        new_col_idx = len(ws_headers) + 1
        ws.cell(row=1, column=new_col_idx, value="controllerId")

        filled = 0
        for pos, (_, row) in enumerate(df.iterrows()):
            ctrl = id_to_ctrl.get(TagBuilder.safe_str(row.get(id_col, "")), "")
            if ctrl:
                filled += 1
            ws.cell(row=pos + 2, column=new_col_idx, value=ctrl)
        return filled

    def _flag_equip_number_mismatches(self, ws: Worksheet, df: pd.DataFrame) -> None:
        """
        For each EquipList row with a ``controllerId``, compare its own
        sequence number (e.g. '03' in 'VAV_03') against Discovery CSV's raw
        ``equipmentName`` number for that SAME controller (e.g. '3' in
        'VAV-3 Room'). A mismatch doesn't necessarily mean an error — names
        are sometimes deliberately renumbered — so this only highlights the
        ``dis`` cell and appends a ``ReviewNotes`` note for manual review,
        never rewrites anything.
        """
        if df.empty or self._discovery_df.empty:
            return
        ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
        dis_col  = self._find_col(df, EquipListCols.EQUIP_ALTS)
        if not ctrl_col or not dis_col:
            return
        disc_equip_col    = self._find_col(self._discovery_df, DiscoveryCols.EQUIP_ALTS)
        disc_equip_id_col = self._find_col(
            self._discovery_df, [DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id"]
        )
        if not disc_equip_col or not disc_equip_id_col:
            return

        disc_name_by_id: Dict[str, str] = {}
        for _, row in self._discovery_df.iterrows():
            eid = TagBuilder.normalize_id(row.get(disc_equip_id_col, ""))
            ename = TagBuilder.safe_str(row.get(disc_equip_col, ""))
            if eid and ename and eid not in disc_name_by_id:
                disc_name_by_id[eid] = ename
        if not disc_name_by_id:
            return

        headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        corr_col_name = EquipListCols.REVIEW_NOTES
        if corr_col_name in headers:
            corr_idx = headers.index(corr_col_name) + 1
        else:
            corr_idx = len(headers) + 1
            ws.cell(row=1, column=corr_idx, value=corr_col_name)
        dis_idx = headers.index(dis_col) + 1

        flagged = 0
        for pos, (_, row) in enumerate(df.iterrows(), start=2):
            ctrl_val = TagBuilder.normalize_id(row.get(ctrl_col, ""))
            if not ctrl_val:
                continue
            disc_name = disc_name_by_id.get(ctrl_val)
            if not disc_name:
                continue
            equip_dis = TagBuilder.safe_str(row.get(dis_col, ""))
            equip_digits = TagBuilder.digit_sequence(equip_dis)
            disc_digits  = TagBuilder.digit_sequence(disc_name)
            if not equip_digits or not disc_digits or equip_digits == disc_digits:
                continue
            note = (
                f"possible numbering mismatch — EquipList '{equip_dis}' vs. "
                f"Discovery equipmentName '{disc_name}'; verify manually"
            )
            existing_note = TagBuilder.safe_str(ws.cell(row=pos, column=corr_idx).value)
            ws.cell(row=pos, column=corr_idx, value=TagBuilder.append_note(existing_note, note))
            highlight_cell(ws, pos, dis_idx, VERIFY_FILL)
            flagged += 1

        if flagged:
            self._info(f"  Flagged {flagged} existing EquipList row(s) with possible numbering mismatch vs. Discovery.")

    # Tag key -> the plant category it's expected to point at (same category
    # names/detection heuristic as ``_find_project_plants``).
    _PLANT_REF_KEYS: Dict[str, str] = {
        "hotwaterplantref": "hotWaterPlant",
        "chilledwaterplantref": "chilledWaterPlant",
        "condenserwaterplantref": "condenserWaterPlant",
        "steamplantref": "steamPlant",
    }

    def _flag_plant_ref_type_mismatches(
        self, ws: Worksheet, df: pd.DataFrame, other_df: Optional[pd.DataFrame] = None
    ) -> None:
        """
        Cross-checks every ALREADY-VALUED hotWaterPlantRef/
        chilledWaterPlantRef/condenserWaterPlantRef/steamPlantRef tag against
        the referenced equipment's OWN category (same dis/type keyword
        heuristic as ``_find_project_plants``) — catches e.g. a
        chilledWaterPlantRef pointing at a Boiler, or a tag pointing at
        itself. Review-only: highlights the fullTagSet cell and appends a
        ReviewNotes note — never rewrites the tag, since the correct target
        id can't be safely guessed (see _find_project_plants's own
        multi-candidate-ambiguity handling). *other_df* lets a target id
        defined in the OTHER equip sheet (EquipList vs. rescuedEquip) still
        be recognized instead of only "no category known".
        """
        fts_col = self._find_col(df, ["fullTagSet", "FullTagSet", "full_tag_set", "fullTagset", "FullTagset", "tags", "Tags", "Full_Tag_Set"])
        id_col = self._find_col(df, ["id", "Id", "ID"])
        dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
        if not fts_col or not id_col or df.empty:
            return

        # Full categorization (not narrowed to dedicated Plant rows) — this
        # check needs to know a Boiler is hot-water-plant equipment.
        plants = self._find_project_plants(df, prefer_dedicated=False)
        id_to_dis: Dict[str, str] = {}
        if dis_col:
            for _, row in df.iterrows():
                rid = TagBuilder.normalize_id(row.get(id_col, ""))
                if rid:
                    id_to_dis.setdefault(rid, TagBuilder.safe_str(row.get(dis_col, "")))
        if other_df is not None and not other_df.empty:
            other_plants = self._find_project_plants(other_df, prefer_dedicated=False)
            for category, ids in other_plants.items():
                plants.setdefault(category, []).extend(ids)
            other_dis_col = self._find_col(other_df, EquipListCols.EQUIP_ALTS)
            other_id_col = self._find_col(other_df, ["id", "Id", "ID"])
            if other_dis_col and other_id_col:
                for _, row in other_df.iterrows():
                    rid = TagBuilder.normalize_id(row.get(other_id_col, ""))
                    if rid:
                        id_to_dis.setdefault(rid, TagBuilder.safe_str(row.get(other_dis_col, "")))
        id_to_categories: Dict[str, Set[str]] = {}
        for category, ids in plants.items():
            for eid in ids:
                id_to_categories.setdefault(eid, set()).add(category)

        ws_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        try:
            fts_ws_idx = ws_headers.index(fts_col) + 1
        except ValueError:
            return
        corr_col_name = EquipListCols.REVIEW_NOTES
        if corr_col_name in ws_headers:
            corr_idx = ws_headers.index(corr_col_name) + 1
        else:
            corr_idx = len(ws_headers) + 1
            ws.cell(row=1, column=corr_idx, value=corr_col_name)

        flagged = 0
        for pos, (_, row) in enumerate(df.iterrows()):
            existing_fts = TagBuilder.safe_str(row.get(fts_col, ""))
            if not existing_fts:
                continue
            own_id = TagBuilder.normalize_id(row.get(id_col, ""))
            problems: List[str] = []
            for t in TagBuilder.split_tags(existing_fts):
                if ":" not in t:
                    continue
                key, val = t.split(":", 1)
                expected_category = self._PLANT_REF_KEYS.get(key.strip().lower())
                val = val.strip()
                if not expected_category or not val:
                    continue
                inner = val.strip("()[]")
                ref_ids = [
                    TagBuilder.normalize_id(x.strip().lstrip("@"))
                    for x in re.split(r"[,;]", inner) if x.strip()
                ]
                for rid in ref_ids:
                    if not rid:
                        continue
                    if rid == own_id:
                        problems.append(f"{key.strip()}:{val} references itself (id {rid}) — verify")
                        continue
                    cats = id_to_categories.get(rid)
                    if cats and expected_category not in cats:
                        target_dis = id_to_dis.get(rid, "")
                        target_desc = f"'{target_dis}' (id {rid})" if target_dis else f"id {rid}"
                        problems.append(
                            f"{key.strip()}:{val} looks WRONG — {target_desc} is categorized as "
                            f"{sorted(cats)}, not {expected_category}; verify"
                        )
            if problems:
                ws_row = pos + 2
                highlight_cell(ws, ws_row, fts_ws_idx, VERIFY_FILL)
                note_str = "; ".join(problems)
                curr_note = TagBuilder.safe_str(ws.cell(row=ws_row, column=corr_idx).value)
                ws.cell(row=ws_row, column=corr_idx, value=TagBuilder.append_note(curr_note, note_str))
                flagged += 1

        if flagged:
            self._info(f"  Flagged {flagged} equipment row(s) with a plant-ref pointing at a mismatched equipment type.")

    # ─────────────────────────────────────────────────────────────────────────
    # Waterside Mapping Guidelines compliance checks — EquipList/rescuedEquip
    # ─────────────────────────────────────────────────────────────────────────

    def _count_points_by_equip_id(self) -> Dict[str, int]:
        """
        Counts PointList + rescuedPoints rows per ``equipId``. Used by
        ``_flag_plant_points_on_equip_sheet`` so the "NO POINTS should be
        mapped under a water Plant" rule is also visible directly on the
        EquipList/rescuedEquip row itself, not only on the point rows
        (see ``PointListProcessor._flag_points_under_plant_equipment``).
        """
        counts: Dict[str, int] = {}
        for sheet_name in (SheetNames.POINT_LIST, SheetNames.RESCUED_POINTS):
            sheet = self._find_sheet(self._wb, sheet_name)
            if not sheet:
                continue
            pdf = self._ws_to_df(self._wb[sheet])
            if pdf.empty:
                continue
            equipid_col = self._find_col(pdf, ["equipId", "EquipId", "equip_id"])
            if not equipid_col:
                continue
            for _, row in pdf.iterrows():
                eqid = TagBuilder.normalize_id(row.get(equipid_col, ""))
                if eqid:
                    counts[eqid] = counts.get(eqid, 0) + 1
        return counts

    def _flag_plant_points_on_equip_sheet(
        self, ws: Worksheet, df: pd.DataFrame, points_by_equip: Dict[str, int]
    ) -> int:
        """
        Mirrors ``PointListProcessor._flag_points_under_plant_equipment``
        onto the equipment side: for every row that's a TRUE dedicated
        Plant object (``TagBuilder.is_dedicated_plant_object`` — excludes
        real physical equipment like Chiller/Boiler/Cooling Tower), flags
        that row's OWN ReviewNotes + highlights 'dis' when any PointList/
        rescuedPoints row references it as its equipId.
        """
        if not points_by_equip or df.empty:
            return 0
        dis_col, type_col, id_col = self._water_system_cols(df)
        if not dis_col or not id_col:
            return 0

        ws_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        corr_col_name = EquipListCols.REVIEW_NOTES
        if corr_col_name in ws_headers:
            corr_idx = ws_headers.index(corr_col_name) + 1
        else:
            corr_idx = len(ws_headers) + 1
            ws.cell(row=1, column=corr_idx, value=corr_col_name)
        dis_idx = ws_headers.index(dis_col) + 1

        flagged = 0
        for pos, (_, row) in enumerate(df.iterrows()):
            dis_val = TagBuilder.safe_str(row.get(dis_col, ""))
            type_val = TagBuilder.safe_str(row.get(type_col, "")) if type_col else ""
            if not TagBuilder.classify_water_system(dis_val, type_val):
                continue
            if not TagBuilder.is_dedicated_plant_object(dis_val, type_val):
                continue
            own_id = TagBuilder.normalize_id(row.get(id_col, ""))
            count = points_by_equip.get(own_id, 0)
            if not count:
                continue
            ws_row = pos + 2
            highlight_cell(ws, ws_row, dis_idx, ACTION_FILL)
            note = (
                f"{count} point(s) in PointList/rescuedPoints are mapped under this Plant-level "
                "equipment — per Waterside Mapping Guidelines, plants should have NO points on "
                "pointList; verify these points' equipment assignment"
            )
            curr_note = TagBuilder.safe_str(ws.cell(row=ws_row, column=corr_idx).value)
            ws.cell(row=ws_row, column=corr_idx, value=TagBuilder.append_note(curr_note, note))
            flagged += 1
        return flagged

    # Guideline-required Plant Ref tag key per category — "Equipment Tags...
    # Plant Ref: Which link the equipment/loops to its plant."
    _PLANT_REF_KEY_BY_CATEGORY: Dict[str, str] = {
        "hotWaterPlant": "hotwaterplantref",
        "chilledWaterPlant": "chilledwaterplantref",
        "condenserWaterPlant": "condenserwaterplantref",
        "steamPlant": "steamplantref",
    }
    # Loop's own required tag set: general water-loop tags + Type-of-Loop +
    # Plant Ref (same Ref key as its matching Plant category above).
    _LOOP_GENERAL_KEYWORDS: Dict[str, Tuple[str, str]] = {
        "hotWaterLoop": ("hot", "water"),
        "chilledWaterLoop": ("chilled", "water"),
        "condenserWaterLoop": ("condenser", "water"),
    }
    _LOOP_PLANT_REF_KEY: Dict[str, str] = {
        "hotWaterLoop": "hotwaterplantref",
        "chilledWaterLoop": "chilledwaterplantref",
        "condenserWaterLoop": "condenserwaterplantref",
    }
    _LOOP_LEVEL_TAG_KEYS: Set[str] = {"plantprimaryloop", "plantsecondaryloop", "planttertiaryloop"}

    @staticmethod
    def _tag_keys_present(tags: List[str]) -> Set[str]:
        keys: Set[str] = set()
        for t in tags:
            key = t.strip().split(":", 1)[0].strip().lower()
            if key:
                keys.add(key)
        return keys

    # BBAI water pump codes (number suffix stripped): HOT_W_P, CHILLED_W_SEC_P, COOL_W_TER_P, …
    _WATER_PUMP_CODE_RE = re.compile(r"^(HOT|CHILLED|COOL)_W(_(SEC|TER|DOM))?_P$", re.IGNORECASE)

    def _add_waterside_pump_tag(self, ws: Worksheet, df: pd.DataFrame) -> int:
        """
        Waterside Mapping Guidelines, Pumps: "Pump Tags … [hvac, hot, pump,
        water]". Adds the 'pump' marker to every water pump row that lacks it:
        a BBAI water pump code (HOT_W_P_01, CHILLED_W_SEC_P_02, …), or an
        asset_type Pump(s) row already tagged 'water'. Refs are untouched.
        """
        fts_col = self._find_col(df, ["fullTagSet", "FullTagSet", "full_tag_set", "fullTagset", "FullTagset", "tags", "Tags", "Full_Tag_Set"])
        dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
        at_col = self._find_col(df, ["asset_type", "assetType"])
        if not fts_col or not dis_col or df.empty:
            return 0
        ws_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        if fts_col not in ws_headers:
            return 0
        fts_idx = ws_headers.index(fts_col) + 1
        corr_name = EquipListCols.REVIEW_NOTES
        if corr_name in ws_headers:
            corr_idx = ws_headers.index(corr_name) + 1
        else:
            corr_idx = len(ws_headers) + 1
            ws.cell(row=1, column=corr_idx, value=corr_name)

        added = 0
        for pos, (_, row) in enumerate(df.iterrows()):
            dis_val = TagBuilder.safe_str(row.get(dis_col, "")).strip()
            code = re.sub(r"(?:_\d+)+$", "", dis_val)
            tags = TagBuilder.split_tags(TagBuilder.safe_str(row.get(fts_col, "")))
            keys = self._tag_keys_present(tags)
            asset = TagBuilder.safe_str(row.get(at_col, "")).strip().lower() if at_col else ""
            is_water_pump = bool(self._WATER_PUMP_CODE_RE.match(code)) or (
                asset in ("pump", "pumps") and "water" in keys
            )
            if not is_water_pump or "pump" in keys:
                continue
            ws_row = pos + 2
            ws.cell(row=ws_row, column=fts_idx, value=",".join(TagBuilder.dedupe_tags(tags + ["pump"])))
            highlight_cell(ws, ws_row, fts_idx, CHANGED_FILL)
            note = "'pump' tag added — per Waterside Mapping Guidelines, pump tags are [hvac, <water side>, pump, water]"
            cur = TagBuilder.safe_str(ws.cell(row=ws_row, column=corr_idx).value)
            ws.cell(row=ws_row, column=corr_idx, value=TagBuilder.append_note(cur, note))
            added += 1
        return added

    def _flag_waterside_required_tags(self, ws: Worksheet, df: pd.DataFrame) -> int:
        """
        Flags equipment rows whose role (detected via the shared
        ``TagBuilder.classify_water_system`` classifier) is missing one of
        the Waterside Mapping Guidelines' explicitly REQUIRED tags for that
        role:
          - Real Plant-category equipment (Chiller/Boiler/Cooling Tower —
            NOT the dedicated Plant object itself) must carry a Plant Ref
            tag (hotWaterPlantRef/chilledWaterPlantRef/
            condenserWaterPlantRef) for each matched category.
          - Loop equipment must carry: the general water-loop Haystack tags
            (e.g. hot+water), a Type-of-Loop level tag, and a Plant Ref tag.
        Review-only (ReviewNotes + highlight) — never rewrites fullTagSet,
        since the correct target id/tag can't be safely guessed here.
        """
        fts_col = self._find_col(df, ["fullTagSet", "FullTagSet", "full_tag_set", "fullTagset", "FullTagset", "tags", "Tags", "Full_Tag_Set"])
        dis_col, type_col, id_col = self._water_system_cols(df)
        if not fts_col or not dis_col or df.empty:
            return 0

        ws_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        try:
            fts_ws_idx = ws_headers.index(fts_col) + 1
        except ValueError:
            return 0
        corr_col_name = EquipListCols.REVIEW_NOTES
        if corr_col_name in ws_headers:
            corr_idx = ws_headers.index(corr_col_name) + 1
        else:
            corr_idx = len(ws_headers) + 1
            ws.cell(row=1, column=corr_idx, value=corr_col_name)

        flagged = 0
        for pos, (_, row) in enumerate(df.iterrows()):
            dis_val = TagBuilder.safe_str(row.get(dis_col, ""))
            type_val = TagBuilder.safe_str(row.get(type_col, "")) if type_col else ""
            categories = TagBuilder.classify_water_system(dis_val, type_val)
            if not categories:
                continue
            existing_fts = TagBuilder.safe_str(row.get(fts_col, ""))
            tag_keys = self._tag_keys_present(TagBuilder.split_tags(existing_fts))
            is_dedicated_plant = TagBuilder.is_dedicated_plant_object(dis_val, type_val)
            problems: List[str] = []

            for category in categories:
                if category.endswith("Plant"):
                    if is_dedicated_plant:
                        continue
                    ref_key = self._PLANT_REF_KEY_BY_CATEGORY.get(category)
                    if ref_key and ref_key not in tag_keys:
                        problems.append(
                            f"missing required '{ref_key}' tag — per Waterside Mapping "
                            f"Guidelines, {category} equipment must link to its plant"
                        )
                elif category.endswith("Loop"):
                    keywords = self._LOOP_GENERAL_KEYWORDS.get(category, ())
                    if keywords and not all(k in tag_keys for k in keywords):
                        problems.append(
                            "missing required water-loop Haystack tags (e.g. "
                            f"{'+'.join(keywords)}) — per Waterside Mapping Guidelines"
                        )
                    if not (tag_keys & self._LOOP_LEVEL_TAG_KEYS):
                        problems.append(
                            "missing a Type-of-Loop tag (plantPrimaryLoop/plantSecondaryLoop/"
                            "plantTertiaryLoop) — per Waterside Mapping Guidelines"
                        )
                    ref_key = self._LOOP_PLANT_REF_KEY.get(category)
                    if ref_key and ref_key not in tag_keys:
                        problems.append(
                            f"missing required '{ref_key}' tag linking this loop to its plant "
                            "— per Waterside Mapping Guidelines"
                        )

            if problems:
                ws_row = pos + 2
                highlight_cell(ws, ws_row, fts_ws_idx, VERIFY_FILL)
                note_str = "; ".join(dict.fromkeys(problems))
                curr_note = TagBuilder.safe_str(ws.cell(row=ws_row, column=corr_idx).value)
                ws.cell(row=ws_row, column=corr_idx, value=TagBuilder.append_note(curr_note, note_str))
                flagged += 1

        return flagged

    def _get_covered_equipment_ids(self, equip_df: Optional[pd.DataFrame] = None) -> Set[str]:
        """
        Return the lower-cased set of Discovery ``equipmentId`` GUIDs that are
        already linked to an EquipList row, derived from:
          1. PointList's ``controllerId`` column (the raw Discovery
             equipmentId each point's equipment was resolved from), and
          2. EquipList's OWN ``controllerId`` column, when present.

        Source 2 is required on its own — relying only on PointList misses
        equipment that has a controllerId already recorded directly on its
        EquipList row but little/no PointList rows of its own (e.g. a pump
        with mostly equipment-level tags), which would otherwise get
        wrongly re-detected as "missing" and re-rescued as a near-duplicate
        row (e.g. existing id 34 'HOT_W_P_05' re-added as a NEW id 35
        'HOT_W_P_06' for the exact same controllerId).
        """
        covered: Set[str] = set()

        pl_sheet = self._find_sheet(self._wb, SheetNames.POINT_LIST)
        if pl_sheet:
            pl_df = self._ws_to_df(self._wb[pl_sheet])
            if not pl_df.empty:
                ctrl_col = self._find_col(pl_df, ["controllerId", "ControllerId", "controller_id"])
                if ctrl_col:
                    covered |= {
                        TagBuilder.safe_str(v).lower()
                        for v in pl_df[ctrl_col]
                        if TagBuilder.safe_str(v)
                    }

        if equip_df is not None and not equip_df.empty:
            eq_ctrl_col = self._find_col(equip_df, ["controllerId", "ControllerId", "controller_id"])
            if eq_ctrl_col:
                covered |= {
                    TagBuilder.safe_str(v).lower()
                    for v in equip_df[eq_ctrl_col]
                    if TagBuilder.safe_str(v)
                }

        return covered

    def _get_next_id(self, equip_df: pd.DataFrame) -> int:
        """Next sequential integer id, continuing EquipList's own 'id' numbering."""
        id_col = self._find_col(equip_df, ["id", "Id", "ID"])
        if not id_col:
            return 1
        max_id = 0
        for val in equip_df[id_col]:
            try:
                max_id = max(max_id, int(val))
            except (TypeError, ValueError):
                continue
        return max_id + 1

    def _merge_dl_cws_chilled_w_duplicates(
        self, missing_rows: List[Dict[str, Any]], rescued_cols: List[str]
    ) -> Tuple[List[Dict[str, Any]], Dict[str, str]]:
        """
        Project-specific: a 'DL'-typed (Distribution Loop) and a 'CWS'-typed
        equipment that BOTH resolve to the singleton 'CHILLED_W' name
        represent the SAME physical chilled-water loop exposed as two
        separate Discovery objects — writing both would be a real,
        Haystack-invalid duplicate-named rescuedEquip row. The DL-typed row
        is kept (its controllerId/id survive); any CWS-typed row(s) with the
        same resolved name are removed from *missing_rows* and their raw
        controllerId is returned in the redirect map (old -> surviving DL
        controllerId) so the caller can repoint their rescuedPoints rows.
        Per explicit user confirmation, BOTH controllerIds are preserved —
        the CWS one isn't discarded, just recorded in a ReviewNotes note and
        used to redirect its points, never silently dropped.
        """
        empty_df = pd.DataFrame(columns=rescued_cols)
        type_col = self._find_col(empty_df, ["equipment_type", "asset_type", "equipmentType"])
        dis_col  = self._find_col(empty_df, EquipListCols.EQUIP_ALTS)
        ctrl_col = self._find_col(empty_df, ["controllerId", "controller_id", "ControllerId"])
        corr_col_name = EquipListCols.REVIEW_NOTES
        if not (type_col and dis_col and ctrl_col):
            return missing_rows, {}

        def _is_type(row: Dict[str, Any], target: str) -> bool:
            return TagBuilder._normalize_for_match(TagBuilder.safe_str(row.get(type_col, ""))) == target

        def _is_chilled_w(row: Dict[str, Any]) -> bool:
            return TagBuilder.safe_str(row.get(dis_col, "")).upper() == "CHILLED_W"

        dl_rows  = [r for r in missing_rows if _is_type(r, "dl") and _is_chilled_w(r)]
        cws_rows = [r for r in missing_rows if _is_type(r, "cws") and _is_chilled_w(r)]
        if not dl_rows or not cws_rows:
            return missing_rows, {}
        if len(dl_rows) > 1:
            self._warn(
                "Multiple DL-typed 'CHILLED_W' equipment found — skipping "
                "DL/CWS merge (ambiguous which one should survive)."
            )
            return missing_rows, {}

        primary = dl_rows[0]
        primary_ctrl = TagBuilder.safe_str(primary.get(ctrl_col, ""))
        redirect_map: Dict[str, str] = {}
        merged_ctrl_ids: List[str] = []
        for cws_row in cws_rows:
            cws_ctrl = TagBuilder.safe_str(cws_row.get(ctrl_col, ""))
            if cws_ctrl and primary_ctrl:
                redirect_map[cws_ctrl.lower()] = primary_ctrl
                merged_ctrl_ids.append(cws_ctrl)
            missing_rows.remove(cws_row)

        if merged_ctrl_ids:
            note = (
                f"merged equipmentType=CWS controllerId(s) [{', '.join(merged_ctrl_ids)}] "
                "into this CHILLED_W entry — same loop, both controllerIds kept/redirected"
            )
            primary[corr_col_name] = TagBuilder.append_note(primary.get(corr_col_name, ""), note)
            self._info(f"  Merged {len(merged_ctrl_ids)} CWS-typed 'CHILLED_W' equipment into the DL-typed entry.")
        return missing_rows, redirect_map

    def _redirect_points_controller_ids(self, redirect_map: Dict[str, str], sheet_name: str) -> int:
        """
        Rewrites *sheet_name*'s 'controllerId' cells per *redirect_map*
        ({old_controllerId.lower(): new_controllerId}) — used when two
        Discovery equipment are merged into one rescuedEquip row (see
        ``_merge_dl_cws_chilled_w_duplicates``), so points originally tied
        to the merged-away controllerId still join correctly to the
        surviving equipment's id via the normal controllerId-based backfill.
        Called for BOTH PointList and rescuedPoints — a DL/CWS point can end
        up in either sheet depending on whether it was already mapped.
        """
        if not redirect_map:
            return 0
        sheet = self._find_sheet(self._wb, sheet_name)
        if not sheet:
            return 0
        ws = self._wb[sheet]
        df = self._ws_to_df(ws)
        if df.empty:
            return 0
        ctrl_col = self._find_col(df, ["controllerId"])
        if not ctrl_col:
            return 0
        headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        try:
            ctrl_idx = headers.index(ctrl_col) + 1
        except ValueError:
            return 0

        changed = 0
        for pos, (_, row) in enumerate(df.iterrows()):
            cur = TagBuilder.safe_str(row.get(ctrl_col, ""))
            new_val = redirect_map.get(cur.lower())
            if new_val:
                ws.cell(row=pos + 2, column=ctrl_idx, value=new_val)
                changed += 1
        return changed

    # BB Equip Abbreviation codes (number suffix stripped) per side.
    _AIRSIDE_CODES: Set[str] = {
        "AHU", "RTU", "MAU", "FAHU", "DOAS", "ACU", "CRAC", "HP", "WSHP", "VAV", "CAV", "FPB",
        "FCU", "UV", "ZD", "CHILLED_BEAM", "AIR_HEAT", "SLAB_HEAT", "EXHAUST_FAN", "RET_FAN",
        "OUT_FAN", "OUTFAN", "STRAT_FAN", "SUP_FAN", "VFD", "HDFR", "ERV", "HRV", "ROOM", "FLR_CTRL",
        "FLR_SENSOR", "AHU_ERV",
    }
    _WATERSIDE_RE = re.compile(
        r"^(?:HOT_W|CHILLED_W|CHIILLED_W|COOL_W|CONDITIONED_W|CONDTIONED_W|GEO_W|STM|TANK|"
        r"BOILER|CHILLER|CT|HEAT_EXCH|BYPASS_VLV|WPU|FLUID_COOLER)(?:_|$)|_PLANT$|_W_P$"
    )

    @classmethod
    def _equip_side_rank(cls, dis: str) -> int:
        """0 = airside, 1 = waterside, 2 = everything else (meters, lighting, BBAI, …)."""
        code = re.sub(r"(?:_\d+)+$", "", (dis or "").strip().upper())
        if code in cls._AIRSIDE_CODES or any(code.startswith(c + "_") for c in cls._AIRSIDE_CODES):
            return 0
        if cls._WATERSIDE_RE.search(code):
            return 1
        return 2

    # Water system codes as used in flat_Name_Convention 'assetType'.
    _WATER_SYSTEM_TYPE_BY_SIDE: Dict[str, str] = {
        "HOT": "HHWS", "CHILLED": "CHWS", "CHIILLED": "CHWS", "COOL": "CDWS", "CONDITIONED": "CNWS",
    }
    _WATER_LOOP_DIS_RE = re.compile(
        r"^(HOT|CHILLED|CHIILLED|COOL|CONDITIONED)_W(?:_(?:SEC|TER))?(?:_\d+)?$", re.IGNORECASE
    )
    _WATER_PLANT_DIS_RE = re.compile(
        r"^(HOT|CHILLED|CHIILLED|COOL|CONDITIONED)_WATER_PLANT(?:_\d+)?$", re.IGNORECASE
    )

    # BB codes used in names that differ from the Equipment Master key.
    _EM_CODE_ALIASES: Dict[str, str] = {"OUTFAN": "OUT_FAN", "UV": "FCU", "AHU_ERV": "AHU"}

    def _equipment_master_essential(self) -> Dict[str, str]:
        """``{BB code: raw essential tag string}`` from Equipment Master."""
        em = self._equip_master_df
        if em is None or em.empty or FlatNameConvention.EQUIP_TAGS_COL not in em.columns:
            return {}
        type_col = self._find_col(em, FlatNameConvention.EQUIP_TYPE_ALTS)
        if not type_col:
            return {}
        out: Dict[str, str] = {}
        for _, r in em.iterrows():
            code = TagBuilder.safe_str(r.get(type_col, "")).upper()
            tags = TagBuilder.safe_str(r.get(FlatNameConvention.EQUIP_TAGS_COL, ""))
            if code and tags and re.fullmatch(r"[A-Z_]+", code):
                out[code] = tags
        return out

    def _verify_equipment_master_tags(self) -> int:
        """
        For every NON-waterside equipment row (EquipList + rescuedEquip) whose
        dis carries a BB code found in Equipment Master, add the essential
        MARKER tags that are missing (e.g. 'equip', 'radiantEquip', 'rooftop').
        Not added: Ref tags (a bare Ref has no target — refs are resolved by
        their own steps), and '[a, b]' choice groups (a missing choice of
        markers is only noted). Waterside rows are skipped entirely. Raw-name
        equipment (no BB code) is left for the user to rename first.
        """
        essential = self._equipment_master_essential()
        if not essential:
            return 0
        keys = sorted(essential, key=len, reverse=True)
        wb_points, disc_points = self._point_texts_by_equip()
        changed = 0
        for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
            actual = self._find_sheet(self._wb, sheet_name)
            if not actual:
                continue
            ws = self._wb[actual]
            headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
            hdr_df = pd.DataFrame(columns=[str(h) if h is not None else "" for h in headers])
            dis_col = self._find_col(hdr_df, EquipListCols.EQUIP_ALTS)
            fts_col = self._find_col(hdr_df, ["fullTagSet", "FullTagSet", "fullTagset", "Fulltagset", "full_tag_set"])
            notes_col = self._find_col(hdr_df, [EquipListCols.REVIEW_NOTES])
            if not dis_col or not fts_col:
                continue
            dis_idx, fts_idx = headers.index(dis_col) + 1, headers.index(fts_col) + 1
            if not notes_col:
                notes_col = EquipListCols.REVIEW_NOTES
                ws.cell(row=1, column=len(headers) + 1, value=notes_col)
                headers.append(notes_col)
            notes_idx = headers.index(notes_col) + 1
            for r in range(2, ws.max_row + 1):
                dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_idx).value)
                if not dis or self._equip_side_rank(dis) == 1:
                    continue  # waterside: own rules
                code = re.sub(r"(?:_\d+)+$", "", dis.upper())
                code = self._EM_CODE_ALIASES.get(code, code)
                key = code if code in essential else next(
                    (k for k in keys if code.startswith(k + "_")), ""
                )
                if not key:
                    continue
                current = TagBuilder.split_tags(TagBuilder.safe_str(ws.cell(row=r, column=fts_idx).value))
                have = {t.split(":", 1)[0].strip().lower() for t in current}
                missing: List[str] = []
                choices: List[str] = []
                for tag in TagBuilder.split_tags(essential[key]):
                    tag = tag.strip()
                    if tag.startswith("["):
                        members = [m.strip() for m in tag.strip("[] ").split(",") if m.strip()]
                        # marker-only groups ('submeterOf' is a ref; '(hot, water)'
                        # tuples are waterside and skipped with their rows)
                        members = [m for m in members if not re.search(r"(?i)(ref|of)$", m)]
                        bracket = "[" + ", ".join(members) + "]"
                        if len(members) < 2 or "(" in tag or {m.lower() for m in members} & have \
                                or bracket.lower() in {t.strip().lower() for t in current}:
                            continue
                        choices.append(members)
                        continue
                    if not tag or tag.lower().endswith("ref") or tag.lower() in have:
                        continue
                    missing.append(tag)
                    have.add(tag.lower())
                if not missing and not choices:
                    continue
                notes = []
                unresolved = False
                if choices:
                    pts = self._points_for_equip_row(ws, headers, r, wb_points, disc_points)
                    for members in choices:
                        pick, evidence = self._choose_marker_from_points(members, pts)
                        if pick:
                            missing.append(pick)
                            notes.append(
                                f"Equipment Master ({key}) one of [{', '.join(members)}]: chose '{pick}' "
                                f"from point '{evidence}' — verify"
                            )
                        else:
                            missing.append("[" + ", ".join(members) + "]")
                            unresolved = True
                            notes.append(
                                f"CHOOSE ONE: Equipment Master ({key}) requires one of "
                                f"[{', '.join(members)}] — points don't decide it; keep the right one, "
                                "delete the others"
                            )
                if missing:
                    text = ",".join(TagBuilder.dedupe_tags(current + missing))
                    ws.cell(row=r, column=fts_idx).value = (
                        build_bracket_rich_text(text, bracket_color="FFD700") if "[" in text else text
                    )
                    highlight_cell(ws, r, fts_idx, ORANGE_FILL if unresolved else CHANGED_FILL)
                    chosen = {m for c in choices for m in c}
                    plain = [m for m in missing if not m.startswith("[") and m not in chosen]
                    if plain:
                        notes.insert(0, f"added Equipment Master ({key}) essential tag(s): {', '.join(plain)}")
                cell = ws.cell(row=r, column=notes_idx)
                cell.value = TagBuilder.append_note(TagBuilder.safe_str(cell.value), "; ".join(notes))
                changed += 1
        return changed

    def _point_texts_by_equip(self) -> Tuple[Dict[str, List[str]], Dict[str, List[str]]]:
        """
        ``({equipId: [point dis …]}, {Discovery equipmentId.lower(): [point names …]})``
        from PointList / rescuedPoints and the Discovery CSV.
        """
        wb_points: Dict[str, List[str]] = {}
        for sheet_name in (SheetNames.POINT_LIST, SheetNames.RESCUED_POINTS):
            actual = self._find_sheet(self._wb, sheet_name)
            if not actual:
                continue
            df = self._ws_to_df(self._wb[actual])
            eid_col = self._find_col(df, ["equipId", "EquipId", "equip_id"])
            dis_col = self._find_col(df, ["dis", "Dis", "DIS"])
            if df.empty or not eid_col or not dis_col:
                continue
            for e, d in df[[eid_col, dis_col]].itertuples(index=False):
                e, d = TagBuilder.normalize_id(e), TagBuilder.safe_str(d)
                if e and d:
                    wb_points.setdefault(e, []).append(d)
        disc_points: Dict[str, List[str]] = {}
        disc = self._discovery_df
        if disc is not None and not disc.empty:
            eid_col = self._find_col(disc, [DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id"])
            name_cols = [c for c in (
                self._find_col(disc, DiscoveryCols.TIS_ALTS),
                self._find_col(disc, ["sourceDisplayName"]),
                self._find_col(disc, ["bbaiPointName"]),
            ) if c]
            if eid_col and name_cols:
                for _, r in disc[[eid_col] + name_cols].iterrows():
                    e = TagBuilder.safe_str(r.get(eid_col, "")).lower()
                    for c in name_cols:
                        v = TagBuilder.safe_str(r.get(c, ""))
                        if e and v:
                            disc_points.setdefault(e, []).append(v)
        return wb_points, disc_points

    def _points_for_equip_row(
        self, ws: Worksheet, headers: list, r: int,
        wb_points: Dict[str, List[str]], disc_points: Dict[str, List[str]],
    ) -> List[str]:
        hdr_df = pd.DataFrame(columns=[str(h) if h is not None else "" for h in headers])
        id_col = self._find_col(hdr_df, ["id", "Id", "ID"])
        ctrl_col = self._find_col(hdr_df, ["controllerId", "ControllerId", "controller_id"])
        eid = TagBuilder.normalize_id(ws.cell(row=r, column=headers.index(id_col) + 1).value) if id_col else ""
        ctrl = TagBuilder.safe_str(ws.cell(row=r, column=headers.index(ctrl_col) + 1).value).lower() if ctrl_col else ""
        return list(wb_points.get(eid, [])) + list(disc_points.get(ctrl, []))

    @staticmethod
    def _choose_marker_from_points(members: List[str], points: List[str]) -> Tuple[str, str]:
        """
        Pick the one marker of a choice group the equipment's points support:
        each candidate's own camelCase words (minus words shared by every
        candidate, e.g. 'meter') are matched as whole words in the point names.
        Returns ``(tag, point)`` for a single clear winner, else ``('', '')``.
        """
        if not points:
            return "", ""
        words = {m: {w for w in TagBuilder.split_camel_words(m) if len(w) >= 3} for m in members}
        best: Dict[str, Tuple[int, str]] = {}
        for m, ws_ in words.items():
            others = [w for o, ow in words.items() if o != m for w in ow]
            # distinctive words only: not shared with / contained in another
            # candidate ('meter' of siteMeter is inside 'submeter')
            own = {w for w in ws_ if not any(w in ow for ow in others)}
            if not own:
                continue
            for p in points:
                parts = p.split("-")
                name = parts[2] if len(parts) >= 4 else p  # point part of '<dev>-<equip>-<POINT>-<type>-<unit>'
                text = re.sub(r"[_\-/:()%.,]+", " ", name.lower())
                score = sum(1 for w in own if re.search(rf"\b{re.escape(w)}", text))
                if score > best.get(m, (0, ""))[0]:
                    best[m] = (score, p)
        if not best:
            return "", ""
        ranked = sorted(best.items(), key=lambda kv: -kv[1][0])
        if len(ranked) > 1 and ranked[0][1][0] == ranked[1][1][0]:
            return "", ""  # tie — not decided by points
        return ranked[0][0], ranked[0][1][1]

    def _standardize_water_system_types(self) -> int:
        """
        Water loops (HOT_W[_SEC|_TER][_NN], CHILLED_W…, COOL_W…, CONDITIONED_W…)
        get asset_type AND equipment_type = HHWS / CHWS / CDWS / CNWS (the
        flat_Name_Convention 'assetType' codes); point-less plant rows keep
        asset_type 'dummy' and get the system code as equipment_type.
        Changed cells are highlighted light green and noted in ReviewNotes.
        """
        changed = 0
        for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
            actual = self._find_sheet(self._wb, sheet_name)
            if not actual:
                continue
            ws = self._wb[actual]
            headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
            hdr_df = pd.DataFrame(columns=[str(h) if h is not None else "" for h in headers])
            dis_col = self._find_col(hdr_df, EquipListCols.EQUIP_ALTS)
            if not dis_col:
                continue
            dis_idx = headers.index(dis_col) + 1
            asset_col = self._find_col(hdr_df, ["asset_type", "assetType", "AssetType"])
            etype_col = self._find_col(hdr_df, ["equipment_type", "equipmentType", "EquipmentType"])
            notes_col = self._find_col(hdr_df, [EquipListCols.REVIEW_NOTES])
            for r in range(2, ws.max_row + 1):
                dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_idx).value)
                m_loop = self._WATER_LOOP_DIS_RE.match(dis)
                m_plant = None if m_loop else self._WATER_PLANT_DIS_RE.match(dis)
                m = m_loop or m_plant
                if not m:
                    continue
                code = self._WATER_SYSTEM_TYPE_BY_SIDE[m.group(1).upper()]
                targets = []
                if asset_col:
                    targets.append((asset_col, "dummy" if m_plant else code))
                if etype_col:
                    targets.append((etype_col, code))
                fixes = []
                for col, want in targets:
                    cidx = headers.index(col) + 1
                    cur = TagBuilder.safe_str(ws.cell(row=r, column=cidx).value)
                    if m_plant and col == asset_col and cur:
                        continue  # keep whatever the plant row already uses (e.g. 'dummy')
                    if cur != want:
                        ws.cell(row=r, column=cidx).value = want
                        highlight_cell(ws, r, cidx, CHANGED_FILL)
                        fixes.append(f"{col} '{cur or '(blank)'}' -> '{want}'")
                if fixes:
                    changed += 1
                    if notes_col:
                        nidx = headers.index(notes_col) + 1
                        cell = ws.cell(row=r, column=nidx)
                        cell.value = TagBuilder.append_note(
                            TagBuilder.safe_str(cell.value),
                            "water system type per flat_Name_Convention assetType: " + ", ".join(fixes),
                        )
        return changed

    def _equip_master_tags(self, code: str) -> str:
        """Equipment Master 'Haystack Essential Equipment Level Tags' for a BB code, normalised."""
        em = self._equip_master_df
        if em is None or em.empty or FlatNameConvention.EQUIP_TAGS_COL not in em.columns:
            return ""
        type_col = self._find_col(em, FlatNameConvention.EQUIP_TYPE_ALTS)
        if not type_col:
            return ""
        for _, r in em.iterrows():
            if TagBuilder.safe_str(r.get(type_col, "")).upper() == code.upper():
                raw = TagBuilder.safe_str(r.get(FlatNameConvention.EQUIP_TAGS_COL, ""))
                return ",".join(TagBuilder.dedupe_tags(TagBuilder.split_tags(raw)))
        return ""

    def _report_blank_equip_ids(self) -> int:
        """Safety net: every rescued point must have an equipId — flag any that don't."""
        sheet = self._find_sheet(self._wb, SheetNames.RESCUED_POINTS)
        if not sheet:
            return 0
        ws = self._wb[sheet]
        headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        if "equipId" not in headers:
            return 0
        eq_idx = headers.index("equipId") + 1
        ctrl_idx = headers.index("controllerId") + 1 if "controllerId" in headers else None
        blank_ctrls: List[str] = []
        for r in range(2, ws.max_row + 1):
            if TagBuilder.safe_str(ws.cell(row=r, column=eq_idx).value):
                continue
            if ctrl_idx and not TagBuilder.safe_str(ws.cell(row=r, column=ctrl_idx).value) and \
                    not any(TagBuilder.safe_str(c.value) for c in ws[r]):
                continue  # empty row
            highlight_cell(ws, r, eq_idx, RED_FILL)
            blank_ctrls.append(TagBuilder.safe_str(ws.cell(row=r, column=ctrl_idx).value) if ctrl_idx else f"row {r}")
        if blank_ctrls:
            uniq = list(dict.fromkeys(blank_ctrls))
            self._warn(
                f"  {len(blank_ctrls)} rescued point(s) still have no equipId (red cells in rescuedPoints) — "
                f"controllerId(s): {', '.join(uniq[:10])}{' …' if len(uniq) > 10 else ''}"
            )
        else:
            self._info("  Every rescued point has an equipId.")
        return len(blank_ctrls)

    def _point_group_equip_ids(
        self, pg_targets: Dict[str, Any], rescued_df: pd.DataFrame, equip_df: pd.DataFrame,
    ) -> Dict[str, str]:
        """
        ``{point-group equipmentId: equipment row id}`` for objects attached to
        an existing unit or merged into an equipment created from another
        point-group object — fed to the rescuedPoints equipId backfill.
        """
        ctrl_to_id: Dict[str, str] = {}
        for df in (equip_df, rescued_df):
            if df is None or df.empty:
                continue
            c_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            i_col = self._find_col(df, ["id", "Id", "ID"])
            if c_col and i_col:
                for _, r in df.iterrows():
                    c = TagBuilder.safe_str(r.get(c_col, "")).lower()
                    i = TagBuilder.normalize_id(r.get(i_col, ""))
                    if c and i:
                        ctrl_to_id.setdefault(c, i)
        dis_to_id: Dict[str, str] = {}
        for df in (equip_df, rescued_df):
            if df is None or df.empty:
                continue
            d_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            i_col = self._find_col(df, ["id", "Id", "ID"])
            if d_col and i_col:
                for _, r in df.iterrows():
                    d = TagBuilder.safe_str(r.get(d_col, "")).lower()
                    i = TagBuilder.normalize_id(r.get(i_col, ""))
                    if d and i:
                        dis_to_id.setdefault(d, i)
        out: Dict[str, str] = {}
        for pg_id, dec in pg_targets.items():
            target = (
                dec.equip_list_id
                or ctrl_to_id.get((dec.target_disc_id or "").lower(), "")
                or dis_to_id.get(self._point_group_plan.equip_name(dec, self._new_equip_namer).lower(), "")
            )
            if target:
                out[pg_id] = target
        return out

    def _flag_point_group_points(self, point_group_ids: Dict[str, str]) -> int:
        """
        rescuedPoints rows whose controllerId is a Discovery point-group
        container (BinaryPoints/Points/...) that was NOT rescued as equipment:
        they have no equipment row, so their equipId stays blank and the equip
        segment of their dis is only a placeholder. Never re-assigned
        automatically (the owning equipment can't be inferred safely) —
        highlighted orange with a ValidationNotes instruction instead.
        """
        if not point_group_ids:
            return 0
        sheet = self._find_sheet(self._wb, SheetNames.RESCUED_POINTS)
        if not sheet:
            return 0
        ws = self._wb[sheet]
        df = self._ws_to_df(ws)
        ctrl_col = self._find_col(df, ["controllerId"])
        dis_col = self._find_col(df, ["dis", "Dis", "DIS"])
        if df.empty or not ctrl_col:
            return 0
        headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        notes_name = "ValidationNotes"
        if notes_name in headers:
            notes_idx = headers.index(notes_name) + 1
        else:
            notes_idx = len(headers) + 1
            ws.cell(row=1, column=notes_idx, value=notes_name)
        ids = {k.lower(): v for k, v in point_group_ids.items()}
        site_equip = self._site_equipment_for_orphans()
        disc_points = self._discovery_point_names_by_equip(set(ids))

        flagged = 0
        per_category: Dict[str, int] = {}
        for pos, (_, row) in enumerate(df.iterrows()):
            ctrl = TagBuilder.safe_str(row.get(ctrl_col, "")).lower()
            src = ids.get(ctrl)
            if not src:
                continue
            obj_name = src.rsplit(" (", 1)[0]
            category, fill, advice = self._classify_orphan_point(
                obj_name, disc_points.get(ctrl, []), site_equip,
            )
            dis_val = TagBuilder.safe_str(row.get(dis_col, "")) if dis_col else ""
            pkey = dis_val.split("-")[2] if dis_val.count("-") >= 4 else ""
            generic = [p for p in disc_points.get(ctrl, []) if p.strip().lower() in self._GENERIC_POINT_NAMES]
            if generic and not pkey:
                advice += (
                    f" No standard point name: its only point is a generic '{generic[0]}' with no "
                    "master_dictionary/flat_Name_Convention match — name it manually or delete it."
                )
            r = pos + 2
            cell = ws.cell(row=r, column=notes_idx)
            cell.value = TagBuilder.append_note(
                TagBuilder.safe_str(cell.value),
                f"ORPHAN POINT [{category}]: from Discovery point-group object '{src}' (not an "
                f"equipment) — no equipId. {advice}",
            )
            highlight_row(ws, r, fill)
            per_category[category] = per_category.get(category, 0) + 1
            flagged += 1
        if per_category:
            self._info(
                "  Orphan point-group points by category: "
                + ", ".join(f"{k}={v}" for k, v in sorted(per_category.items()))
            )
        return flagged

    # ── Orphan point classification (site-specific suggestions) ──────────────
    # Colour legend (rescuedPoints row fill):
    _ORPHAN_FILLS: Dict[str, PatternFill] = {
        "WATERSIDE": solid_fill("BDD7EE"),    # light blue  — belongs to a water system/pump
        "AIRSIDE": solid_fill("F8CBAD"),      # peach       — belongs to an AHU/RTU/VAV/space
        "BBAI_CONTROL": solid_fill("D9C3E9"), # lavender    — BBAI/override/global control
        "NON_HVAC": solid_fill("D9D9D9"),     # grey        — lighting/security, delete candidate
        "UNKNOWN": ORANGE_FILL,               # orange      — no clue, manual review
    }
    _NON_HVAC_RE = re.compile(
        r"light|lighting|lamp|security|door|parking|sign(age)?\b|irrigation|camera|cctv|elevator|lift\b|fire",
        re.IGNORECASE,
    )
    _BBAI_CTRL_RE = re.compile(r"trane\s*ai|bbai|override|lock\s*out|lockout|global|master|schedule", re.IGNORECASE)
    _WATER_RE = re.compile(r"pump|boiler|chiller|tower|circulator|hwp|chwp|cwp|(?<![a-z])(hw|chw|cw|hhw)(?![a-z])", re.IGNORECASE)
    _AIR_RE = re.compile(r"space|zone|room|pressure|duct|static|supply air|return air|damper|fan|ahu|rtu|vav|fcu|mau|doas", re.IGNORECASE)
    _GENERIC_POINT_NAMES: Set[str] = {"present value", "value", "binary value", "analog value", "multistate value", "status"}
    _NAME_STOPWORDS: Set[str] = {
        "uc400", "uc600", "uc210", "sc", "symbio", "tracer", "point", "points", "set", "setpoint", "status",
        "control", "source", "the", "of", "and", "new", "old", "value", "cmd", "command", "enable", "on", "off",
    }

    @classmethod
    def _name_tokens(cls, text: str) -> Set[str]:
        return {
            t for t in re.split(r"[^a-z0-9]+", (text or "").lower())
            if t and not t.isdigit() and len(t) > 1 and t not in cls._NAME_STOPWORDS
        }

    def _site_equipment_for_orphans(self) -> List[Dict[str, str]]:
        """Every EquipList/rescuedEquip row of THIS site: id, dis, type, Discovery name."""
        disc_name: Dict[str, str] = {}
        disc = self._discovery_df
        if disc is not None and not disc.empty:
            eid_col = self._find_col(disc, [DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id"])
            n_col = self._find_col(disc, DiscoveryCols.EQUIP_ALTS)
            if eid_col and n_col:
                for e, n in disc[[eid_col, n_col]].drop_duplicates().itertuples(index=False):
                    disc_name.setdefault(TagBuilder.safe_str(e).lower(), TagBuilder.safe_str(n))
        out: List[Dict[str, str]] = []
        for sheet_name in (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP):
            actual = self._find_sheet(self._wb, sheet_name)
            if not actual:
                continue
            df = self._ws_to_df(self._wb[actual])
            if df.empty:
                continue
            dis_c = self._find_col(df, EquipListCols.EQUIP_ALTS)
            id_c = self._find_col(df, ["id", "Id", "ID"])
            type_c = self._find_col(df, ["asset_type", "assetType", "equipment_type", "equipmentType"])
            ctrl_c = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            if not dis_c or not id_c:
                continue
            for _, r in df.iterrows():
                ctrl = TagBuilder.safe_str(r.get(ctrl_c, "")).lower() if ctrl_c else ""
                out.append({
                    "id": TagBuilder.normalize_id(r.get(id_c, "")),
                    "dis": TagBuilder.safe_str(r.get(dis_c, "")),
                    "type": TagBuilder.safe_str(r.get(type_c, "")) if type_c else "",
                    "name": disc_name.get(ctrl, ""),
                })
        return [e for e in out if e["id"] and e["dis"]]

    def _discovery_point_names_by_equip(self, equip_ids: Set[str]) -> Dict[str, List[str]]:
        disc = self._discovery_df
        out: Dict[str, List[str]] = {}
        if disc is None or disc.empty:
            return out
        eid_col = self._find_col(disc, [DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id"])
        p_col = self._find_col(disc, DiscoveryCols.TIS_ALTS)
        if not eid_col or not p_col:
            return out
        for e, p in disc[[eid_col, p_col]].itertuples(index=False):
            k = TagBuilder.safe_str(e).lower()
            if k in equip_ids:
                v = TagBuilder.safe_str(p)
                if v and v not in out.setdefault(k, []):
                    out[k].append(v)
        return out

    def _classify_orphan_point(
        self, obj_name: str, point_names: List[str], site_equip: List[Dict[str, str]],
    ) -> Tuple[str, PatternFill, str]:
        """
        Category, fill and a site-specific suggestion for a point from a
        Discovery point-group object. Candidates are THIS site's own
        equipment (name-token overlap / matching water side) — suggested
        only, never assigned.
        """
        text = f"{obj_name} {' '.join(point_names)}"

        def _fmt(cands: List[Dict[str, str]]) -> str:
            return ", ".join(f"{c['dis']} (id {c['id']})" for c in cands[:4])

        def _unit_rank(e: Dict[str, str]) -> int:
            t = f"{e['dis']} {e['type']}".lower()
            if re.search(r"ahu|rtu|mau|doas", t):
                return 0   # air handlers serve spaces — most likely owner
            if re.search(r"vav|fcu|uv|scu", t):
                return 1
            return 2       # fans / others

        def _token_matches(pool: List[Dict[str, str]]) -> List[Dict[str, str]]:
            want = self._name_tokens(obj_name)
            scored = []
            for e in pool:
                s = len(want & (self._name_tokens(e["name"]) | self._name_tokens(e["dis"])))
                if s:
                    scored.append((_unit_rank(e), -s, e["dis"], e))
            return [x[3] for x in sorted(scored, key=lambda x: (x[0], x[1], x[2]))]

        if self._NON_HVAC_RE.search(obj_name):
            return ("NON_HVAC", self._ORPHAN_FILLS["NON_HVAC"],
                    "Non-HVAC point (lighting/security) — not part of the HVAC model: delete it, or keep it "
                    "only if this site maps lighting (then put it under a lighting/BBAI equip).")

        if self._BBAI_CTRL_RE.search(obj_name):
            bbai = [e for e in site_equip if e["dis"].upper().startswith("BBAI")]
            where = f"Candidate on this site: {_fmt(bbai)}." if bbai else "No BBAI equip on this site — add one or delete."
            return ("BBAI_CONTROL", self._ORPHAN_FILLS["BBAI_CONTROL"],
                    f"BBAI/override/global control point — normally mapped under the BBAI equip. {where}")

        sides = TagBuilder.detect_water_sides(text, "")
        if sides or self._WATER_RE.search(obj_name):
            water = []
            for e in site_equip:
                d = e["dis"].lower()
                e_sides = TagBuilder.detect_water_sides(e["dis"], e["type"])
                if not e_sides or (sides and not (sides & e_sides)):
                    continue
                if re.match(r"^(hot|chilled|cool)_w", d) or "boiler" in d or "chiller" in d or d.startswith(("ct_", "tank_")):
                    water.append(e)
            # loops first, then pumps, then the rest
            water.sort(key=lambda e: (0 if re.match(r"^(hot|chilled|cool)_w(_sec|_ter)?$", e["dis"].lower()) else
                                      1 if "_p_" in e["dis"].lower() else 2, e["dis"]))
            side_txt = "/".join(sorted(sides)) + " water" if sides else "water"
            where = f"Candidates on this site: {_fmt(water)}." if water else "No matching water equipment on this site."
            return ("WATERSIDE", self._ORPHAN_FILLS["WATERSIDE"],
                    f"Waterside ({side_txt}) point — attach to its loop or pump (set equipId, rename the dis "
                    f"equip segment). {where}")

        airside_pool = [e for e in site_equip if re.search(r"ahu|rtu|vav|fcu|mau|doas|uv|scu|fan", f"{e['dis']} {e['type']}", re.IGNORECASE)]
        matches = _token_matches(airside_pool) or _token_matches(site_equip)
        if self._AIR_RE.search(text) or matches:
            where = f"Candidates on this site (name match): {_fmt(matches)}." if matches else "No name match on this site."
            return ("AIRSIDE", self._ORPHAN_FILLS["AIRSIDE"],
                    f"Airside/space point — attach to the unit serving that space (set equipId, rename the "
                    f"dis equip segment). {where}")

        return ("UNKNOWN", self._ORPHAN_FILLS["UNKNOWN"],
                "Purpose not recognised — check the BMS graphics, then assign it to its equipment or delete it.")

    def _backfill_rescued_points_equip_id(
        self, rescued_equip_df: pd.DataFrame, extra_controller_to_id: Optional[Dict[str, str]] = None,
    ) -> int:
        """
        Fill rescuedPoints' 'equipId' for rows referencing genuinely-new
        equipment, now that rescuedEquip has assigned those rows a real id.
        Matched via 'controllerId' (the shared Discovery equipmentId).
        *extra_controller_to_id* maps Discovery objects that were attached to
        an EXISTING EquipList row instead of being rescued.
        """
        controller_to_id: Dict[str, str] = {
            k.lower(): v for k, v in (extra_controller_to_id or {}).items() if k and v
        }
        ctrl_col = self._find_col(rescued_equip_df, ["controllerId"]) if not rescued_equip_df.empty else None
        id_col   = self._find_col(rescued_equip_df, ["id", "Id", "ID"]) if not rescued_equip_df.empty else None
        if ctrl_col and id_col:
            controller_to_id.update({
                TagBuilder.safe_str(row[ctrl_col]).lower(): TagBuilder.safe_str(row[id_col])
                for _, row in rescued_equip_df.iterrows()
                if TagBuilder.safe_str(row[ctrl_col])
            })
        if not controller_to_id:
            return 0

        rp_sheet = self._find_sheet(self._wb, SheetNames.RESCUED_POINTS)
        if not rp_sheet:
            return 0
        rp_ws = self._wb[rp_sheet]
        rp_df = self._ws_to_df(rp_ws)
        if rp_df.empty:
            return 0
        rp_ctrl_col = self._find_col(rp_df, ["controllerId"])
        rp_equipid_col = self._find_col(rp_df, ["equipId"])
        if not (rp_ctrl_col and rp_equipid_col):
            return 0

        ws_headers = [c.value for c in next(rp_ws.iter_rows(min_row=1, max_row=1))]
        try:
            equipid_ws_idx = ws_headers.index(rp_equipid_col) + 1
        except ValueError:
            return 0

        filled = 0
        for pos, (_, row) in enumerate(rp_df.iterrows()):
            row_idx = pos + 2
            target_cell = rp_ws.cell(row=row_idx, column=equipid_ws_idx)
            target_cell.number_format = '0'
            if TagBuilder.safe_str(row.get(rp_equipid_col, "")):
                sval = TagBuilder.safe_str(target_cell.value)
                if sval:
                    try:
                        fval = float(sval)
                        existing_num: Any = int(fval) if fval.is_integer() else fval
                        target_cell.value = existing_num
                    except (ValueError, TypeError):
                        pass
                continue  # already resolved (existing equipment)
            ctrl = TagBuilder.safe_str(row.get(rp_ctrl_col, "")).lower()
            new_id = controller_to_id.get(ctrl, "")
            if new_id:
                try:
                    fval = float(new_id)
                    num_id: Any = int(fval) if fval.is_integer() else fval
                except (ValueError, TypeError):
                    num_id = new_id
                target_cell.value = num_id
                target_cell.number_format = '0'
                filled += 1
        return filled

    # BB codes whose equipment gets its own spaceList row + spaceRef. Taken
    # from the latest workbook of 23 previously mapped sites, where these
    # ALWAYS have one (VAV 539/539, FPB 525/525, FCU 159/159, RTU 75/75,
    # AHU 64/64, AHU_ERV 9/9; RET_FAN 27/27 on US-MAIP-TTMEB-224203) and
    # e.g. EXHAUST_FAN (0/37), waterside, meters and BBAI never do. Codes
    # with a mixed history (AIR_HEAT 3/20, OUTFAN 1/3) are left out.
    # Matched on the BB code prefix, so 'FCU_38B' / 'FPB_16B' count as FCU/FPB.
    _SPACE_REF_CODES: Set[str] = {"VAV", "FPB", "FCU", "RTU", "AHU", "AHU_ERV", "RET_FAN"}

    @classmethod
    def _space_ref_code(cls, dis: str) -> bool:
        """True when *dis* is a BB-coded name of a ``_SPACE_REF_CODES`` equipment."""
        name = (dis or "").strip().upper()
        if not re.fullmatch(r"[A-Z0-9_]+", name):
            return False  # raw Discovery name kept — no BB code yet
        return any(name == c or name.startswith(c + "_") for c in cls._SPACE_REF_CODES)

    def _add_space_refs_for_rescued(self, ws_rescued: Worksheet, site_ref: str) -> int:
        """
        For each rescued row of a ``_SPACE_REF_CODES`` code with no spaceRef,
        append a spaceList row named after its Discovery equipmentName (new id
        after spaceList's max, light green) and add ``spaceRef:<id>`` to its
        fullTagset. Skipped when the workbook has no spaceList sheet.
        """
        space_sheet = self._find_sheet(self._wb, "spaceList")
        if not space_sheet:
            return 0
        sp_ws = self._wb[space_sheet]
        sp_headers = [c.value for c in next(sp_ws.iter_rows(min_row=1, max_row=1))]
        sp_idx = {str(h).lower(): i + 1 for i, h in enumerate(sp_headers) if h is not None}
        if "id" not in sp_idx or "dis" not in sp_idx:
            return 0
        fts_key = next((k for k in sp_idx if k.replace("_", "") == "fulltagset"), "")
        next_id = 1
        # Existing spaces by name — a space that already exists (e.g. added by
        # an earlier run of this tool on its own output) is reused, never
        # appended again (that gave 3 copies of each name after 3 runs).
        existing_space_ids: Dict[str, str] = {}
        for r in range(2, sp_ws.max_row + 1):
            sid = TagBuilder.normalize_id(sp_ws.cell(row=r, column=sp_idx["id"]).value)
            name = re.sub(r"\s+", " ", TagBuilder.safe_str(sp_ws.cell(row=r, column=sp_idx["dis"]).value)).strip().lower()
            if sid and name:
                existing_space_ids.setdefault(name, sid)
            try:
                next_id = max(next_id, int(float(TagBuilder.safe_str(sp_ws.cell(row=r, column=sp_idx["id"]).value))) + 1)
            except ValueError:
                continue

        disc_names: Dict[str, str] = {}
        id_c = self._find_col(self._discovery_df, [DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id"])
        name_c = self._find_col(self._discovery_df, DiscoveryCols.EQUIP_ALTS)
        if id_c and name_c:
            for _, r in self._discovery_df[[id_c, name_c]].drop_duplicates().iterrows():
                disc_names.setdefault(TagBuilder.safe_str(r[id_c]).lower(), TagBuilder.safe_str(r[name_c]))

        headers = [c.value for c in next(ws_rescued.iter_rows(min_row=1, max_row=1))]
        hdr_df = pd.DataFrame(columns=[str(h) if h is not None else "" for h in headers])
        dis_col = self._find_col(hdr_df, EquipListCols.EQUIP_ALTS)
        fts_col = self._find_col(hdr_df, ["fullTagSet", "FullTagSet", "fullTagset", "Fulltagset", "full_tag_set"])
        ctrl_col = self._find_col(hdr_df, ["controllerId", "ControllerId", "controller_id"])
        notes_col = self._find_col(hdr_df, [EquipListCols.REVIEW_NOTES])
        if not (dis_col and fts_col):
            return 0
        dis_i, fts_i = headers.index(dis_col) + 1, headers.index(fts_col) + 1
        ctrl_i = headers.index(ctrl_col) + 1 if ctrl_col else None
        notes_i = headers.index(notes_col) + 1 if notes_col else None

        added = 0
        for r in range(2, ws_rescued.max_row + 1):
            dis = TagBuilder.safe_str(ws_rescued.cell(row=r, column=dis_i).value)
            if not self._space_ref_code(dis):
                continue
            tags = TagBuilder.split_tags(TagBuilder.safe_str(ws_rescued.cell(row=r, column=fts_i).value))
            if any(re.match(r"(?i)^\s*spaceref\s*:\s*\S", t) for t in tags):
                continue  # already references a space
            # A bare 'spaceRef' copied from Equipment Master is replaced below.
            tags = [t for t in tags if t.strip().lower() != "spaceref"]
            ctrl = TagBuilder.safe_str(ws_rescued.cell(row=r, column=ctrl_i).value).lower() if ctrl_i else ""
            space_name = disc_names.get(ctrl, "") or dis

            reuse_id = existing_space_ids.get(re.sub(r"\s+", " ", space_name).strip().lower())
            if reuse_id:
                text = ",".join(TagBuilder.dedupe_tags([f"spaceRef:{reuse_id}"] + tags))
                ws_rescued.cell(row=r, column=fts_i).value = (
                    build_bracket_rich_text(text, bracket_color="FFD700") if "[" in text else text
                )
                if notes_i:
                    cell = ws_rescued.cell(row=r, column=notes_i)
                    cell.value = TagBuilder.append_note(
                        TagBuilder.safe_str(cell.value),
                        f"spaceRef:{reuse_id} — existing spaceList row '{space_name}' reused",
                    )
                added += 1
                continue

            row_vals = {"id": next_id, "dis": space_name}
            if "siteref" in sp_idx and site_ref:
                row_vals["siteref"] = site_ref
            if fts_key:
                row_vals[fts_key] = f"hvac,zone,space,zoneType:{space_name}"
            new_r = sp_ws.max_row + 1
            for key, val in row_vals.items():
                sp_ws.cell(row=new_r, column=sp_idx[key], value=val)
            highlight_row(sp_ws, new_r, ADDED_FILL)
            existing_space_ids[re.sub(r"\s+", " ", space_name).strip().lower()] = str(next_id)

            text = ",".join(TagBuilder.dedupe_tags([f"spaceRef:{next_id}"] + tags))
            ws_rescued.cell(row=r, column=fts_i).value = (
                build_bracket_rich_text(text, bracket_color="FFD700") if "[" in text else text
            )
            if notes_i:
                cell = ws_rescued.cell(row=r, column=notes_i)
                cell.value = TagBuilder.append_note(
                    TagBuilder.safe_str(cell.value),
                    f"spaceRef:{next_id} — new spaceList row '{space_name}' created for this equipment",
                )
            next_id += 1
            added += 1
        return added

    def _note_merged_duplicate_objects(
        self, ws: Worksheet, merged: Dict[str, List[Tuple[str, str]]]
    ) -> None:
        """
        ReviewNotes on each existing EquipList row that absorbed a second
        Discovery object of the same equipment (no duplicate row was rescued).
        """
        headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        if "id" not in headers:
            return
        id_idx = headers.index("id") + 1
        note_col = EquipListCols.REVIEW_NOTES
        if note_col in headers:
            note_idx = headers.index(note_col) + 1
        else:
            note_idx = len(headers) + 1
            ws.cell(row=1, column=note_idx, value=note_col)
        for r in range(2, ws.max_row + 1):
            row_id = TagBuilder.normalize_id(ws.cell(row=r, column=id_idx).value)
            objs = merged.get(row_id)
            if not objs:
                continue
            text = "; ".join(
                f"second Discovery object '{name}' (equipmentId {eid}) is the same equipment — "
                "not rescued as a new row, its points attached here"
                for eid, name in objs
            )
            cell = ws.cell(row=r, column=note_idx)
            cell.value = TagBuilder.append_note(TagBuilder.safe_str(cell.value), text)

    def _flag_merged_duplicate_points(self, merged: Dict[str, List[Tuple[str, str]]]) -> int:
        """
        A merged second object often repeats a point the equipment already has
        (e.g. both fan objects have a Start/Stop Output), which now gives two
        rescuedPoints rows the same 'dis'. The second object's copy is flagged
        'candidate for deletion' (orange row); nothing is deleted.
        """
        second_ids = {eid.lower() for objs in merged.values() for eid, _ in objs}
        target_ids = set(merged)
        rp_sheet = self._find_sheet(self._wb, SheetNames.RESCUED_POINTS)
        if not rp_sheet or not second_ids:
            return 0
        rp_ws = self._wb[rp_sheet]
        rp_df = self._ws_to_df(rp_ws)
        if rp_df.empty:
            return 0
        dis_col = self._find_col(rp_df, ["dis"])
        eq_col = self._find_col(rp_df, ["equipId"])
        ctrl_col = self._find_col(rp_df, ["controllerId"])
        note_col = self._find_col(rp_df, ["ValidationNotes", "validation_notes", "validationNotes"])
        if not (dis_col and eq_col and ctrl_col and note_col):
            return 0
        headers = [c.value for c in next(rp_ws.iter_rows(min_row=1, max_row=1))]
        note_idx = headers.index(note_col) + 1

        groups: Dict[Tuple[str, str], List[Tuple[int, bool]]] = {}
        for pos, (_, row) in enumerate(rp_df.iterrows()):
            eq = TagBuilder.normalize_id(row.get(eq_col, ""))
            dis = TagBuilder.safe_str(row.get(dis_col, "")).lower()
            if eq not in target_ids or not dis:
                continue
            is_second = TagBuilder.safe_str(row.get(ctrl_col, "")).lower() in second_ids
            groups.setdefault((eq, dis), []).append((pos + 2, is_second))

        flagged = 0
        for rows in groups.values():
            if len(rows) < 2:
                continue
            keep_first = not any(not second for _, second in rows)
            for i, (ws_row, second) in enumerate(rows):
                if not second or (keep_first and i == 0):
                    continue
                cell = rp_ws.cell(row=ws_row, column=note_idx)
                cell.value = TagBuilder.append_note(
                    TagBuilder.safe_str(cell.value),
                    "Duplicate — same point already on this equipment from its other "
                    "Discovery object; candidate for deletion",
                )
                highlight_row(rp_ws, ws_row, ORANGE_FILL)
                flagged += 1
        return flagged

    def _get_equip_name_set(self, df: pd.DataFrame) -> Set[str]:
        """Return a lower-cased set of equipment names already in EquipList."""
        equip_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
        if not equip_col or df.empty:
            return set()
        return {
            TagBuilder.safe_str(v).lower()
            for v in df[equip_col]
            if TagBuilder.safe_str(v)
        }

    def _get_site_ref_from_pointlist(self) -> str:
        """Fallback to retrieve siteRef from PointList or SpaceList if EquipList has none."""
        for sheet_name in (SheetNames.POINT_LIST, "PointList", "pointList", "SpaceList", "spaceList"):
            s = self._find_sheet(self._wb, sheet_name)
            if s:
                df = self._ws_to_df(self._wb[s])
                col = self._find_col(df, ["siteRef", "site_ref", "SiteRef", "Site Ref"])
                if col:
                    for v in df[col]:
                        sv = TagBuilder.safe_str(v)
                        if sv:
                            return sv
        return ""

    @staticmethod
    def _get_constant_equip_value(equip_df: pd.DataFrame, col_name: str) -> str:
        """
        Return the mode (most common non-empty value) of *col_name* across
        the existing EquipList rows — e.g. 'siteRef' is a single site-wide
        constant, not something derivable from Discovery CSV.
        """
        if equip_df.empty or col_name not in equip_df.columns:
            return ""
        counts: Dict[str, int] = {}
        for v in equip_df[col_name]:
            sv = TagBuilder.safe_str(v)
            if sv:
                counts[sv] = counts.get(sv, 0) + 1
        return max(counts, key=lambda k: counts.get(k, 0)) if counts else ""

    def _build_equip_row(
        self,
        disc_row: pd.Series,
        target_cols: List[str],
        equip_name: str,
        equip_type: str = "",
        site_ref: str = "",
        equip_constants: Optional[Dict[str, str]] = None,
    ) -> Dict[str, Any]:
        """Construct a new equip row dict aligned to *target_cols*."""
        row: Dict[str, Any] = {col: "" for col in target_cols}

        # 1. Best-effort direct column matching from Discovery CSV
        for col in target_cols:
            if col.lower() in ("id", EquipListCols.REVIEW_NOTES.lower()):
                continue
            val = TagBuilder.safe_str(disc_row.get(col, ""))
            if val:
                row[col] = val

        # 2. Equipment Name columns (populate all name alias columns present)
        for col in target_cols:
            c_norm = col.lower().replace(" ", "").replace("_", "")
            if c_norm in ("dis", "equipname", "equipmentname", "name", "equip", "assetname"):
                if not row[col] or c_norm in ("dis", "equipname", "name", "equip"):
                    row[col] = equip_name

        # 3. Asset Type and Equipment Type columns
        if equip_type:
            for col in target_cols:
                c_norm = col.lower().replace(" ", "").replace("_", "")
                if c_norm in ("assettype", "equipmenttype", "asset", "equipclass"):
                    if not row[col]:
                        row[col] = equip_type

        # 4. SiteRef columns
        if site_ref:
            for col in target_cols:
                c_norm = col.lower().replace(" ", "").replace("_", "")
                if c_norm in ("siteref", "site"):
                    if not row[col]:
                        row[col] = site_ref

        # 5. Fill any remaining constant columns from equipList
        if equip_constants:
            for col, const_val in equip_constants.items():
                if col in target_cols and not row[col] and const_val:
                    row[col] = const_val

        return row
        return row

    def _write_rescued_equip_sheet(
        self, ws: Worksheet, df: pd.DataFrame
    ) -> None:
        """Write rescued equipment rows with green highlights."""
        if df.empty:
            ws.append(["No rescued equipment found"])
            return
        headers = list(df.columns)
        ws.append(headers)
        id_col_name = self._find_col(df, ["id", "Id", "ID"])
        id_idx = headers.index(id_col_name) + 1 if id_col_name else None
        corr_idx = headers.index(EquipListCols.REVIEW_NOTES) + 1 if EquipListCols.REVIEW_NOTES in headers else None
        dis_col_name = self._find_col(df, EquipListCols.EQUIP_ALTS)
        dis_idx = headers.index(dis_col_name) + 1 if dis_col_name else None
        for i, (_, row) in enumerate(df.iterrows(), start=2):
            row_vals = []
            for col in headers:
                val = row[col]
                if val is None or val == "":
                    row_vals.append("")
                elif col == id_col_name:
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
            if id_idx:
                ws.cell(row=i, column=id_idx).number_format = '0'
            highlight_row(ws, i, GREEN_FILL)
            if corr_idx and TagBuilder.safe_str(row.get(EquipListCols.REVIEW_NOTES, "")):
                highlight_cell(ws, i, corr_idx, VERIFY_FILL)
            # Orange dis cell: raw Discovery name kept — user to rename (BBAI code)
            if corr_idx and dis_idx and self._EQUIP_NAME_FLAG in TagBuilder.safe_str(
                row.get(EquipListCols.REVIEW_NOTES, "")
            ):
                highlight_cell(ws, i, dis_idx, ORANGE_FILL)
        apply_standard_sheet_formatting(ws)
