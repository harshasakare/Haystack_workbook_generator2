"""
equip_sync_processor.py — Sub-tool that propagates user-identified/renamed
equipment ('dis' edited directly in EquipList / rescuedEquip) into every
point-level sheet.

Workflow: the user runs the main pipeline, downloads the corrected workbook,
manually reviews/renames equipment in EquipList/rescuedEquip (equipment
identity stays keyed by the stable 'controllerId' column — only the display
name changes), then re-uploads that same file and runs this sub-tool. It:

  1. Re-syncs the equip-name segment of every point's 'dis' to match the
     CURRENT EquipList/rescuedEquip name for its equipment.
  2. Backfills/repairs each point's 'equipId'/'controllerId' reference
     columns against EquipList/rescuedEquip (never guesses — only joins on
     the stable controllerId/equipId key already present on the row).
  3. Optionally re-looks-up each equipment's fullTagSet from Equipment
     Master (flat_Name_Convention.xlsx) using its CURRENT 'dis'/asset_type,
     merging in any newly-resolvable tags (never overwrites existing ones).
  4. Optionally flags (never auto-rewrites) a linked spaceList row whose
     free-text 'dis' no longer contains the equipment's own sequence number
     — spaceList names are unstructured room/zone text (e.g. 'VAV 1-18
     Windmill Room'), so safely rewriting them isn't possible in general;
     only an explicit mismatch flag for manual review is.
  5. Optionally resolves Equipment Master's mutually-exclusive tag CHOICE
     groups (e.g. '[singleDuct, dualDuct]', '[hotWaterReheat, elecReheat,
     steamHeat, coolOnly, standardMixing]') per equipment, by scoring each
     candidate tag's own camelCase words against that equipment's actual
     Discovery CSV point names/values — e.g. a 'Config: Reheat Type' point
     whose current value is 'Electric' resolves the group to 'elecReheat'.
     A resolved choice is ADDED (never replaces the rest of fullTagSet) with
     an explicit 'inferred ... — verify' note; an unresolved group falls
     back to inserting the full bracket text verbatim for manual pick,
     exactly like the existing Essential-tags bracket behavior.
  6. Optionally consults the OPTIONAL "Chilled Water and Condenser Water
     Plant Equipment Relationships and Haystack Tags.xlsx" reference — only
     when a Chiller Plant Manager is detected among the project's equipment
     — to name/tag chiller-plant equipment (Chiller, Cooling Tower, loops,
     pumps, Heat Exchanger, etc.) per that reference's 'BB System Name' and
     Haystack tag columns. Relationship Ref tags are only resolved to a
     specific equipment id when exactly one unambiguous candidate exists
     (e.g. a single 'Chilled Water Plant'); otherwise added as a bare/
     unresolved tag flagged for manual review, never guessed.

Like RescuedPointsProcessor, this runs standalone: opens an already-saved
output workbook, edits sheets in place, and re-saves to the same path.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from config import ChillerPlantReference, DiscoveryCols, EquipListCols, FlatNameConvention, PointListCols, SheetNames
from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.base_processor import BaseProcessor
from utils.excel_formatter import CHANGED_FILL, VERIFY_FILL, YELLOW_FILL, highlight_cell
from utils.heating_cooling_tags import HeatingCoolingTagger
from utils.new_equip_namer import NewEquipNamer, get_equip_abbreviations
from utils.tag_builder import TagBuilder
from utils.tag_sanitizer import sanitize_workbook

# Sheets that hold point-level rows referencing an equipment via
# controllerId/equipId — synced in this order if present.
_POINT_SHEETS = (SheetNames.POINT_LIST, SheetNames.RESCUED_POINTS, SheetNames.DISCOVERY_POINTS)
_EQUIP_SHEETS = (SheetNames.EQUIP_LIST, SheetNames.RESCUED_EQUIP)
_SPACE_SHEET  = "spaceList"


@dataclass
class EquipSyncOptions:
    """User selections from the 'Sync Equipment Names & Refs' dialog."""
    update_point_dis:   bool = True   # rewrite the equip-name segment of 'dis'
    backfill_refs:      bool = True  # fix equipId / controllerId columns
    refill_equip_fulltagset: bool = True  # merge in new Equipment Master tags
    flag_space_dis_mismatches: bool = True  # flag stale spaceList.dis for review
    flag_equip_number_mismatches: bool = True  # flag EquipList dis vs Discovery numbering
    resolve_informative_tag_choices: bool = True  # decide [A, B, C] choice groups
    apply_chiller_plant_reference: bool = True  # name/tag via Chiller Plant reference
    resolve_canonical_equip_names: bool = True  # rename EXISTING rows to a canonical BB code
    resolve_vav_ahu_relationships: bool = True  # ahuRef + vavZone/directZone + rooftop tags
    resolve_airside_water_refs: bool = True  # hotCoilRef/chilledCoilRef (-> water loop) on water-fed airside equipment
    apply_heat_exchanger_tags: bool = True  # HX hot/chilled water side identification
    apply_heating_cooling_tags: bool = True  # heating/cooling tags (dxCool, hotWaterReheat, elecHeat, coolOnly ...)


class EquipSyncProcessor(BaseProcessor):
    """
    Propagates EquipList/rescuedEquip's current 'dis' naming (and row id) to
    every point-level sheet, keyed by the stable 'controllerId'/'equipId'
    reference columns — never by name matching.
    """

    def __init__(
        self,
        workbook_path: Path,
        flat_name_convention_path: Optional[Path] = None,
        discovery_csv_path: Optional[Path] = None,
        chiller_plant_reference_path: Optional[Path] = None,
    ) -> None:
        super().__init__(ProcessingConfig(), ProcessingResult())
        self._wb_path   = Path(workbook_path)
        self._flat_path = Path(flat_name_convention_path) if flat_name_convention_path else None
        self._disc_path = Path(discovery_csv_path) if discovery_csv_path else None
        self._chiller_path = Path(chiller_plant_reference_path) if chiller_plant_reference_path else None
        self.messages: List[str] = []   # surfaced to the UI console after run

    def _info(self, msg: str) -> None:
        super()._info(msg)
        self.messages.append(msg)

    def _warn(self, msg: str) -> None:
        super()._warn(msg)
        self.messages.append(f"WARNING: {msg}")

    def _error(self, msg: str) -> None:
        super()._error(msg)
        self.messages.append(f"ERROR: {msg}")

    # ─────────────────────────────────────────────────────────────────────────
    # Public entry point
    # ─────────────────────────────────────────────────────────────────────────

    def process(self, options: EquipSyncOptions) -> bool:
        wb = load_workbook(str(self._wb_path))

        # Runs FIRST (before the equip reference maps are built) so any
        # equipment renamed here is immediately picked up by the point-dis
        # propagation below, in the same pass.
        if options.resolve_canonical_equip_names:
            self._resolve_canonical_equip_names(wb)

        by_controller, by_id = self._build_equip_lookups(wb)
        if not by_controller and not by_id:
            self._error(
                f"No equipment rows with both a 'controllerId' and 'dis' value "
                f"found in {SheetNames.EQUIP_LIST}/{SheetNames.RESCUED_EQUIP} — "
                "nothing to sync."
            )
            return False
        self._info(
            f"  Equipment reference map built: {len(by_controller)} by controllerId, "
            f"{len(by_id)} by equipId."
        )

        any_sheet_found = False
        for sheet_name in _POINT_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            any_sheet_found = True
            self._sync_sheet(wb[actual], by_controller, by_id, options)

        if not any_sheet_found:
            self._warn("No point-level sheets (PointList/rescuedPoints/discoveryPoints) found.")

        if options.refill_equip_fulltagset:
            self._refill_equip_fulltagset(wb)

        if options.flag_space_dis_mismatches:
            self._flag_space_dis_mismatches(wb, by_controller)

        if options.flag_equip_number_mismatches:
            self._flag_equip_number_mismatches(wb)

        if options.resolve_informative_tag_choices:
            self._resolve_informative_tag_choices(wb)

        if options.apply_chiller_plant_reference:
            self._apply_chiller_plant_reference(wb)

        if options.resolve_vav_ahu_relationships:
            self._resolve_vav_ahu_relationships(wb)

        if options.resolve_airside_water_refs:
            self._resolve_airside_water_refs(wb)

        if options.apply_heat_exchanger_tags:
            self._apply_heat_exchanger_tags(wb)

        if options.apply_heating_cooling_tags:
            self._apply_heating_cooling_tags(wb)

        if (
            not any_sheet_found
            and not options.refill_equip_fulltagset
            and not options.flag_space_dis_mismatches
            and not options.flag_equip_number_mismatches
            and not options.resolve_informative_tag_choices
            and not options.apply_chiller_plant_reference
            and not options.resolve_canonical_equip_names
            and not options.resolve_vav_ahu_relationships
            and not options.resolve_airside_water_refs
            and not options.apply_heat_exchanger_tags
            and not options.apply_heating_cooling_tags
        ):
            return False

        tag_report = sanitize_workbook(wb)
        if tag_report.cells_fixed or tag_report.blank_rows_removed:
            self._info(
                f"  Tag-name clean-up: {tag_report.cells_fixed} fullTagset cell(s) fixed, "
                f"{tag_report.blank_rows_removed} blank row(s) removed."
            )

        wb.save(str(self._wb_path))
        self._info(f"Saved synced workbook -> {self._wb_path.name}")
        return True

    # ─────────────────────────────────────────────────────────────────────────
    # Equipment reference maps
    # ─────────────────────────────────────────────────────────────────────────

    def _build_equip_lookups(
        self, wb,
    ) -> Tuple[Dict[str, Tuple[str, str]], Dict[str, Tuple[str, str]]]:
        """
        Returns ``(by_controller, by_id)`` where each maps to
        ``(equip_row_id, current_dis)``:
          • ``by_controller``: key = controllerId.lower()
          • ``by_id``:         key = normalized EquipList/rescuedEquip row id
        Reads BOTH EquipList and rescuedEquip (rescuedEquip rows aren't
        merged back into EquipList by this tool — read as-is).
        """
        by_controller: Dict[str, Tuple[str, str]] = {}
        by_id: Dict[str, Tuple[str, str]] = {}

        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            df = self._ws_to_df(wb[actual])
            if df.empty:
                continue
            ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            dis_col  = self._find_col(df, EquipListCols.EQUIP_ALTS)
            id_col   = self._find_col(df, ["id", "Id", "ID"])
            if not dis_col:
                continue
            for _, row in df.iterrows():
                dis = TagBuilder.safe_str(row.get(dis_col, ""))
                if not dis:
                    continue
                rid = TagBuilder.normalize_id(row.get(id_col, "")) if id_col else ""
                ctrl = TagBuilder.safe_str(row.get(ctrl_col, "")).lower() if ctrl_col else ""
                if ctrl:
                    by_controller[ctrl] = (rid, dis)
                if rid:
                    by_id[rid] = (ctrl, dis)
        return by_controller, by_id

    # ─────────────────────────────────────────────────────────────────────────
    # Canonical equip-name resolution for EXISTING EquipList/rescuedEquip rows
    # ─────────────────────────────────────────────────────────────────────────

    def _load_equip_abbreviations(self) -> List[str]:
        """Flat list of Equipment Master's 'BB Equip Abbreviation' values."""
        if not self._flat_path or not self._flat_path.exists():
            return []
        xl = pd.ExcelFile(str(self._flat_path))
        if FlatNameConvention.EQUIP_SHEET not in xl.sheet_names:
            return []
        equip_master_df = xl.parse(FlatNameConvention.EQUIP_SHEET)
        return get_equip_abbreviations(equip_master_df)

    def _resolve_canonical_equip_names(self, wb) -> int:
        """
        For each EXISTING EquipList/rescuedEquip row (matched by whatever is
        already on the row — controllerId/id — never guessed), tries to
        resolve a canonical '<BB_CODE>_<NN>' name from its CURRENT dis/type
        via the SAME logic used for brand-new rescued equipment
        (``TagBuilder.match_equip_abbreviation`` + the known equip-name/type
        overrides, e.g. 'Central Plant'/'CP' -> CHILLED_WATER_PLANT, 'CHW
        Distribution Loop'/'DL' -> CHILLED_W). Only renames when a
        confident code match is found AND the row isn't already correctly
        named (``dis`` doesn't already start with that code) — never
        reinterprets an already-canonical name. Runs before point-dis
        propagation so renamed points immediately follow in the same pass.
        """
        abbreviations = self._load_equip_abbreviations()
        if not abbreviations:
            self._info(
                "  Equipment Master abbreviations not available — canonical "
                "equip-name resolution skipped."
            )
            return 0

        existing_dis: Set[str] = set()
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            df = self._ws_to_df(wb[actual])
            if df.empty:
                continue
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            if dis_col:
                existing_dis |= {
                    TagBuilder.safe_str(v).lower() for v in df[dis_col] if TagBuilder.safe_str(v)
                }

        namer = NewEquipNamer(abbreviations, existing_dis)
        disc_name_by_id = self._load_discovery_name_by_equip_id()
        renamed = 0

        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            ws = wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue
            dis_col  = self._find_col(df, EquipListCols.EQUIP_ALTS)
            type_col = self._find_col(df, ["equipment_type", "asset_type", "equipmentType"])
            # Both 'asset_type' and 'equipment_type' can exist as DISTINCT
            # real columns on the same sheet — a forced asset_type override
            # must be written to every one of them, not just whichever one
            # _find_col happened to return first for reading.
            all_type_cols = [
                c for c in (
                    self._find_col(df, ["equipment_type"]),
                    self._find_col(df, ["asset_type"]),
                    self._find_col(df, ["equipmentType"]),
                )
                if c
            ]
            ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            id_col   = self._find_col(df, ["id", "Id", "ID"])
            corr_col = self._find_col(df, [EquipListCols.REVIEW_NOTES])
            if not dis_col:
                continue
            if not corr_col:
                corr_col = EquipListCols.REVIEW_NOTES
                df[corr_col] = ""
            for col in (dis_col, corr_col, *all_type_cols):
                df[col] = df[col].astype(object)

            dis_changed: Set[int] = set()
            for idx in df.index:
                old_dis = TagBuilder.safe_str(df.at[idx, dis_col])
                if not old_dis:
                    continue
                etype = TagBuilder.safe_str(df.at[idx, type_col]) if type_col else ""
                ctrl  = TagBuilder.safe_str(df.at[idx, ctrl_col]) if ctrl_col else ""
                rid   = TagBuilder.safe_str(df.at[idx, id_col]) if id_col else ""
                cache_key = ctrl or rid or old_dis
                # Prefer the TRUE raw Discovery equipmentName (e.g. 'RTU-02')
                # over the current dis when known — dis may already be a
                # previously-mis-resolved BB code (e.g. 'AHU_02'), which would
                # otherwise permanently hide the real name's own signal.
                name_for_match = (disc_name_by_id.get(ctrl.lower(), "") if ctrl else "") or old_dis

                override_abbrev, override_num = NewEquipNamer._match_known_equip_name_override(
                    name_for_match, etype
                )
                bb_prefix = override_abbrev or TagBuilder.match_equip_abbreviation(
                    etype, abbreviations, name_for_match
                )
                stale_suffix_strip = False
                if not bb_prefix:
                    # The original Discovery name is already gone by this
                    # point (old_dis is itself a previously-assigned BB
                    # code) — if dis already literally IS "<code>_<NN>" for
                    # a known no-numbering/singleton code, that's a direct
                    # enough signal on its own to drop the stale suffix,
                    # without needing to re-derive the code from type/name.
                    m = re.match(r"^(.+)_(\d+)$", old_dis)
                    if m and TagBuilder._normalize_for_match(m.group(1)) in NewEquipNamer._NO_NUMBERING_CODES:
                        bb_prefix = m.group(1)
                        stale_suffix_strip = True
                already_named = bb_prefix and not stale_suffix_strip and (
                    old_dis.upper() == bb_prefix.upper()  # singleton/no-numbering code
                    or old_dis.upper().startswith(f"{bb_prefix.upper()}_")
                )
                if not bb_prefix or already_named:
                    continue  # no confident code, or already correctly named

                new_name, _note = namer.resolve_known_abbrev(
                    cache_key, bb_prefix, name_for_match, explicit_number=override_num
                )
                if new_name == old_dis:
                    continue
                df.at[idx, dis_col] = new_name
                note_text = f"renamed '{old_dis}' -> '{new_name}' (resolved canonical BB Equip Abbreviation)"
                forced_type = NewEquipNamer.asset_type_override_for_code(bb_prefix)
                if forced_type and all_type_cols:
                    old_type = TagBuilder.safe_str(df.at[idx, all_type_cols[0]])
                    if old_type != forced_type:
                        for tcol in all_type_cols:
                            df.at[idx, tcol] = forced_type
                        note_text += f"; asset_type corrected '{old_type}' -> '{forced_type}'"
                df.at[idx, corr_col] = TagBuilder.append_note(df.at[idx, corr_col], note_text)
                dis_changed.add(int(idx))
                renamed += 1

            if dis_changed:
                headers = list(df.columns)
                dis_idx = headers.index(dis_col) + 1
                corr_idx = headers.index(corr_col) + 1
                type_idxs = [headers.index(c) + 1 for c in all_type_cols]
                for j, col in enumerate(headers, start=1):
                    ws.cell(row=1, column=j, value=col)
                for pos, (df_idx, row) in enumerate(df.iterrows(), start=2):
                    if int(df_idx) in dis_changed:
                        ws.cell(row=pos, column=dis_idx, value=TagBuilder.safe_str(row[dis_col]))
                        highlight_cell(ws, pos, dis_idx, CHANGED_FILL)
                        ws.cell(row=pos, column=corr_idx, value=TagBuilder.safe_str(row[corr_col]))
                        for tcol, tidx in zip(all_type_cols, type_idxs):
                            ws.cell(row=pos, column=tidx, value=TagBuilder.safe_str(row[tcol]))

        if renamed:
            self._info(f"  Resolved canonical BB Equip Abbreviation name for {renamed} equipment row(s).")
        return renamed

    # ─────────────────────────────────────────────────────────────────────────
    # Equipment fullTagSet refill (from Equipment Master, keyed off current 'dis')
    # ─────────────────────────────────────────────────────────────────────────

    def _load_equip_master_lookup(self) -> Dict[str, str]:
        """``{equip_type.lower(): raw_tag_string}`` from Equipment Master."""
        if not self._flat_path or not self._flat_path.exists():
            self._warn(
                "flat_Name_Convention file not available — equip fullTagSet "
                "refill skipped."
            )
            return {}
        xl = pd.ExcelFile(str(self._flat_path))
        if FlatNameConvention.EQUIP_SHEET not in xl.sheet_names:
            self._warn(f"Sheet '{FlatNameConvention.EQUIP_SHEET}' not found in {self._flat_path.name}.")
            return {}
        equip_master_df = xl.parse(FlatNameConvention.EQUIP_SHEET)
        type_col = self._find_col(equip_master_df, FlatNameConvention.EQUIP_TYPE_ALTS)
        tags_col = FlatNameConvention.EQUIP_TAGS_COL
        if not type_col or tags_col not in equip_master_df.columns:
            self._warn("Equipment Master type/tags columns not found — refill skipped.")
            return {}
        lookup: Dict[str, str] = {}
        for _, row in equip_master_df.iterrows():
            etype = TagBuilder.safe_str(row.get(type_col, ""))
            tags  = TagBuilder.safe_str(row.get(tags_col, ""))
            if etype and tags:
                lookup[etype.lower()] = tags
        return lookup

    def _refill_equip_fulltagset(self, wb) -> None:
        """
        For every EquipList/rescuedEquip row, re-look-up Equipment Master's
        tag string using the equipment's CURRENT 'dis' (exact match, else
        substring fallback — same matching convention as
        EquipListProcessor._apply_equip_fulltagset) and MERGE any newly-
        resolvable tags into the existing fullTagSet. Existing tags are
        never removed/overwritten — this only adds what's missing, so it's
        safe to re-run even when the name didn't actually change.
        """
        lookup = self._load_equip_master_lookup()
        if not lookup:
            return

        total_updated = 0
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            ws = wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue

            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            fts_col = self._find_col(
                df, ["fullTagSet", "FullTagSet", "fullTagset", "Fulltagset", "tags", "Tags"]
            )
            if not dis_col or not fts_col:
                continue
            df[fts_col] = df[fts_col].astype(object)

            changed: Set[int] = set()
            for idx in df.index:
                dis = TagBuilder.safe_str(df.at[idx, dis_col])
                if not dis:
                    continue
                dis_lower = dis.lower()
                tags_raw = lookup.get(dis_lower, "")
                if not tags_raw:
                    for k, v in lookup.items():
                        if k in dis_lower or dis_lower in k:
                            tags_raw = v
                            break
                if not tags_raw:
                    continue

                existing = TagBuilder.safe_str(df.at[idx, fts_col])
                existing_tags = TagBuilder.split_tags(existing)
                new_tags = TagBuilder.drop_column_backed_refs(TagBuilder.split_tags(tags_raw))
                merged, is_changed = TagBuilder.merge_preserving_existing(existing_tags, new_tags)
                merged, ref_changed = TagBuilder.standardize_ref_tags(merged)
                if is_changed or ref_changed:
                    df.at[idx, fts_col] = ",".join(TagBuilder.dedupe_tags(merged))
                    changed.add(int(idx))

            if changed:
                headers = list(df.columns)
                fts_idx = headers.index(fts_col) + 1
                for pos, (df_idx, row) in enumerate(df.iterrows(), start=2):
                    if int(df_idx) in changed:
                        ws.cell(row=pos, column=fts_idx, value=TagBuilder.safe_str(row[fts_col]))
                total_updated += len(changed)
                self._info(f"  '{actual}': fullTagSet refilled for {len(changed)} equipment row(s).")

        if not total_updated:
            self._info("  Equipment fullTagSet refill: no new tags found to add.")

    # ─────────────────────────────────────────────────────────────────────────
    # spaceList 'dis' mismatch flagging (review-only — never auto-rewritten)
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _digit_sequence(text: str) -> str:
        """Delegates to the shared ``TagBuilder.digit_sequence`` (also used by EquipListProcessor)."""
        return TagBuilder.digit_sequence(text)

    def _flag_space_dis_mismatches(
        self, wb, by_controller: Dict[str, Tuple[str, str]],
    ) -> None:
        """
        For each equipment with a ``spaceRef:<id>`` tag in its fullTagSet,
        check whether its OWN sequence number (e.g. '01_18' from
        'VAV_01_18') still appears inside the linked spaceList row's free-
        text 'dis' (e.g. 'VAV 1-18 Windmill Room'). spaceList names are
        unstructured room/zone descriptions, not a fixed format, so a safe
        automatic rewrite isn't possible in general — this only flags a
        probable mismatch in a 'ValidationNotes' column (added if missing) for
        manual review, never rewrites the space's own name.
        """
        space_sheet = self._find_sheet(wb, _SPACE_SHEET)
        if not space_sheet:
            return
        ws = wb[space_sheet]
        df = self._ws_to_df(ws)
        if df.empty:
            return

        id_col  = self._find_col(df, ["id", "Id", "ID"])
        dis_col = self._find_col(df, ["dis", "Dis", "DIS"])
        if not id_col or not dis_col:
            return
        corr_col = self._find_col(df, [PointListCols.VALIDATION_NOTES])
        if not corr_col:
            corr_col = PointListCols.VALIDATION_NOTES
            df[corr_col] = ""
        df[corr_col] = df[corr_col].astype(object)

        space_by_id = {
            TagBuilder.normalize_id(row[id_col]): idx
            for idx, row in df.iterrows()
            if TagBuilder.normalize_id(row[id_col])
        }

        # Collect every equipment's (spaceRef id -> equip dis) from its
        # CURRENT fullTagSet, across both equipment sheets.
        equip_num_by_space_id: Dict[str, str] = {}
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            eq_df = self._ws_to_df(wb[actual])
            if eq_df.empty:
                continue
            eq_dis_col = self._find_col(eq_df, EquipListCols.EQUIP_ALTS)
            eq_fts_col = self._find_col(
                eq_df, ["fullTagSet", "FullTagSet", "fullTagset", "Fulltagset", "tags", "Tags"]
            )
            if not eq_dis_col or not eq_fts_col:
                continue
            for _, row in eq_df.iterrows():
                fts = TagBuilder.safe_str(row.get(eq_fts_col, ""))
                m = re.search(r"spaceRef:@?(\d+)", fts)
                if not m:
                    continue
                equip_num_by_space_id[m.group(1)] = TagBuilder.safe_str(row.get(eq_dis_col, ""))

        flagged = 0
        for space_id, equip_dis in equip_num_by_space_id.items():
            row_idx = space_by_id.get(space_id)
            if row_idx is None:
                continue
            equip_digits = self._digit_sequence(equip_dis)
            if not equip_digits:
                continue  # equip name has no sequence number — nothing to check
            space_dis = TagBuilder.safe_str(df.at[row_idx, dis_col])
            if equip_digits in self._digit_sequence(space_dis):
                continue  # still consistent
            note = (
                f"possible stale space name — equipment '{equip_dis}' "
                f"(spaceRef:{space_id}) number not found in this space's dis; "
                "verify manually"
            )
            df.at[row_idx, corr_col] = TagBuilder.append_note(df.at[row_idx, corr_col], note)
            flagged += 1

        if flagged:
            headers = list(df.columns)
            corr_idx = (headers.index(corr_col) + 1) if corr_col in headers else None
            for j, col in enumerate(headers, start=1):
                ws.cell(row=1, column=j, value=col)
            if corr_idx:
                for pos, (_, row) in enumerate(df.iterrows(), start=2):
                    ws.cell(row=pos, column=corr_idx, value=TagBuilder.safe_str(row[corr_col]))
            self._info(f"  '{space_sheet}': flagged {flagged} possibly-stale space name(s) for review.")
        else:
            self._info(f"  '{space_sheet}': no space-name/equipment-number mismatches found.")

    # ─────────────────────────────────────────────────────────────────────────
    # EquipList/rescuedEquip numbering vs. Discovery mismatch flagging
    # (review-only — never auto-rewritten)
    # ─────────────────────────────────────────────────────────────────────────

    def _load_discovery_name_by_equip_id(self) -> Dict[str, str]:
        """``{equipmentId.lower(): raw equipmentName}`` from Discovery CSV."""
        if not self._disc_path or not self._disc_path.exists():
            return {}
        try:
            disc_df = pd.read_csv(str(self._disc_path), low_memory=False)
        except (PermissionError, IOError, UnicodeDecodeError) as exc:
            self._warn(f"Could not read Discovery CSV for numbering-mismatch check: {exc}")
            return {}
        eid_col = self._find_col(disc_df, [DiscoveryCols.EQUIP_ID, "equipmentId"])
        ename_col = self._find_col(disc_df, DiscoveryCols.EQUIP_ALTS)
        if not eid_col or not ename_col:
            return {}
        out: Dict[str, str] = {}
        for _, row in disc_df.iterrows():
            eid = TagBuilder.safe_str(row.get(eid_col, "")).lower()
            ename = TagBuilder.safe_str(row.get(ename_col, ""))
            if eid and ename and eid not in out:
                out[eid] = ename
        return out

    def _flag_equip_number_mismatches(self, wb) -> None:
        """
        For each EquipList/rescuedEquip row with a ``controllerId``, compare
        its own sequence number against Discovery CSV's raw ``equipmentName``
        number for that SAME controller. A mismatch doesn't necessarily mean
        an error — names are sometimes deliberately renumbered — so this
        only highlights the ``dis`` cell and appends a ``ReviewNotes`` note
        for manual review, never rewrites anything.
        """
        disc_name_by_id = self._load_discovery_name_by_equip_id()
        if not disc_name_by_id:
            return

        total_flagged = 0
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            ws = wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue
            ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            dis_col  = self._find_col(df, EquipListCols.EQUIP_ALTS)
            if not ctrl_col or not dis_col:
                continue

            headers = list(df.columns)
            corr_col_name = EquipListCols.REVIEW_NOTES
            if corr_col_name in headers:
                corr_idx = headers.index(corr_col_name) + 1
            else:
                corr_idx = len(headers) + 1
                ws.cell(row=1, column=corr_idx, value=corr_col_name)
            dis_idx = headers.index(dis_col) + 1

            flagged = 0
            for pos, (_, row) in enumerate(df.iterrows(), start=2):
                ctrl_val = TagBuilder.safe_str(row.get(ctrl_col, "")).lower()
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
                    f"possible numbering mismatch — '{equip_dis}' vs. "
                    f"Discovery equipmentName '{disc_name}'; verify manually"
                )
                existing_note = TagBuilder.safe_str(ws.cell(row=pos, column=corr_idx).value)
                ws.cell(row=pos, column=corr_idx, value=TagBuilder.append_note(existing_note, note))
                highlight_cell(ws, pos, dis_idx, VERIFY_FILL)
                flagged += 1

            if flagged:
                self._info(f"  '{actual}': flagged {flagged} row(s) with possible numbering mismatch vs. Discovery.")
            total_flagged += flagged

        if not total_flagged:
            self._info("  No equipment numbering mismatches found vs. Discovery.")

    # ─────────────────────────────────────────────────────────────────────────
    # VAV <-> parent AHU/RTU relationship tags (ahuRef, vavZone/directZone, rooftop)
    # ─────────────────────────────────────────────────────────────────────────

    def _load_discovery_type_parent_by_equip_id(self) -> Dict[str, Tuple[str, str]]:
        """``{equipmentId.lower(): (equipmentType, equipmentParentId.lower())}`` from Discovery CSV."""
        if not self._disc_path or not self._disc_path.exists():
            return {}
        try:
            disc_df = pd.read_csv(str(self._disc_path), low_memory=False)
        except (PermissionError, IOError, UnicodeDecodeError) as exc:
            self._warn(f"Could not read Discovery CSV for VAV/AHU relationship tagging: {exc}")
            return {}
        eid_col = self._find_col(disc_df, [DiscoveryCols.EQUIP_ID, "equipmentId"])
        etype_col = self._find_col(disc_df, [DiscoveryCols.EQUIP_TYPE, "equipmentType"])
        parent_col = self._find_col(disc_df, ["equipmentParentId"])
        if not eid_col or not etype_col or not parent_col:
            return {}
        out: Dict[str, Tuple[str, str]] = {}
        for _, row in disc_df.iterrows():
            eid = TagBuilder.safe_str(row.get(eid_col, "")).lower()
            etype = TagBuilder.safe_str(row.get(etype_col, ""))
            parent = TagBuilder.safe_str(row.get(parent_col, "")).lower()
            if eid and eid not in out:
                out[eid] = (etype, parent)
        return out

    @staticmethod
    def _equip_code_prefix(dis_val: str) -> str:
        """Bare BB code from a resolved 'dis' (e.g. 'RTU_02' -> 'RTU'), or the whole value if no '_NN' suffix."""
        m = re.match(r"^(.+?)_(\d+)$", dis_val or "")
        return (m.group(1) if m else (dis_val or "")).upper()

    def _resolve_vav_ahu_relationships(self, wb) -> None:
        """
        Uses Discovery CSV's ``equipmentParentId`` to link each VAV to its
        parent AHU/RTU:
          - VAV whose parent is a KNOWN EquipList/rescuedEquip row gets
            ``ahuRef:@<parent id>`` merged into fullTagSet.
          - A parent with at least one such VAV child gets ``vavZone``
            (``directZone`` removed if present); any OTHER AHU/RTU-coded
            equipment (no VAV children) gets ``directZone`` instead
            (``vavZone`` removed if present).
          - RTU-coded equipment gets ``rooftop``; AHU-coded equipment has
            ``rooftop`` removed if present (never added).
        Never guesses — only acts on equipment with a known controllerId
        whose Discovery relationship is itself resolvable to another known
        equipment row.
        """
        disc_info = self._load_discovery_type_parent_by_equip_id()
        if not disc_info:
            self._warn("Discovery CSV not available — VAV/AHU relationship tagging skipped.")
            return

        # Pass 1: load every equip sheet's df + column refs, and build a
        # controllerId -> (sheet_name, df_idx, row id) map across both sheets.
        loaded: Dict[str, Tuple[Worksheet, pd.DataFrame, str, str, str, str, Optional[str]]] = {}
        ctrl_to_loc: Dict[str, Tuple[str, int, str, str]] = {}
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            ws = wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue
            ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            id_col = self._find_col(df, ["id", "Id", "ID"])
            fts_col = self._find_col(df, ["fullTagSet", "fullTagset", "FullTagSet"])
            corr_col = self._find_col(df, [EquipListCols.REVIEW_NOTES])
            if not ctrl_col or not dis_col:
                continue
            if not fts_col:
                fts_col = "fullTagSet"
                df[fts_col] = ""
            if not corr_col:
                corr_col = EquipListCols.REVIEW_NOTES
                df[corr_col] = ""
            for col in (fts_col, corr_col):
                df[col] = df[col].astype(object)
            loaded[actual] = (ws, df, ctrl_col, dis_col, fts_col, corr_col, id_col)
            for idx in df.index:
                ctrl = TagBuilder.safe_str(df.at[idx, ctrl_col]).lower()
                if not ctrl:
                    continue
                rid = TagBuilder.normalize_id(df.at[idx, id_col]) if id_col else ""
                dis_val = TagBuilder.safe_str(df.at[idx, dis_col])
                ctrl_to_loc[ctrl] = (actual, int(idx), rid, dis_val)

        if not ctrl_to_loc:
            return

        # Pass 2: classify VAV children + which parents have one.
        vav_links: List[Tuple[str, int, str]] = []  # (sheet, idx, parent_row_id)
        parents_with_vav: Set[str] = set()  # controllerId.lower()
        for ctrl, (sheet_name, idx, _rid, _dis) in ctrl_to_loc.items():
            info = disc_info.get(ctrl)
            if not info:
                continue
            etype, parent_ctrl = info
            if TagBuilder._normalize_for_match(etype) not in ("vav", "vavbox"):
                continue
            parent_loc = ctrl_to_loc.get(parent_ctrl) if parent_ctrl else None
            if not parent_loc:
                continue
            parent_rid = parent_loc[2]
            # Only link when the parent is ITSELF resolved as a real AHU/RTU
            # — Discovery's equipmentParentId can also point at a non-
            # equipment grouping entity (e.g. a VAS clustered-point object),
            # which must never be mistaken for the physical parent unit.
            if not parent_rid or self._equip_code_prefix(parent_loc[3]) not in ("AHU", "RTU"):
                continue
            vav_links.append((sheet_name, idx, parent_rid))
            parents_with_vav.add(parent_ctrl)

        changed_by_sheet: Dict[str, Set[int]] = {s: set() for s in loaded}

        # Apply ahuRef to each linked VAV.
        for sheet_name, idx, parent_rid in vav_links:
            _ws, df, _ctrl_col, _dis_col, fts_col, corr_col, _id_col = loaded[sheet_name]
            existing = TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
            merged, changed = TagBuilder.merge_preserving_existing(existing, [f"ahuRef:@{parent_rid}"])
            if changed:
                df.at[idx, fts_col] = ",".join(TagBuilder.dedupe_tags(merged))
                df.at[idx, corr_col] = TagBuilder.append_note(
                    df.at[idx, corr_col], f"added ahuRef:@{parent_rid} (resolved via Discovery equipmentParentId)"
                )
                changed_by_sheet[sheet_name].add(idx)

        # Apply vavZone/directZone + rooftop to AHU/RTU-coded equipment.
        for sheet_name, (ws, df, ctrl_col, dis_col, fts_col, corr_col, _id_col) in loaded.items():
            for idx in df.index:
                ctrl = TagBuilder.safe_str(df.at[idx, ctrl_col]).lower()
                code = self._equip_code_prefix(TagBuilder.safe_str(df.at[idx, dis_col]))
                if code not in ("AHU", "RTU"):
                    continue
                existing = TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
                lower_existing = [t.lower() for t in existing]
                notes: List[str] = []
                changed = False

                has_vav_child = ctrl in parents_with_vav
                want_zone, drop_zone = ("vavzone", "directzone") if has_vav_child else ("directzone", "vavzone")
                want_tag = "vavZone" if has_vav_child else "directZone"
                if want_zone not in lower_existing:
                    existing.append(want_tag)
                    notes.append(f"added {want_tag}")
                    changed = True
                if drop_zone in lower_existing:
                    existing = [t for t in existing if t.lower() != drop_zone]
                    notes.append(f"removed {'vavZone' if drop_zone == 'vavzone' else 'directZone'}")
                    changed = True

                lower_existing = [t.lower() for t in existing]
                if code == "RTU" and "rooftop" not in lower_existing:
                    existing.append("rooftop")
                    notes.append("added rooftop")
                    changed = True
                elif code == "AHU" and "rooftop" in lower_existing:
                    existing = [t for t in existing if t.lower() != "rooftop"]
                    notes.append("removed rooftop (AHU, not RTU)")
                    changed = True

                if changed:
                    df.at[idx, fts_col] = ",".join(TagBuilder.dedupe_tags(existing))
                    df.at[idx, corr_col] = TagBuilder.append_note(df.at[idx, corr_col], "; ".join(notes))
                    changed_by_sheet[sheet_name].add(idx)

        # Write back changed rows only.
        total_changed = 0
        for sheet_name, (ws, df, _ctrl_col, _dis_col, fts_col, corr_col, _id_col) in loaded.items():
            changed_idxs = changed_by_sheet[sheet_name]
            if not changed_idxs:
                continue
            headers = list(df.columns)
            fts_idx = headers.index(fts_col) + 1
            corr_idx = headers.index(corr_col) + 1
            for j, col in enumerate(headers, start=1):
                ws.cell(row=1, column=j, value=col)
            for pos, (df_idx, row) in enumerate(df.iterrows(), start=2):
                if int(df_idx) not in changed_idxs:
                    continue
                ws.cell(row=pos, column=fts_idx, value=TagBuilder.safe_str(row[fts_col]))
                highlight_cell(ws, pos, fts_idx, CHANGED_FILL)
                ws.cell(row=pos, column=corr_idx, value=TagBuilder.safe_str(row[corr_col]))
            total_changed += len(changed_idxs)

        if total_changed:
            self._info(f"  VAV/AHU relationship tagging: updated {total_changed} equipment row(s).")
        else:
            self._info("  VAV/AHU relationship tagging: no changes needed.")

    # Equipment TYPE/name keywords treated as "airside equipment that can be
    # fed by water" for the Waterside Mapping Guidelines' Airside Linkages
    # section (AHU/FCU/MAU/RTU/UH coils, VAV reheat coils).
    _AIRSIDE_TYPE_KEYWORDS: Tuple[str, ...] = ("ahu", "fcu", "mau", "rtu", "uh", "vav")
    _HX_KEYWORD_RE = re.compile(r"\b(hx|hex|heat\s*exchanger)\b", re.IGNORECASE)

    def _resolve_airside_water_refs(self, wb) -> None:
        """
        Waterside Mapping Guidelines 'Airside Linkages': airside equipment
        fed by water (AHU/FCU/MAU/RTU/VAV reheat, etc.) gets a
        ``hotCoilRef``/``chilledCoilRef`` tag (BBAI standard) merged into
        fullTagSet when Discovery CSV shows a hot/chilled water valve or
        coil point for that equipment's controllerId — resolved to the real
        water-Loop (preferred, being the closer layer) or Plant id when
        exactly one unambiguous candidate exists in the project; otherwise
        left as a bare tag and flagged for manual review. Never guessed.
        """
        points_by_equip = self._load_discovery_points_by_equip()
        if not points_by_equip:
            self._warn(
                "Discovery CSV has no usable current-value column — airside "
                "water-coil ref resolution skipped (bare tags would need "
                "manual verification anyway, so nothing added)."
            )
            return

        loaded: Dict[str, Tuple[Worksheet, pd.DataFrame, str, str, str]] = {}
        water_index: Dict[str, List[str]] = {}
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            ws = wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            id_col = self._find_col(df, ["id", "Id", "ID"])
            type_col = self._find_col(df, ["equipment_type", "asset_type", "equipmentType"])
            ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            fts_col = self._find_col(df, ["fullTagSet", "fullTagset", "FullTagSet"])
            corr_col = self._find_col(df, [EquipListCols.REVIEW_NOTES])
            if not dis_col or not id_col or not ctrl_col:
                continue
            if not fts_col:
                fts_col = "fullTagSet"
                df[fts_col] = ""
            if not corr_col:
                corr_col = EquipListCols.REVIEW_NOTES
                df[corr_col] = ""
            for col in (fts_col, corr_col):
                df[col] = df[col].astype(object)
            loaded[actual] = (ws, df, ctrl_col, fts_col, corr_col)
            idx_index = TagBuilder.build_water_system_index(df, dis_col, id_col, type_col or "")
            for cat, ids in idx_index.items():
                water_index.setdefault(cat, []).extend(ids)

        if not loaded:
            return

        # BBAI standard: coil refs point at the water LOOP (e.g. AHU_01
        # chilledCoilRef:<CHILLED_W id>) — never at the plant.
        loop_candidates = {
            "hotCoilRef": water_index.get("hotWaterLoop", []),
            "chilledCoilRef": water_index.get("chilledWaterLoop", []),
        }

        changed_by_sheet: Dict[str, Set[int]] = {s: set() for s in loaded}
        for sheet_name, (ws, df, ctrl_col, fts_col, corr_col) in loaded.items():
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            type_col = self._find_col(df, ["equipment_type", "asset_type", "equipmentType"])
            id_col = self._find_col(df, ["id", "Id", "ID"])
            for idx in df.index:
                text = f"{TagBuilder.safe_str(df.at[idx, dis_col])} " \
                       f"{TagBuilder.safe_str(df.at[idx, type_col]) if type_col else ''}".lower()
                if not any(k in text for k in self._AIRSIDE_TYPE_KEYWORDS):
                    continue
                ctrl = TagBuilder.safe_str(df.at[idx, ctrl_col]).lower()
                disc_points = points_by_equip.get(ctrl, [])
                if not disc_points:
                    continue
                combined = " ".join(f"{n} {v}" for n, v in disc_points).lower()
                new_tags: List[str] = []
                if any(k in combined for k in ("hot water", "heating valve", "heating coil", "hw valve", "hw coil", "reheat")):
                    new_tags.append("hotCoilRef")
                if any(k in combined for k in ("chilled water", "cooling valve", "cooling coil", "chw valve", "chw coil")):
                    new_tags.append("chilledCoilRef")
                if not new_tags:
                    continue

                existing = TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
                merged, fts_changed = TagBuilder.merge_preserving_existing(existing, new_tags)
                if not fts_changed:
                    continue
                own_id = TagBuilder.normalize_id(df.at[idx, id_col]) if id_col else ""
                resolved: List[str] = []
                notes: List[str] = []
                for t in merged:
                    key = t.split(":", 1)[0].strip()
                    if ":" in t or key not in loop_candidates:
                        resolved.append(t)
                        continue
                    cands = [c for c in loop_candidates[key] if c != own_id]
                    if len(cands) == 1:
                        resolved.append(f"{key}:{cands[0]}")
                        notes.append(f"filled {key}:{cands[0]}")
                    elif len(cands) > 1:
                        resolved.append(t)
                        notes.append(f"{key}: multiple water sources found ({','.join(cands)}) — verify which one feeds this equipment")
                    else:
                        resolved.append(t)
                        notes.append(f"{key}: no hot/chilled water loop detected in project")
                df.at[idx, fts_col] = ",".join(TagBuilder.dedupe_tags(resolved))
                note = "airside water-coil ref added per Waterside Mapping Guidelines (Discovery CSV coil/valve point detected)"
                if notes:
                    note += "; " + "; ".join(notes)
                df.at[idx, corr_col] = TagBuilder.append_note(df.at[idx, corr_col], note)
                changed_by_sheet[sheet_name].add(int(idx))

        total_changed = 0
        for sheet_name, (ws, df, _ctrl_col, fts_col, corr_col) in loaded.items():
            changed_idxs = changed_by_sheet[sheet_name]
            if not changed_idxs:
                continue
            headers = list(df.columns)
            fts_idx = headers.index(fts_col) + 1
            corr_idx = headers.index(corr_col) + 1
            for j, col in enumerate(headers, start=1):
                ws.cell(row=1, column=j, value=col)
            for pos, (df_idx, row) in enumerate(df.iterrows(), start=2):
                if int(df_idx) not in changed_idxs:
                    continue
                ws.cell(row=pos, column=fts_idx, value=TagBuilder.safe_str(row[fts_col]))
                highlight_cell(ws, pos, fts_idx, CHANGED_FILL)
                ws.cell(row=pos, column=corr_idx, value=TagBuilder.safe_str(row[corr_col]))
            total_changed += len(changed_idxs)

        if total_changed:
            self._info(f"  Airside water-coil ref tagging: updated {total_changed} equipment row(s).")
        else:
            self._info("  Airside water-coil ref tagging: no changes needed.")

    def _apply_heating_cooling_tags(self, wb) -> None:
        """
        Adds the heating / cooling tags each VAV / AHU / RTU / FCU / unit
        heater needs (dxCool, chilledWaterCool, hotWaterReheat, elecHeat,
        gasHeat, coolOnly ...) to fullTagSet, from the equipment's own points,
        its Discovery valve/coil companion equipment and the rest of the site.
        See ``utils.heating_cooling_tags`` for the rules. Changed cells are
        highlighted light green; conflicts with existing tags are flagged orange.
        """
        disc_df = None
        if self._disc_path and self._disc_path.exists():
            try:
                disc_df = pd.read_csv(str(self._disc_path), low_memory=False)
            except (PermissionError, IOError, UnicodeDecodeError) as exc:
                self._warn(f"Could not read Discovery CSV for heating/cooling tags: {exc}")
        else:
            self._info("  Heating/cooling tags: no Discovery CSV supplied — using workbook points only.")

        master_df = None
        if self._flat_path and self._flat_path.exists():
            xl = pd.ExcelFile(str(self._flat_path))
            if FlatNameConvention.EQUIP_SHEET in xl.sheet_names:
                master_df = xl.parse(FlatNameConvention.EQUIP_SHEET)

        HeatingCoolingTagger(wb, disc_df, master_df, log=self._info).run()

    def _apply_heat_exchanger_tags(self, wb) -> None:
        """
        Waterside Mapping Guidelines 'Heat Exchangers' section: identifies
        which water side (Hot Water or Chilled Water) a Heat Exchanger
        equipment sits on, from its own dis/type wording or, failing that,
        its Discovery CSV points' names/values — merging 'hot,water' or
        'chilled,water' tags (plus the general 'hvac,heatExchanger' tag)
        when exactly one side is indicated. When both or neither side can
        be determined, the general tag is still added but the side is left
        unresolved with a review note (never guessed).
        """
        points_by_equip = self._load_discovery_points_by_equip()

        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            ws = wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            type_col = self._find_col(df, ["equipment_type", "asset_type", "equipmentType"])
            ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            fts_col = self._find_col(df, ["fullTagSet", "fullTagset", "FullTagSet"])
            corr_col = self._find_col(df, [EquipListCols.REVIEW_NOTES])
            if not dis_col:
                continue
            if not fts_col:
                fts_col = "fullTagSet"
                df[fts_col] = ""
            if not corr_col:
                corr_col = EquipListCols.REVIEW_NOTES
                df[corr_col] = ""
            for col in (fts_col, corr_col):
                df[col] = df[col].astype(object)

            changed_idxs: Set[int] = set()
            for idx in df.index:
                own_text = f"{TagBuilder.safe_str(df.at[idx, dis_col])} " \
                           f"{TagBuilder.safe_str(df.at[idx, type_col]) if type_col else ''}"
                if not self._HX_KEYWORD_RE.search(own_text):
                    continue
                ctrl = TagBuilder.safe_str(df.at[idx, ctrl_col]).lower() if ctrl_col else ""
                disc_points = points_by_equip.get(ctrl, []) if ctrl else []
                probe_text = f"{own_text} " + " ".join(f"{n} {v}" for n, v in disc_points)
                probe_lower = probe_text.lower()
                is_hot = any(k in probe_lower for k in ("hot water", "hot_w", "heating"))
                is_chilled = any(k in probe_lower for k in ("chilled water", "chilled_w", "cooling"))

                new_tags = ["hvac", "heatExchanger"]
                side_note = ""
                if is_hot and not is_chilled:
                    new_tags += ["hot", "water"]
                elif is_chilled and not is_hot:
                    new_tags += ["chilled", "water"]
                else:
                    side_note = (
                        "Heat Exchanger water side (Hot or Chilled) could not be determined "
                        "automatically — verify manually and add 'hot,water' or 'chilled,water' tags"
                    )

                existing = TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
                merged, changed = TagBuilder.merge_preserving_existing(existing, new_tags)
                if not changed and not side_note:
                    continue
                if changed:
                    df.at[idx, fts_col] = ",".join(TagBuilder.dedupe_tags(merged))
                note = "applied Heat Exchanger tags per Waterside Mapping Guidelines"
                if side_note:
                    note += f"; {side_note}"
                df.at[idx, corr_col] = TagBuilder.append_note(df.at[idx, corr_col], note)
                changed_idxs.add(int(idx))

            if not changed_idxs:
                continue
            headers = list(df.columns)
            fts_idx = headers.index(fts_col) + 1
            corr_idx = headers.index(corr_col) + 1
            for j, col in enumerate(headers, start=1):
                ws.cell(row=1, column=j, value=col)
            for pos, (df_idx, row) in enumerate(df.iterrows(), start=2):
                if int(df_idx) not in changed_idxs:
                    continue
                ws.cell(row=pos, column=fts_idx, value=TagBuilder.safe_str(row[fts_col]))
                highlight_cell(ws, pos, fts_idx, CHANGED_FILL)
                ws.cell(row=pos, column=corr_idx, value=TagBuilder.safe_str(row[corr_col]))
            self._info(f"  Heat Exchanger tagging: updated {len(changed_idxs)} equipment row(s) in '{actual}'.")

    # ─────────────────────────────────────────────────────────────────────────
    # Per-sheet sync
    # ─────────────────────────────────────────────────────────────────────────

    def _sync_sheet(
        self,
        ws: Worksheet,
        by_controller: Dict[str, Tuple[str, str]],
        by_id: Dict[str, Tuple[str, str]],
        options: EquipSyncOptions,
    ) -> None:
        df = self._ws_to_df(ws)
        if df.empty:
            return

        ctrl_col  = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
        equid_col = self._find_col(df, ["equipId", "EquipId", "equip_id"])
        dis_col   = self._find_col(df, PointListCols.DIS_ALTS)
        otype_col = "objectType" if "objectType" in df.columns else None
        unit_col  = "unit"       if "unit"       in df.columns else None
        corr_col  = self._find_col(df, [PointListCols.VALIDATION_NOTES])

        # Avoid pandas dtype-coercion errors (e.g. a numeric-looking equipId
        # column inferred as float64) when writing string/mixed values back.
        for col in (ctrl_col, equid_col, dis_col, corr_col):
            if col:
                df[col] = df[col].astype(object)

        dis_changed: Set[int] = set()
        ref_changed = 0
        dis_renamed = 0

        for idx in df.index:
            row = df.loc[idx]
            ctrl = TagBuilder.safe_str(row.get(ctrl_col, "")).lower() if ctrl_col else ""
            eid  = TagBuilder.normalize_id(row.get(equid_col, "")) if equid_col else ""

            resolved = by_controller.get(ctrl) if ctrl else None
            if resolved is None and eid:
                resolved = by_id.get(eid)
            if resolved is None:
                continue  # no reliable equipment join for this row — leave untouched

            canonical_id, canonical_dis = resolved
            notes: List[str] = []

            if options.backfill_refs:
                if equid_col and canonical_id and eid != canonical_id:
                    df.at[idx, equid_col] = canonical_id
                    notes.append(f"equipId synced to {canonical_id}")
                    ref_changed += 1
                if ctrl_col and not ctrl:
                    # Only fill a BLANK controllerId — never overwrite one
                    # that's already set, since it IS the join key.
                    by_cid = by_id.get(eid, ("", ""))[0] if eid else ""
                    if by_cid:
                        df.at[idx, ctrl_col] = by_cid

            if options.update_point_dis and dis_col:
                new_dis = self._rename_equip_segment(
                    TagBuilder.safe_str(row.get(dis_col, "")),
                    canonical_dis,
                    TagBuilder.safe_str(row.get(otype_col, "")) if otype_col else "",
                    TagBuilder.safe_str(row.get(unit_col, "")) if unit_col else "",
                )
                if new_dis and new_dis != row.get(dis_col, ""):
                    df.at[idx, dis_col] = new_dis
                    notes.append(f"equip name in dis synced to '{canonical_dis}'")
                    dis_changed.add(int(idx))
                    dis_renamed += 1

            if notes and corr_col:
                df.at[idx, corr_col] = TagBuilder.append_note(
                    df.at[idx, corr_col], "; ".join(notes)
                )

        self._write_back(ws, df, dis_col, dis_changed)
        self._info(
            f"  '{ws.title}': {dis_renamed} dis value(s) resynced, "
            f"{ref_changed} equipId reference(s) backfilled."
        )

    @staticmethod
    def _rename_equip_segment(
        old_dis: str, canonical_equip: str, otype: str, unit: str,
    ) -> Optional[str]:
        """
        Rebuild ``old_dis`` with its equip-name segment replaced by
        *canonical_equip*, preserving the device-number prefix and the
        point-name/objectType/unit suffix.

        Standard format: ``<device_no>-<equip>-<PKEY>-<objectType>-<unit>``.
        The equip-name segment can itself contain hyphens (so it can't be
        found by position alone from the front) — but PKEY/objectType/unit
        tokens never do (this codebase's naming convention always uses
        underscores inside those, never hyphens), so objectType/unit are
        stripped reliably from the END, and PKEY is whatever's left just
        before them. Everything between the device-number and PKEY (however
        many hyphen-segments that spans) is the OLD equip name being
        replaced. Returns ``None`` (leaves dis untouched) when the format
        can't be confidently recognised, or the row's own otype/unit values
        don't match the dis's trailing segments.
        """
        if not old_dis or not canonical_equip:
            return None
        parts = old_dis.split("-")
        if len(parts) < 4:
            return None  # too short to safely contain device_no+equip+pkey+otype+unit

        device_no = parts[0] if parts[0].isdigit() else ""
        dis_otype, dis_unit = parts[-2], parts[-1]
        if otype and dis_otype.lower() != otype.lower():
            return None
        if unit and dis_unit.lower() != unit.lower():
            return None

        pkey = parts[-3]
        segments = [s for s in (device_no, canonical_equip, pkey, dis_otype, dis_unit) if s]
        return "-".join(segments)

    # ─────────────────────────────────────────────────────────────────────────
    # Sheet writer
    # ─────────────────────────────────────────────────────────────────────────

    def _write_back(
        self,
        ws: Worksheet,
        df: pd.DataFrame,
        dis_col: Optional[str],
        dis_changed: Set[int],
    ) -> None:
        headers = list(df.columns)
        equipid_col_name = self._find_col(df, ["equipId", "EquipId", "equip_id"])
        id_col_name      = self._find_col(df, ["id", "Id", "ID"])
        dis_idx = (headers.index(dis_col) + 1) if dis_col and dis_col in headers else None

        for j, col in enumerate(headers, start=1):
            ws.cell(row=1, column=j, value=col)
        for i, (df_idx, row) in enumerate(df.iterrows(), start=2):
            for j, col in enumerate(headers, start=1):
                val = row[col]
                if val is None or val == "":
                    cell = ws.cell(row=i, column=j, value="")
                    if col in (equipid_col_name, id_col_name):
                        cell.number_format = '0'
                elif col in (equipid_col_name, id_col_name):
                    sval = TagBuilder.safe_str(val)
                    try:
                        fval = float(sval)
                        num_val = int(fval) if fval.is_integer() else fval
                        cell = ws.cell(row=i, column=j, value=num_val)
                    except (ValueError, TypeError):
                        cell = ws.cell(row=i, column=j, value=sval)
                    cell.number_format = '0'
                else:
                    ws.cell(row=i, column=j, value=str(val))
            if int(df_idx) in dis_changed and dis_idx:
                highlight_cell(ws, i, dis_idx, CHANGED_FILL)

    # ─────────────────────────────────────────────────────────────────────────
    # Informative-tag CHOICE group resolution (e.g. [singleDuct, dualDuct])
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _parse_bracket_groups(raw: str) -> List[List[str]]:
        """Extract each ``[a, b, c]`` choice group as a list of candidate tags."""
        groups = []
        for m in re.findall(r"\[([^\]]+)\]", raw or ""):
            candidates = [c.strip() for c in m.split(",") if c.strip()]
            if candidates:
                groups.append(candidates)
        return groups

    def _load_equip_master_informative_lookup(self) -> Dict[str, str]:
        """``{equip_type.lower(): raw informative-tags string}`` from Equipment Master."""
        if not self._flat_path or not self._flat_path.exists():
            return {}
        xl = pd.ExcelFile(str(self._flat_path))
        if FlatNameConvention.EQUIP_SHEET not in xl.sheet_names:
            return {}
        equip_master_df = xl.parse(FlatNameConvention.EQUIP_SHEET)
        type_col = self._find_col(equip_master_df, FlatNameConvention.EQUIP_TYPE_ALTS)
        tags_col = FlatNameConvention.EQUIP_INFORMATIVE_TAGS_COL
        if not type_col or tags_col not in equip_master_df.columns:
            return {}
        lookup: Dict[str, str] = {}
        for _, row in equip_master_df.iterrows():
            etype = TagBuilder.safe_str(row.get(type_col, ""))
            raw   = TagBuilder.safe_str(row.get(tags_col, ""))
            if etype and raw:
                lookup[etype.lower()] = raw
        return lookup

    def _load_discovery_points_by_equip(self) -> Dict[str, List[Tuple[str, str]]]:
        """
        ``{equipmentId.lower(): [(point_name, current_value_text), ...]}`` —
        only points with a non-blank current-value-like column are useful
        signals here, so rows without one are simply omitted (never guessed).
        """
        index: Dict[str, List[Tuple[str, str]]] = {}
        if not self._disc_path or not self._disc_path.exists():
            return index
        try:
            disc_df = pd.read_csv(str(self._disc_path), low_memory=False)
        except (PermissionError, IOError, UnicodeDecodeError) as exc:
            self._warn(f"Could not read Discovery CSV for informative-tag resolution: {exc}")
            return index

        eid_col = self._find_col(disc_df, [DiscoveryCols.EQUIP_ID, "equipmentId"])
        name_col = self._find_col(disc_df, DiscoveryCols.TIS_ALTS)
        val_col = self._find_col(
            disc_df, ["currentValue", "curVal", "CurrentValue", "current_value", "value", "Value"]
        )
        if not eid_col or not val_col:
            return index  # no real-time value column available in this export

        for _, row in disc_df.iterrows():
            val = TagBuilder.safe_str(row.get(val_col, ""))
            eid = TagBuilder.safe_str(row.get(eid_col, "")).lower()
            if not val or not eid:
                continue
            name = TagBuilder.safe_str(row.get(name_col, "")) if name_col else ""
            index.setdefault(eid, []).append((name, val))
        return index

    @staticmethod
    def _resolve_bracket_group(
        candidates: List[str], disc_points: List[Tuple[str, str]],
    ) -> Optional[Tuple[str, str, str]]:
        """
        Picks the single candidate tag best supported by this equipment's
        real Discovery point name/current-value text, by scoring each
        candidate's own camelCase words against each point's combined
        name+value text (word-boundary match). Returns
        ``(chosen_tag, point_name, point_value)`` or ``None`` when no
        candidate scores strictly higher than every other candidate.
        """
        best: Tuple[int, str, str, str] = (0, "", "", "")
        second_best_score = 0
        for point_name, value in disc_points:
            haystack_text = f"{point_name} {value}".lower()
            for cand in candidates:
                words = TagBuilder.split_camel_words(cand)
                if not words:
                    continue
                score = sum(
                    1 for w in words
                    if len(w) >= 3 and re.search(rf"\b{re.escape(w)}", haystack_text)
                )
                if score > best[0]:
                    second_best_score = best[0]
                    best = (score, cand, point_name, value)
                elif score > 0 and cand != best[1] and score > second_best_score:
                    second_best_score = score

        if best[0] == 0 or best[0] <= second_best_score:
            return None  # no signal, or tied/ambiguous between candidates
        return best[1], best[2], best[3]

    def _resolve_informative_tag_choices(self, wb) -> None:
        """
        For every equipment row, parses Equipment Master's informative-tags
        bracket CHOICE groups (keyed off the equipment's CURRENT 'dis'/type)
        and either adds the single best-supported candidate (flagged for
        review) or — when no Discovery CSV value signal is available/
        conclusive — inserts the full bracket text verbatim so a human can
        pick, same as the existing Essential-tags bracket convention.
        """
        informative_lookup = self._load_equip_master_informative_lookup()
        if not informative_lookup:
            self._info(
                "  Informative tag-choice resolution skipped — Equipment Master "
                f"'{FlatNameConvention.EQUIP_INFORMATIVE_TAGS_COL}' column not available."
            )
            return

        points_by_equip = self._load_discovery_points_by_equip()
        if not points_by_equip:
            self._info(
                "  No Discovery CSV current-value column available — informative "
                "tag choices will be inserted as bracket text for manual pick only."
            )

        resolved_count = 0
        unresolved_count = 0
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            ws = wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue

            dis_col  = self._find_col(df, EquipListCols.EQUIP_ALTS)
            ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            fts_col  = self._find_col(
                df, ["fullTagSet", "FullTagSet", "fullTagset", "Fulltagset", "tags", "Tags"]
            )
            corr_col = self._find_col(df, [EquipListCols.REVIEW_NOTES])
            if not dis_col or not fts_col:
                continue
            if not corr_col:
                corr_col = EquipListCols.REVIEW_NOTES
                df[corr_col] = ""
            df[fts_col] = df[fts_col].astype(object)
            df[corr_col] = df[corr_col].astype(object)

            changed: Set[int] = set()
            for idx in df.index:
                dis = TagBuilder.safe_str(df.at[idx, dis_col])
                if not dis:
                    continue
                raw_informative = informative_lookup.get(dis.lower(), "")
                if not raw_informative:
                    for k, v in informative_lookup.items():
                        if k in dis.lower() or dis.lower() in k:
                            raw_informative = v
                            break
                if not raw_informative:
                    continue
                groups = self._parse_bracket_groups(raw_informative)
                if not groups:
                    continue

                ctrl = TagBuilder.safe_str(df.at[idx, ctrl_col]).lower() if ctrl_col else ""
                disc_points = points_by_equip.get(ctrl, [])

                current_tags = TagBuilder.split_tags(TagBuilder.safe_str(df.at[idx, fts_col]))
                current_lower = {t.strip().lower() for t in current_tags}
                notes: List[str] = []
                row_changed = False

                for group in groups:
                    group_lower = {c.lower() for c in group}
                    if current_lower & group_lower:
                        continue  # a choice from this group is already present
                    bracket_text = "[" + ", ".join(group) + "]"
                    if bracket_text.lower() in current_lower:
                        continue  # raw choice-list placeholder already inserted

                    resolved = self._resolve_bracket_group(group, disc_points) if disc_points else None
                    if resolved:
                        tag, point_name, value = resolved
                        current_tags.append(tag)
                        current_lower.add(tag.lower())
                        notes.append(
                            f"inferred '{tag}' from Discovery point '{point_name}' "
                            f"= '{value}' — verify"
                        )
                        resolved_count += 1
                    else:
                        current_tags.append(bracket_text)
                        current_lower.add(bracket_text.lower())
                        notes.append(f"choose one from {bracket_text} — needs manual review")
                        unresolved_count += 1
                    row_changed = True

                if row_changed:
                    std_tags, _ = TagBuilder.standardize_ref_tags(current_tags)
                    df.at[idx, fts_col] = ",".join(TagBuilder.dedupe_tags(std_tags))
                    df.at[idx, corr_col] = TagBuilder.append_note(
                        df.at[idx, corr_col], "; ".join(notes)
                    )
                    changed.add(int(idx))

            if changed:
                headers = list(df.columns)
                fts_idx = headers.index(fts_col) + 1
                corr_idx = headers.index(corr_col) + 1 if corr_col in headers else None
                for j, col in enumerate(headers, start=1):
                    ws.cell(row=1, column=j, value=col)
                for pos, (df_idx, row) in enumerate(df.iterrows(), start=2):
                    if int(df_idx) in changed:
                        ws.cell(row=pos, column=fts_idx, value=TagBuilder.safe_str(row[fts_col]))
                        if corr_idx:
                            ws.cell(row=pos, column=corr_idx, value=TagBuilder.safe_str(row[corr_col]))
                        highlight_cell(ws, pos, fts_idx, CHANGED_FILL)

        self._info(
            f"  Informative tag choices: {resolved_count} resolved from Discovery "
            f"data, {unresolved_count} inserted as bracket text for manual review."
        )

    # ─────────────────────────────────────────────────────────────────────────
    # Chiller Plant reference (optional, gated on Chiller Plant Manager detection)
    # ─────────────────────────────────────────────────────────────────────────

    # Relationship Ref tags this reference file uses that unambiguously name a
    # SINGLE real-world role (a project only ever has one) — safe to
    # auto-resolve to that equipment's id when exactly one match exists.
    # Loop refs (plantPrimaryLoopRef/etc.) and ahuRef/equipRef are
    # deliberately excluded — a project can have multiple loops/AHUs, so
    # resolving one would be a guess, not a fact.
    _UNAMBIGUOUS_REF_TARGETS: Dict[str, str] = {
        "chilledwaterplantref": "chilled water plant",
        "hotwaterplantref": "hot water plant",
        "condenserwaterplantref": "condenser water plant",
        "elecmeterref": "electrical meter",
        "watermeterref": "water flow meter",
    }

    def _load_chiller_plant_lookup(
        self,
    ) -> List[Tuple[str, str, str, str, str]]:
        """
        Returns a list of ``(general_name, bb_prefix, general_tags,
        informative_tags, relationship_tags)`` tuples from the Chiller Plant
        reference, one per row — ``general_name`` is kept as its raw,
        space-separated text (NOT normalized) since matching tokenizes it.
        """
        if not self._chiller_path or not self._chiller_path.exists():
            return []
        try:
            xl = pd.ExcelFile(str(self._chiller_path))
            sheet = (
                ChillerPlantReference.SHEET_NAME
                if ChillerPlantReference.SHEET_NAME in xl.sheet_names
                else xl.sheet_names[0]
            )
            df = xl.parse(sheet)
        except (PermissionError, IOError, ValueError) as exc:
            self._warn(f"Could not read Chiller Plant reference: {exc}")
            return []

        name_col = ChillerPlantReference.GENERAL_NAME_COL
        if name_col not in df.columns:
            self._warn(
                f"'{name_col}' column not found in Chiller Plant reference — skipped."
            )
            return []

        rows: List[Tuple[str, str, str, str, str]] = []
        for _, row in df.iterrows():
            general_name = TagBuilder.safe_str(row.get(name_col, ""))
            if not general_name:
                continue
            bb_system = TagBuilder.safe_str(row.get(ChillerPlantReference.BB_SYSTEM_COL, ""))
            bb_prefix = re.sub(r"_X$", "", bb_system, flags=re.IGNORECASE).strip("_")
            general_tags = TagBuilder.safe_str(row.get(ChillerPlantReference.GENERAL_TAGS_COL, ""))
            informative_tags = TagBuilder.safe_str(row.get(ChillerPlantReference.INFORMATIVE_TAGS_COL, ""))
            relationship_tags = TagBuilder.safe_str(row.get(ChillerPlantReference.RELATIONSHIP_TAGS_COL, ""))
            rows.append((
                general_name,
                bb_prefix or TagBuilder._normalize_for_match(general_name).upper(),
                general_tags, informative_tags, relationship_tags,
            ))
        return rows

    @staticmethod
    def _plant_manager_detected(wb) -> bool:
        """True if any equipment name/type in EquipList/rescuedEquip mentions
        a Chiller Plant Manager — the gate for consulting this reference at all."""
        for sheet_name in _EQUIP_SHEETS:
            actual = BaseProcessor._find_sheet(wb, sheet_name)
            if not actual:
                continue
            df = BaseProcessor._ws_to_df(wb[actual])
            if df.empty:
                continue
            dis_col = BaseProcessor._find_col(df, EquipListCols.EQUIP_ALTS)
            type_col = BaseProcessor._find_col(df, ["equipment_type", "asset_type", "equipmentType"])
            for col in (dis_col, type_col):
                if not col:
                    continue
                for val in df[col]:
                    text = TagBuilder.safe_str(val).lower()
                    if any(sig in text for sig in ChillerPlantReference.PLANT_MANAGER_SIGNALS):
                        return True
        return False

    # Common real-world BMS shorthand for chiller-plant equipment, expanded to
    # the full English words used in the reference's 'General Equipment Name'
    # column before token matching (e.g. 'CHWP' -> 'chilled water pump', so
    # 'Primary CHWP 1' matches 'Primary Chilled Water Pumps'). Kept narrow and
    # one-directional (CHW*/CHWP = chilled, CW*/CWP = condenser) — the
    # dis-first/type-fallback matching order below avoids the two colliding
    # even when a project's own asset_type field uses looser terminology.
    _HVAC_ABBREV_EXPANSIONS: Dict[str, str] = {
        "chwp": "chilled water pump", "chw": "chilled water",
        "chws": "chilled water", "chwr": "chilled water",
        "cwp": "condenser water pump", "cw": "condenser water",
        "cws": "condenser water", "cwr": "condenser water",
        "ct": "cooling tower", "cts": "cooling tower",
        "hx": "heat exchanger", "hex": "heat exchanger",
        "chlr": "chiller", "cond": "condenser",
        "pri": "primary", "sec": "secondary", "tert": "tertiary", "ter": "tertiary",
    }
    _QUALIFIER_WORDS = ("primary", "secondary", "tertiary")

    @classmethod
    def _expand_tokens(cls, text: str) -> Set[str]:
        """Tokenize + expand known HVAC abbreviations + light plural-stem."""
        tokens: Set[str] = set()
        for raw_tok in re.split(r"[^a-z0-9]+", (text or "").lower()):
            if not raw_tok:
                continue
            expansion = cls._HVAC_ABBREV_EXPANSIONS.get(raw_tok)
            if expansion:
                tokens.update(expansion.split())
            else:
                tokens.add(raw_tok[:-1] if raw_tok.endswith("s") and len(raw_tok) > 3 else raw_tok)
        return tokens

    @classmethod
    def _score_chiller_plant_match(
        cls, text: str, rows: List[Tuple[str, str, str, str, str]],
    ) -> Optional[Tuple[str, str, str, str]]:
        """
        Token-overlap match of *text* against each reference row's own
        General Equipment Name (also tokenized/stemmed, no abbreviation
        expansion needed there since it's already plain English). A row only
        qualifies when ALL of its own defining words (excluding a Primary/
        Secondary/Tertiary qualifier, handled separately) are present in
        *text*'s expanded tokens — prevents weak single-word matches like
        'water' alone matching every water-related row. When *text* states an
        explicit qualifier, rows with a DIFFERENT qualifier are excluded
        entirely (never cross-match Primary to Secondary); when *text* has no
        qualifier, a 'Primary' row is preferred as the sensible default.
        """
        candidate_tokens = cls._expand_tokens(text)
        if not candidate_tokens:
            return None
        candidate_qualifier = next((q for q in cls._QUALIFIER_WORDS if q in candidate_tokens), None)

        best: Optional[Tuple[str, str, str, str]] = None
        best_score = 0
        best_core_len = 0
        for general_name, bb_prefix, general_tags, informative_tags, relationship_tags in rows:
            ref_tokens = cls._expand_tokens(general_name)
            if not ref_tokens:
                continue
            ref_qualifier = next((q for q in cls._QUALIFIER_WORDS if q in ref_tokens), None)
            ref_core = ref_tokens - {ref_qualifier} if ref_qualifier else ref_tokens
            if not ref_core or not ref_core.issubset(candidate_tokens):
                continue
            if candidate_qualifier and ref_qualifier and candidate_qualifier != ref_qualifier:
                continue  # e.g. candidate says 'Secondary', this row is 'Primary'

            score = len(ref_core)
            if candidate_qualifier and candidate_qualifier == ref_qualifier:
                score += 1  # explicit qualifier agreement
            elif not candidate_qualifier and ref_qualifier == "primary":
                score += 1  # default to 'Primary' when candidate is ambiguous

            if score > best_score or (score == best_score and len(ref_core) > best_core_len):
                best = (bb_prefix, general_tags, informative_tags, relationship_tags)
                best_score = score
                best_core_len = len(ref_core)
        return best

    def _match_chiller_plant_row(
        self, dis: str, equip_type: str, rows: List[Tuple[str, str, str, str, str]],
    ) -> Optional[Tuple[str, str, str, str]]:
        """
        Matches an equipment's name/type against the Chiller Plant
        reference's 'General Equipment Name' list. Returns
        ``(bb_prefix, general_tags, informative_tags, relationship_tags)``.
        The Plant Manager itself is never matched — e.g. 'Chiller Plant
        Manager' textually contains 'chiller', which would otherwise
        false-positive-match the 'Chiller' row.

        Tries the equipment's own NAME first (most explicit/reliable signal,
        e.g. 'Primary CHWP 1'), then its type/asset_type alone, then both
        combined as a last resort — deliberately NOT combined upfront, since
        a project's asset_type field sometimes uses looser/conflicting
        terminology (e.g. a 'CWS' asset_type on an unambiguously-named
        'CHWP' pump) that would otherwise inject a false second signal.
        """
        text = f"{dis} {equip_type}".lower()
        if any(sig in text for sig in ChillerPlantReference.PLANT_MANAGER_SIGNALS):
            return None
        for candidate_text in (dis, equip_type, f"{dis} {equip_type}"):
            if not candidate_text:
                continue
            result = self._score_chiller_plant_match(candidate_text, rows)
            if result:
                return result
        return None

    def _resolve_relationship_tags(
        self, raw: str, resolved_ids_by_role: Dict[str, str],
    ) -> Tuple[List[str], List[str]]:
        """
        Splits the reference's numbered "1) tagA\\n2) [tagB, tagC]" relationship
        text into individual tags/bracket-groups. Unambiguous Ref targets
        (see ``_UNAMBIGUOUS_REF_TARGETS``) resolve to ``tag:@<id>`` when that
        role has exactly one known equipment id; everything else (loop refs,
        ahuRef/equipRef, bracket alternatives) is added as a bare tag name
        needing manual review. Returns ``(tags_to_add, review_notes)``.
        """
        tags: List[str] = []
        notes: List[str] = []
        if not raw:
            return tags, notes
        for token in re.split(r"\n|(?=\d\)\s)", raw):
            token = re.sub(r"^\s*\d+\)\s*", "", token).strip()
            if not token:
                continue
            if token.startswith("["):
                group = [c.strip() for c in token.strip("[]").split(",") if c.strip()]
                if group:
                    tags.append("[" + ", ".join(group) + "]")
                    notes.append(f"choose one from [{', '.join(group)}] — needs manual review")
                continue
            tag_name = token.split("/")[0].strip()  # e.g. 'ahuRef/equipRef' -> 'ahuRef'
            role = self._UNAMBIGUOUS_REF_TARGETS.get(tag_name.lower())
            resolved_id = resolved_ids_by_role.get(role) if role else None
            if resolved_id:
                tags.append(f"{tag_name}:{resolved_id}")
            else:
                tags.append(tag_name)
                notes.append(f"'{tag_name}' not auto-resolved to a specific equipment — verify")
        return tags, notes

    def _apply_chiller_plant_reference(self, wb) -> None:
        """
        Names/tags chiller-plant equipment (Chiller, Cooling Tower, loops,
        pumps, Heat Exchanger, etc.) per the OPTIONAL Chiller Plant
        reference — ONLY when a Chiller Plant Manager is detected among the
        project's equipment. Renaming reuses NewEquipNamer (same BMS-number-
        aware logic as new-equipment naming elsewhere); fullTagSet tags are
        merged, never overwritten; bracket/ambiguous relationship tags are
        added as plain, flagged-for-review text rather than guessed.
        """
        rows = self._load_chiller_plant_lookup()
        if not rows:
            self._info(
                "  Chiller Plant reference not provided/unreadable — skipped."
            )
            return
        if not self._plant_manager_detected(wb):
            self._info(
                "  No Chiller Plant Manager detected among equipment — "
                "Chiller Plant reference skipped."
            )
            return

        # Pass 1: match every equipment row to a reference row, resolving
        # names first so unambiguous relationship targets can be found.
        matches: Dict[Tuple[str, int], Tuple[str, str, str, str]] = {}
        existing_dis: Set[str] = set()
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            df = self._ws_to_df(wb[actual])
            if df.empty:
                continue
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            type_col = self._find_col(df, ["equipment_type", "asset_type", "equipmentType"])
            if not dis_col:
                continue
            for idx, row in df.iterrows():
                dis = TagBuilder.safe_str(row.get(dis_col, ""))
                if not dis:
                    continue
                existing_dis.add(dis.lower())
                etype = TagBuilder.safe_str(row.get(type_col, "")) if type_col else ""
                found = self._match_chiller_plant_row(dis, etype, rows)
                if found:
                    matches[(actual, idx)] = found

        if not matches:
            self._info("  Chiller Plant reference: no matching equipment found.")
            return

        # Resolve unambiguous relationship targets: role -> equipment id, only
        # when exactly one equipment of that role exists across the project.
        role_candidates: Dict[str, List[str]] = {}
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            df = self._ws_to_df(wb[actual])
            if df.empty:
                continue
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            type_col = self._find_col(df, ["equipment_type", "asset_type", "equipmentType"])
            id_col = self._find_col(df, ["id", "Id", "ID"])
            if not dis_col or not id_col:
                continue
            for idx, row in df.iterrows():
                dis = TagBuilder.safe_str(row.get(dis_col, ""))
                if not dis:
                    continue
                etype = TagBuilder.safe_str(row.get(type_col, "")) if type_col else ""
                dis_norm = TagBuilder._normalize_for_match(f"{dis} {etype}")
                rid = TagBuilder.normalize_id(row.get(id_col, ""))
                if not rid:
                    continue
                for role in set(self._UNAMBIGUOUS_REF_TARGETS.values()):
                    matched = TagBuilder._normalize_for_match(role) in dis_norm
                    if not matched and role == "chilled water plant":
                        matched = any(k in dis_norm for k in ("chiller", "chw plant", "chwplant", "chilled water"))
                    elif not matched and role == "hot water plant":
                        matched = any(k in dis_norm for k in ("boiler", "hw plant", "hwplant", "hot water"))
                    elif not matched and role == "condenser water plant":
                        matched = any(k in dis_norm for k in ("cooling tower", "coolingtower", "cw plant"))
                    if matched:
                        role_candidates.setdefault(role, []).append(rid)
        resolved_ids_by_role = {
            role: ids[0] for role, ids in role_candidates.items() if len(ids) == 1
        }

        namer = NewEquipNamer(
            [bb_prefix for _, bb_prefix, _, _, _ in rows],
            existing_dis,
        )

        renamed = 0
        tagged = 0
        for sheet_name in _EQUIP_SHEETS:
            actual = self._find_sheet(wb, sheet_name)
            if not actual:
                continue
            ws = wb[actual]
            df = self._ws_to_df(ws)
            if df.empty:
                continue
            dis_col = self._find_col(df, EquipListCols.EQUIP_ALTS)
            ctrl_col = self._find_col(df, ["controllerId", "ControllerId", "controller_id"])
            id_col = self._find_col(df, ["id", "Id", "ID"])
            fts_col = self._find_col(
                df, ["fullTagSet", "FullTagSet", "fullTagset", "Fulltagset", "tags", "Tags"]
            )
            corr_col = self._find_col(df, [EquipListCols.REVIEW_NOTES])
            if not dis_col or not fts_col:
                continue
            if not corr_col:
                corr_col = EquipListCols.REVIEW_NOTES
                df[corr_col] = ""
            for col in (dis_col, fts_col, corr_col):
                df[col] = df[col].astype(object)

            dis_changed: Set[int] = set()
            fts_changed: Set[int] = set()
            for idx in df.index:
                found = matches.get((actual, idx))
                if not found:
                    continue
                bb_prefix, general_tags, informative_tags, relationship_tags = found
                notes: List[str] = []

                old_dis = TagBuilder.safe_str(df.at[idx, dis_col])
                ctrl = TagBuilder.safe_str(df.at[idx, ctrl_col]) if ctrl_col else ""
                if not old_dis.upper().startswith(f"{bb_prefix.upper()}_"):
                    new_name, name_note = namer.resolve_known_abbrev(ctrl or old_dis, bb_prefix, old_dis)
                    if new_name != old_dis:
                        df.at[idx, dis_col] = new_name
                        notes.append(f"renamed to '{new_name}' per Chiller Plant reference")
                        dis_changed.add(int(idx))
                        renamed += 1
                    if name_note:
                        notes.append(name_note)

                current = TagBuilder.safe_str(df.at[idx, fts_col])
                tags = TagBuilder.split_tags(current)
                merged, changed = TagBuilder.merge_preserving_existing(
                    tags, TagBuilder.split_tags(general_tags)
                )
                if changed:
                    tags = merged
                    notes.append("tags merged from Chiller Plant reference")

                rel_tags, rel_notes = self._resolve_relationship_tags(
                    relationship_tags, resolved_ids_by_role
                )
                for rel_tag in rel_tags:
                    key = rel_tag.split(":")[0].lower()
                    if key not in {t.split(":")[0].lower() for t in tags}:
                        tags.append(rel_tag)
                        changed = True
                notes.extend(rel_notes)

                info_groups = self._parse_bracket_groups(informative_tags)
                tags_lower = {t.lower() for t in tags}
                for group in info_groups:
                    group_lower = {c.lower() for c in group}
                    bracket_text = "[" + ", ".join(group) + "]"
                    if (tags_lower & group_lower) or bracket_text.lower() in tags_lower:
                        continue
                    tags.append(bracket_text)
                    tags_lower.add(bracket_text.lower())
                    notes.append(f"choose one from {bracket_text} — needs manual review")
                    changed = True

                if changed:
                    std_tags, _ = TagBuilder.standardize_ref_tags(tags)
                    df.at[idx, fts_col] = ",".join(TagBuilder.dedupe_tags(std_tags))
                    fts_changed.add(int(idx))
                    tagged += 1

                if notes and corr_col:
                    df.at[idx, corr_col] = TagBuilder.append_note(
                        df.at[idx, corr_col], "; ".join(notes)
                    )

            if dis_changed or fts_changed:
                headers = list(df.columns)
                dis_idx = headers.index(dis_col) + 1
                fts_idx = headers.index(fts_col) + 1
                corr_idx = headers.index(corr_col) + 1 if corr_col in headers else None
                for j, col in enumerate(headers, start=1):
                    ws.cell(row=1, column=j, value=col)
                for pos, (df_idx, row) in enumerate(df.iterrows(), start=2):
                    if int(df_idx) in dis_changed:
                        ws.cell(row=pos, column=dis_idx, value=TagBuilder.safe_str(row[dis_col]))
                        highlight_cell(ws, pos, dis_idx, CHANGED_FILL)
                    if int(df_idx) in fts_changed:
                        ws.cell(row=pos, column=fts_idx, value=TagBuilder.safe_str(row[fts_col]))
                        highlight_cell(ws, pos, fts_idx, CHANGED_FILL)
                    if corr_idx and (int(df_idx) in dis_changed or int(df_idx) in fts_changed):
                        ws.cell(row=pos, column=corr_idx, value=TagBuilder.safe_str(row[corr_col]))

        self._info(
            f"  Chiller Plant reference: {renamed} equipment renamed, "
            f"{tagged} equipment tagged ({len(resolved_ids_by_role)} relationship "
            f"role(s) auto-resolved: {list(resolved_ids_by_role.keys())})."
        )

