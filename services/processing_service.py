"""
processing_service.py — QThread-based worker that orchestrates the full
processing pipeline and communicates progress back to the UI via Qt signals.

The worker runs entirely in a background thread so the main (UI) thread
remains responsive.  All Qt signal emissions are thread-safe.

Signals
-------
progress(int)           — 0-100 completion percentage
log_message(str)        — human-readable status line (forwarded to the console panel)
finished(object)        — ProcessingResult emitted when the run ends (success or failure)
error(str)              — short error description (also reflected in ProcessingResult)
"""
from __future__ import annotations

import traceback

from PySide6.QtCore import QThread, Signal

from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.base_processor import BaseProcessor
from processors.equiplist_processor import EquipListProcessor
from processors.pointlist_processor import PointListProcessor
from processors.summary_processor import SummaryProcessor
from processors.unmapped_processor import UnmappedProcessor
from processors.cross_sheet_checks import (
    fill_blank_curvals, flag_point_equipment_mismatches, flag_wrong_ref_targets, mark_duplicate_points,
    validate_units_and_address_types,
)
from processors.coil_refs import apply_coil_refs
from processors.config_heat_cool import apply_config_heat_cool_tags
from processors.unit_heater_reclass import (
    fix_ahu_rtu_tags, fix_constant_volume_ahus, reclassify_ahu_rtu, reclassify_unit_heaters,
)
from config import DiscoveryCols, SheetNames
from services.workbook_service import WorkbookService
from utils.logger import AppLogger
from utils.new_equip_namer import NewEquipNamer, get_equip_abbreviations, get_existing_equip_dis_set
from utils.pump_side_inference import infer_pump_mapping
from utils.tag_sanitizer import sanitize_workbook


def _equip_list_dis_type_pairs(wb):
    """``(dis, type)`` of every EquipList row — extra water-side evidence for pump inference."""
    sheet = BaseProcessor._find_sheet(wb, SheetNames.EQUIP_LIST)
    if not sheet:
        return []
    df = BaseProcessor._ws_to_df(wb[sheet])
    if df.empty:
        return []
    from config import EquipListCols
    dis_col = BaseProcessor._find_col(df, EquipListCols.EQUIP_ALTS)
    type_col = BaseProcessor._find_col(df, ["equipment_type", "asset_type", "assetType", "equipmentType"])
    if not dis_col:
        return []
    return [
        (str(r.get(dis_col, "") or ""), str(r.get(type_col, "") or "") if type_col else "")
        for _, r in df.iterrows()
    ]


def _equip_list_id_dis_tags(wb):
    """``(id, dis, fullTagset)`` of every EquipList row."""
    sheet = BaseProcessor._find_sheet(wb, SheetNames.EQUIP_LIST)
    if not sheet:
        return []
    df = BaseProcessor._ws_to_df(wb[sheet])
    if df.empty:
        return []
    from config import EquipListCols
    id_col = BaseProcessor._find_col(df, ["id", "Id", "ID"])
    dis_col = BaseProcessor._find_col(df, EquipListCols.EQUIP_ALTS)
    fts_col = BaseProcessor._find_col(df, ["fullTagset", "fullTagSet", "FullTagSet", "FullTagset", "full_tag_set"])
    if not (id_col and dis_col):
        return []
    from utils.tag_builder import TagBuilder
    return [
        (
            TagBuilder.normalize_id(r.get(id_col, "")),
            TagBuilder.safe_str(r.get(dis_col, "")),
            TagBuilder.safe_str(r.get(fts_col, "")) if fts_col else "",
        )
        for _, r in df.iterrows()
    ]


def _pointlist_controllers_by_equip(wb):
    """``{EquipList id: {controllerId.lower()}}`` from PointList's equipId / controllerId columns."""
    sheet = BaseProcessor._find_sheet(wb, SheetNames.POINT_LIST)
    if not sheet:
        return {}
    df = BaseProcessor._ws_to_df(wb[sheet])
    eq_col = BaseProcessor._find_col(df, ["equipId", "EquipId", "equip_id"])
    ctrl_col = BaseProcessor._find_col(df, ["controllerId", "ControllerId", "controller_id"])
    if df.empty or not eq_col or not ctrl_col:
        return {}
    from utils.tag_builder import TagBuilder
    out = {}
    for eq, ctrl in zip(df[eq_col], df[ctrl_col]):
        eq_s, ctrl_s = TagBuilder.normalize_id(eq), TagBuilder.safe_str(ctrl).lower()
        if eq_s and ctrl_s:
            out.setdefault(eq_s, set()).add(ctrl_s)
    return out


def _discovery_objects(discovery_df):
    """Unique ``(equipmentId, equipmentType, equipmentName)`` from the Discovery CSV."""
    id_col = BaseProcessor._find_col(discovery_df, [DiscoveryCols.EQUIP_ID, "EquipmentId", "equipment_id"])
    type_col = BaseProcessor._find_col(discovery_df, [DiscoveryCols.EQUIP_TYPE, "EquipmentType", "equipment_type"])
    name_col = BaseProcessor._find_col(discovery_df, DiscoveryCols.EQUIP_ALTS)
    if not (id_col and name_col):
        return []
    cols = [c for c in (id_col, type_col, name_col) if c]
    out = []
    for _, r in discovery_df[cols].drop_duplicates().iterrows():
        out.append((
            str(r.get(id_col, "") or "").strip(),
            str(r.get(type_col, "") or "").strip() if type_col else "",
            str(r.get(name_col, "") or "").strip(),
        ))
    return out


class ProcessingWorker(QThread):
    """
    Background thread that runs the five-stage processing pipeline:

      Stage 1  (5  → 15%)  Load all input files
      Stage 2  (15 → 40%)  Process PointList
      Stage 3  (40 → 65%)  Rescue unmapped points
      Stage 4  (65 → 82%)  Rescue missing equipment
      Stage 5  (82 → 95%)  Write ProcessingSummary
      Stage 6  (95 → 100%) Save corrected workbook
    """

    progress    = Signal(int)
    log_message = Signal(str)
    finished    = Signal(object)   # carries a ProcessingResult instance
    error       = Signal(str)

    def __init__(self, config: ProcessingConfig, parent=None) -> None:
        super().__init__(parent)
        self._config = config
        self._logger = AppLogger.get_logger("ProcessingWorker")
        # Forward all root-logger records ≥ INFO to the UI console panel
        AppLogger.attach_qt_handler(self.log_message)

    # ─────────────────────────────────────────────────────────────────────────
    # QThread entry point
    # ─────────────────────────────────────────────────────────────────────────

    def run(self) -> None:
        result = ProcessingResult()
        try:
            self._run_pipeline(result)
            result.success = True
        except Exception as exc:
            msg = f"Processing failed: {exc}"
            self._logger.error(f"{msg}\n{traceback.format_exc()}")
            result.add_error(str(exc))
            result.success = False
            self.error.emit(str(exc))
        finally:
            self.finished.emit(result)

    # ─────────────────────────────────────────────────────────────────────────
    # Pipeline
    # ─────────────────────────────────────────────────────────────────────────

    def _run_pipeline(self, result: ProcessingResult) -> None:
        svc = WorkbookService(self._config)

        # ── Stage 1: Load files ───────────────────────────────────────────────
        self._emit("Loading input files…", 5)
        wb                       = svc.load_haystack_workbook()
        self._emit("Haystack workbook loaded.", 8)
        discovery_df             = svc.load_discovery_csv()
        self._emit("Discovery CSV loaded.", 11)
        for note in getattr(svc, "source_notes", []) or []:
            result.add_warning(note)
            self._emit(note, 11)
        flat_df, equip_master_df = svc.load_flat_name_convention()
        self._emit("flat_Name_Convention loaded.", 13)
        master_dfs               = svc.load_master_dictionary()
        self._emit("Master dictionary loaded. All files ready.", 15)

        # FCU rows that are really unit heaters (no cooling / outdoor air,
        # heater name) -> AIR_HEAT, before any point naming or rescue
        uh = reclassify_unit_heaters(wb, discovery_df, equip_master_df, log=self._logger.info)
        ar = reclassify_ahu_rtu(wb, discovery_df, log=self._logger.info)
        if ar:
            result.add_warning(
                f"{ar} AHU/RTU unit(s) renamed from their BMS name / DX evidence (yellow dis, see ReviewNotes)."
            )
        if uh:
            result.add_warning(
                f"{uh} FCU row(s) reclassified to AIR_HEAT / UnitHeater (no cooling or outdoor-air point; "
                "heater name) — yellow dis, see ReviewNotes."
            )

        # Shared naming resolver so rescuedPoints and rescuedEquip agree on
        # the same '<ABBREV>_<NN>' name for the same newly-discovered
        # equipment, instead of each processor guessing independently.
        new_equip_namer = NewEquipNamer(
            get_equip_abbreviations(equip_master_df),
            get_existing_equip_dis_set(wb, BaseProcessor._find_sheet(wb, SheetNames.EQUIP_LIST)),
        )
        # Reserve every equipment's OWN BMS number (from its Discovery name)
        # up front — so an earlier-processed, non-numbered equipment's
        # fallback/sequential numbering can never steal a slot that a
        # later-processed equipment's own name rightfully needs, purely due
        # to iteration order (e.g. 'Primary CHWP 1'/'Primary CHWP2' keeping
        # '_01'/'_02' regardless of what else is scanned first).
        # Generic Discovery pumps / pump banks (e.g. 'CRK-1 Pump-1' /
        # 'CRK-1 Pump Bank 1-2') -> BBAI HOT_W_P_NN / HOT_W_NN per the
        # Waterside Mapping Guidelines, with the water side inferred from
        # Discovery points / parent / the project's only water side.
        new_equip_namer.set_inferred_pump_mapping(
            infer_pump_mapping(discovery_df, _equip_list_dis_type_pairs(wb))
        )

        disc_type_col = BaseProcessor._find_col(discovery_df, [DiscoveryCols.EQUIP_TYPE, "EquipmentType", "equipment_type"])
        disc_name_col = BaseProcessor._find_col(discovery_df, DiscoveryCols.EQUIP_ALTS)
        if disc_name_col:
            seen_pairs = set()
            candidates = []
            for _, row in discovery_df.iterrows():
                name = str(row.get(disc_name_col, "") or "").strip()
                if not name:
                    continue
                etype = str(row.get(disc_type_col, "") or "").strip() if disc_type_col else ""
                key = (etype.lower(), name.lower())
                if key in seen_pairs:
                    continue
                seen_pairs.add(key)
                candidates.append((etype, name))
            new_equip_namer.preseed_bms_numbers(candidates)

        # A fan already in EquipList but exposed by Discovery as a second
        # object too (e.g. 'RF-25 Gym HV-2' + 'UC400-5 RF-25 GYMNASIUM HV-2')
        # is linked to that row, so its points go to it — no duplicate fan.
        fan_links = new_equip_namer.link_duplicate_fan_objects(
            _discovery_objects(discovery_df), _equip_list_id_dis_tags(wb)
        )
        if fan_links:
            self._emit(
                f"Linked {len(fan_links)} duplicate Discovery fan object(s) to existing EquipList fans.", 16
            )
        # EquipList rows whose Discovery object is gone but re-exported under
        # a new object ('Boiler 1' -> 'UC600-5 Boiler-1') keep their row;
        # controller views ('UC600-5 Boiler Control') attach to it too.
        ctrls_by_equip = _pointlist_controllers_by_equip(wb)
        replaced = new_equip_namer.link_replacement_objects(
            _discovery_objects(discovery_df), _equip_list_id_dis_tags(wb), ctrls_by_equip
        )
        views = new_equip_namer.link_controller_views(discovery_df, ctrls_by_equip)
        if replaced or views:
            self._emit(
                f"Linked {len(replaced)} re-exported Discovery object(s) and {len(views)} controller view(s) "
                "to existing EquipList rows.", 16
            )

        # ── Stage 2: PointList ────────────────────────────────────────────────
        self._emit("Processing PointList — duplicate detection & fullTagSet fill…", 18)
        pl_proc = PointListProcessor(self._config, result, wb, flat_df, discovery_df)
        ok = pl_proc.process()
        if not ok:
            result.add_warning("PointList processing encountered errors but continued.")
        self._emit(
            f"PointList complete. "
            f"Duplicates: {result.duplicate_points}  |  "
            f"fullTagSet corrections: {result.fulltagset_corrections}  |  "
            f"column corrections: {result.fulltagset_column_corrections}",
            40,
        )

        # ── Stage 3: Rescue unmapped points ──────────────────────────────────
        self._emit("Rescuing unmapped points from unmappedPointList…", 43)
        um_proc = UnmappedProcessor(
            self._config, result, wb, master_dfs, discovery_df, flat_df, equip_master_df,
            new_equip_namer,
        )

        def _um_progress(current: int, total: int) -> None:
            if total > 0:
                pct = 43 + int(21 * (current / total))
                self.progress.emit(min(pct, 64))

        um_proc.process(progress_cb=_um_progress)
        disc_msg = f"  |  Extra Discovery points: {result.extra_discovery_points}" if result.extra_discovery_points else ""
        self._emit(
            f"Unmapped rescue complete. "
            f"Rescued: {result.rescued_points}  |  "
            f"Not rescued: {result.not_rescued_points}"
            f"{disc_msg}",
            65,
        )

        # ── Stage 4: EquipList rescue ─────────────────────────────────────────
        self._emit("Comparing EquipList against Discovery CSV…", 68)
        eq_proc = EquipListProcessor(
            self._config, result, wb, discovery_df, equip_master_df, new_equip_namer,
            um_proc.extra_covered_equipment_ids,
            point_group_plan=um_proc.point_group_plan,
        )
        eq_proc.process()
        self._emit(
            f"EquipList complete. Equipment rescued: {result.rescued_equips}",
            82,
        )

        # ── Stage 4a: cross-sheet checks (flag only) — each point's Discovery
        #    object vs its equipId's equipment; Ref tags vs their targets ───
        fix_constant_volume_ahus(wb, discovery_df, log=self._logger.info)
        fix_ahu_rtu_tags(wb, discovery_df, log=self._logger.info)
        apply_config_heat_cool_tags(wb, discovery_df, log=self._logger.info)
        apply_coil_refs(wb, discovery_df, equip_master_df, log=self._logger.info)
        cv_filled, cv_left = fill_blank_curvals(wb, discovery_df, log=self._logger.info)
        if cv_filled or cv_left:
            result.add_warning(
                f"curVal: {cv_filled} blank value(s) filled from the BMS (Discovery currentValue); "
                f"{cv_left} still blank because the BMS value is blank too."
            )
        uv = validate_units_and_address_types(wb, discovery_df, log=self._logger.info)
        if uv["unit_fixed"] or uv["address_type_fixed"] or uv["dis_unit_fixed"] or uv["unit_flagged"]:
            result.add_warning(
                f"Units / addressType vs BMS: {uv['unit_fixed']} unit(s), {uv['dis_unit_fixed']} dis unit segment(s) "
                f"and {uv['address_type_fixed']} addressType(s) corrected; {uv['unit_flagged']} unit(s) not verifiable "
                "(yellow cells, see ValidationNotes)."
            )
        mismatches = flag_point_equipment_mismatches(wb, discovery_df, new_equip_namer, log=self._logger.info)
        wrong_refs = flag_wrong_ref_targets(wb, log=self._logger.info)
        dup_marked = mark_duplicate_points(wb, discovery_df, new_equip_namer, log=self._logger.info)
        if dup_marked:
            result.add_warning(
                f"{dup_marked} duplicate point(s) marked 'DELETE THIS ROW' (orange row) — the same point exported "
                "twice on the same equipment; one copy kept per point. Nothing deleted."
            )
        if mismatches:
            result.add_warning(
                f"{mismatches} point(s) flagged 'EQUIP MISMATCH' — their equipId points to equipment "
                "of another Discovery object (orange equipId + dis, see ValidationNotes)."
            )
        if wrong_refs:
            result.add_warning(
                f"{wrong_refs} equipment row(s) flagged 'WRONG REF' — ahuRef / plant / loop Ref points to "
                "the wrong kind of equipment or a missing id (orange fullTagset, see ReviewNotes)."
            )
        self._emit(
            f"Cross-sheet checks: {mismatches} point/equipment mismatch(es), {wrong_refs} wrong Ref tag row(s).",
            83,
        )

        # ── Stage 4b: Haystack QA tag-name clean-up (every fullTagset cell,
        #    including rows no processor touched) ───────────────────────────
        tag_report = sanitize_workbook(wb)
        result.tag_name_fixes = tag_report.cells_fixed
        result.blank_rows_removed = tag_report.blank_rows_removed
        self._emit(
            f"Tag-name clean-up: {tag_report.cells_fixed} fullTagset cell(s) fixed, "
            f"{tag_report.blank_rows_removed} blank row(s) removed.",
            84,
        )

        # ── Stage 5: Processing summary ───────────────────────────────────────
        self._emit("Writing ProcessingSummary sheet…", 85)
        sum_proc = SummaryProcessor(self._config, result, wb)
        sum_proc.process()
        self._emit("ProcessingSummary written.", 93)

        # ── Stage 6: Save workbook ────────────────────────────────────────────
        self._emit("Saving corrected workbook…", 95)
        out_path = svc.save_workbook(
            wb,
            self._config.haystack_workbook,
            self._config.output_folder,
        )
        result.output_path = str(out_path)
        self._emit(f"Done — output: {out_path.name}", 100)

    # ─────────────────────────────────────────────────────────────────────────
    # Helper
    # ─────────────────────────────────────────────────────────────────────────

    def _emit(self, msg: str, pct: int) -> None:
        """Log a message and update the progress bar atomically."""
        self._logger.info(msg)
        self.log_message.emit(msg)
        self.progress.emit(min(max(pct, 0), 100))
