"""
rescued_points_processor.py — Sub-tool that refines an already-generated
``rescuedPoints`` sheet in an output workbook, based on user-selected options.

Unlike the main pipeline processors, this one runs standalone: it opens a
previously-saved output workbook, edits the ``rescuedPoints`` sheet in place,
and re-saves it to the same path.
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from config import Colors, DiscoveryCols, FlatNameConvention, PointListCols, SheetNames
from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.base_processor import BaseProcessor
from utils.excel_formatter import VERIFY_FILL, YELLOW_FILL, highlight_cell, highlight_row, solid_fill
from utils.tag_builder import TagBuilder
from utils.tag_sanitizer import sanitize_workbook

DELETABLE_FILL = solid_fill(Colors.DELETABLE_ROW)


@dataclass
class RescuedPointsOptions:
    """User selections from the 'Process rescuedPoints' dialog."""
    fill_from_flat:       bool = False   # 1
    add_fulltagset_tags:  bool = False   # 2
    remove_extra_spaces:  bool = False   # 3a
    minval_maxval:        bool = False   # 3b
    enum_conversion:      bool = False   # 3c
    sensor_sp_correction: bool = False   # 3d
    additional_tags:      bool = False   # 3e
    highlight_deletable:  bool = False   # 4


class RescuedPointsProcessor(BaseProcessor):
    """
    Applies user-selected refinements to the ``rescuedPoints`` sheet of an
    already-generated output workbook, then re-saves it in place.
    """

    REQUIRED_TAGS = ["minVal:tobeFilledByAlgo", "maxVal:tobeFilledByAlgo"]

    def __init__(
        self,
        workbook_path: Path,
        flat_name_convention_path: Optional[Path],
        options: RescuedPointsOptions,
        discovery_csv_path: Optional[Path] = None,
    ) -> None:
        super().__init__(ProcessingConfig(), ProcessingResult())
        self._wb_path   = Path(workbook_path)
        self._flat_path = Path(flat_name_convention_path) if flat_name_convention_path else None
        self._disc_path = Path(discovery_csv_path) if discovery_csv_path else None
        self._options   = options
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

    def process(self) -> bool:
        opts = self._options
        wb = load_workbook(str(self._wb_path))
        sheet_name = self._find_sheet(wb, SheetNames.RESCUED_POINTS)
        if not sheet_name:
            self._error(f"'{SheetNames.RESCUED_POINTS}' sheet not found in {self._wb_path.name}.")
            return False

        ws: Worksheet = wb[sheet_name]
        df = self._ws_to_df(ws)
        if df.empty:
            self._info("rescuedPoints sheet is empty — nothing to process.")
            return True

        flat_df     = self._load_flat_df()
        flat_lookup = self._build_flat_lookup(flat_df) if not flat_df.empty else {}

        fts_col = self._find_col(df, PointListCols.FULL_TAG_SET_ALTS) or "fullTagset"
        if fts_col not in df.columns:
            df[fts_col] = ""

        equip_col = self._find_col(df, PointListCols.EQUIP_ALTS)
        dis_col   = self._find_col(df, PointListCols.DIS_ALTS)
        addr_col  = self._find_col(df, PointListCols.ADDRESS_TYPE_ALTS)
        kind_col  = self._find_col(df, PointListCols.KIND_ALTS)
        otype_col = "objectType" if "objectType" in df.columns else None
        unit_col  = "unit"       if "unit"       in df.columns else None
        pfx_col   = "prefix"     if "prefix"     in df.columns else None
        corr_col  = self._find_col(df, [PointListCols.VALIDATION_NOTES])
        if not corr_col:
            self._warn(
                "No 'ValidationNotes' column found in rescuedPoints — refinement "
                "notes won't be documented for this run."
            )

        # ── 1. Fill all cells (other than fullTagset) from flat_Name_Convention ──
        if opts.fill_from_flat:
            self._fill_other_cells_from_flat(df, flat_df, fts_col, corr_col)

        possible_state_lookup: Dict[str, Dict[str, str]] = {}
        if opts.enum_conversion:
            possible_state_lookup = self._build_possible_state_lookup()

        deletable_rows: Set[int] = set()

        for idx in df.index:
            current = TagBuilder.safe_str(df.at[idx, fts_col])
            notes: List[str] = []

            # ── 2. Add tags to fullTagset (only fills, does not overwrite) ──────
            if opts.add_fulltagset_tags and not current and flat_lookup:
                prefix = TagBuilder.safe_str(df.at[idx, pfx_col])   if pfx_col   else ""
                equip  = TagBuilder.safe_str(df.at[idx, equip_col]) if equip_col else ""
                dis    = TagBuilder.safe_str(df.at[idx, dis_col])   if dis_col   else ""
                otype  = TagBuilder.safe_str(df.at[idx, otype_col]) if otype_col else ""
                unit   = TagBuilder.safe_str(df.at[idx, unit_col])  if unit_col  else ""
                search_key = TagBuilder.build_search_key(prefix, equip, dis, otype, unit)
                matched    = TagBuilder.lookup_tags(flat_lookup, search_key, dis)
                if matched:
                    current = matched
                    notes.append("fullTagset filled from flat_Name_Convention")

            dis_val  = TagBuilder.safe_str(df.at[idx, dis_col])  if dis_col  else ""
            addr_val = TagBuilder.safe_str(df.at[idx, addr_col]) if addr_col else ""
            kind_val = TagBuilder.safe_str(df.at[idx, kind_col]).lower() if kind_col else ""
            tags = TagBuilder.split_tags(current)

            # ── 3. fullTagset corrections (mirrors PointListProcessor step 3) ──
            if opts.remove_extra_spaces:
                stripped = [t.strip() for t in tags if t.strip()]
                if stripped != tags:
                    notes.append("extra spaces removed")
                tags = stripped
            if opts.sensor_sp_correction:
                new_tags = self._fix_sensor_sp(tags)
                if new_tags != tags:
                    notes.append("sensor tag removed (sensor|sp conflict)")
                tags = new_tags
            if opts.enum_conversion:
                new_tags = self._apply_enum_conversion(tags, dis_val, addr_val, kind_val, possible_state_lookup)
                if new_tags != tags:
                    notes.append("enumConversion tag added/corrected")
                tags = new_tags
            if opts.minval_maxval:
                tags, mm_changed = self._force_minmax_placeholders(tags)
                if mm_changed:
                    notes.append("minVal/maxVal placeholder added")
            if opts.additional_tags:
                new_tags = self._add_readonly_feedback_tags(tags, dis_val, addr_val)
                if new_tags != tags:
                    notes.append("readOnly/feedbackControl/feedbackRead tag added")
                tags = new_tags

            # Resolve contradictory cmd vs sensor/readOnly tags
            tags, cmd_fixed = TagBuilder.resolve_cmd_conflicts(
                tags, dis=dis_val, address_type=addr_val
            )
            if cmd_fixed:
                notes.append("contradictory cmd vs sensor/readOnly tags resolved")

            # Standardize Ref tags per Project Haystack standard
            tags, ref_changed = TagBuilder.standardize_ref_tags(tags)
            if ref_changed:
                notes.append("Ref tags standardized to Haystack @id format")

            # Duplicate tags are always removed — Haystack rejects records
            # with a repeated tag, so this isn't left as an opt-in toggle.
            deduped = TagBuilder.dedupe_tags(tags)
            if len(deduped) != len(tags):
                notes.append("duplicate tags removed")
            tags = deduped
            current = ",".join(tags)

            df.at[idx, fts_col] = current

            # ── 4. Flag deletable candidates ──────────────────────────────────
            if opts.highlight_deletable and self._is_deletable(current):
                deletable_rows.add(int(idx))
                notes.append("flagged as deletion candidate")

            if notes and corr_col:
                df.at[idx, corr_col] = TagBuilder.append_note(
                    df.at[idx, corr_col], "; ".join(notes)
                )

        self._write_back(ws, df, deletable_rows)
        tag_report = sanitize_workbook(wb)
        if tag_report.cells_fixed or tag_report.blank_rows_removed:
            self._info(
                f"Tag-name clean-up: {tag_report.cells_fixed} fullTagset cell(s) fixed, "
                f"{tag_report.blank_rows_removed} blank row(s) removed."
            )
        wb.save(str(self._wb_path))
        self._info(f"Saved refined '{sheet_name}' sheet -> {self._wb_path.name}")
        if deletable_rows:
            self._info(f"Flagged {len(deletable_rows)} point(s) as deletion candidates.")
        return True

    # ─────────────────────────────────────────────────────────────────────────
    # flat_Name_Convention / Discovery CSV loading
    # ─────────────────────────────────────────────────────────────────────────

    def _load_flat_df(self) -> pd.DataFrame:
        if not self._flat_path or not self._flat_path.exists():
            self._warn("flat_Name_Convention file not available — flat-based features skipped.")
            return pd.DataFrame()
        xl = pd.ExcelFile(str(self._flat_path))
        if FlatNameConvention.SHEET_NAME not in xl.sheet_names:
            self._warn(f"Sheet '{FlatNameConvention.SHEET_NAME}' not found in {self._flat_path.name}.")
            return pd.DataFrame()
        return xl.parse(FlatNameConvention.SHEET_NAME)

    def _load_discovery_df(self) -> pd.DataFrame:
        if not self._disc_path or not self._disc_path.exists():
            self._warn(
                "Discovery CSV not available — enumConversion tag corrections "
                "will be skipped."
            )
            return pd.DataFrame()
        try:
            return pd.read_csv(str(self._disc_path), encoding="utf-8", low_memory=False)
        except UnicodeDecodeError:
            return pd.read_csv(str(self._disc_path), encoding="latin-1", low_memory=False)

    def _build_flat_lookup(self, flat_df: pd.DataFrame) -> Dict[str, str]:
        """Build ``{lower_key: tag_string}`` from bbPointName / primaryKey + cols H-O."""
        lookup: Dict[str, str] = {}
        for _, row in flat_df.iterrows():
            raw_tags = TagBuilder.tags_from_columns(row, FlatNameConvention.TAG_COPY_COLS)
            if not raw_tags:
                continue
            for col in FlatNameConvention.SEARCH_COLS:
                if col not in flat_df.columns:
                    continue
                key_val = TagBuilder.safe_str(row.get(col, ""))
                if key_val:
                    lookup[key_val.lower()] = raw_tags
        return lookup

    def _fill_other_cells_from_flat(
        self, df: pd.DataFrame, flat_df: pd.DataFrame, fts_col: str, corr_col: Optional[str] = None
    ) -> None:
        """
        Feature 1 — fill any empty column (other than fullTagset) whose name
        also exists verbatim in flat_Name_Convention, matched by the rescued
        row's ``dis`` value against flat_Name_Convention's bbPointName/primaryKey.
        """
        if flat_df.empty:
            return
        key_cols = [c for c in FlatNameConvention.SEARCH_COLS if c in flat_df.columns]
        shared_cols = [c for c in df.columns if c != fts_col and c in flat_df.columns]
        dis_col = self._find_col(df, PointListCols.DIS_ALTS)
        if not key_cols or not shared_cols or not dis_col:
            return

        flat_index: Dict[str, pd.Series] = {}
        for _, frow in flat_df.iterrows():
            for kc in key_cols:
                key_val = TagBuilder.safe_str(frow.get(kc, ""))
                if key_val:
                    flat_index.setdefault(key_val.lower(), frow)

        filled = 0
        for idx in df.index:
            dis_val = TagBuilder.safe_str(df.at[idx, dis_col]).lower()
            frow = flat_index.get(dis_val)
            if frow is None:
                continue
            row_filled = 0
            for col in shared_cols:
                if TagBuilder.safe_str(df.at[idx, col]):
                    continue  # already filled
                val = TagBuilder.safe_str(frow.get(col, ""))
                if val:
                    df.at[idx, col] = val
                    filled += 1
                    row_filled += 1
            if row_filled and corr_col:
                df.at[idx, corr_col] = TagBuilder.append_note(
                    df.at[idx, corr_col], f"{row_filled} cell(s) filled from flat_Name_Convention"
                )
        self._info(f"  Feature 1 — filled {filled} empty cell(s) from flat_Name_Convention.")

    # ─────────────────────────────────────────────────────────────────────────
    # fullTagset correction rules
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _fix_sensor_sp(tags: List[str]) -> List[str]:
        """
        3d — a point cannot be both 'sensor' and 'sp' (setpoint); if both are
        present, drop 'sensor' and keep 'sp'.
        ASSUMPTION: confirm this precedence rule; easy to flip if wrong.
        """
        lower_tags = {t.strip().lower() for t in tags}
        if "sensor" in lower_tags and "sp" in lower_tags:
            return [t for t in tags if t.strip().lower() != "sensor"]
        return tags

    def _force_minmax_placeholders(self, tags: List[str]) -> Tuple[List[str], bool]:
        """
        3b — force ``minVal:tobeFilledByAlgo`` / ``maxVal:tobeFilledByAlgo`` onto
        every point, replacing any existing ``minVal``/``maxVal`` tag (with a
        real value or otherwise). Mirrors PointListProcessor's own rule so
        rescued points get the same treatment as normal PointList rows.
        """
        placeholders = {
            r.split(":")[0].strip().lower(): r for r in self.REQUIRED_TAGS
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
                    changed = True
            else:
                kept.append(t)

        for key, placeholder in placeholders.items():
            if key not in satisfied:
                kept.append(placeholder)
                changed = True

        return kept, changed

    @staticmethod
    def _add_readonly_feedback_tags(tags: List[str], dis_val: str, addr_val: str) -> List[str]:
        """
        3e — add ``readOnly`` / ``feedbackControl`` / ``feedbackRead`` tags
        based on ``dis`` / ``addressType`` naming patterns, mirroring
        PointListProcessor's fullTagset column correction step 3.
        """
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
            tags, _ = TagBuilder.add_tag_if_missing(tags, "readOnly")
        if (
            (dis_val and re.search(r"(?:^|[_\-])F(?:EE)?DBACK_CTRL(?:$|[_\-])", dis_val, re.IGNORECASE))
            or (addr_val and re.search(r"\(\s*tis\s*\)", addr_val, re.IGNORECASE))
        ):
            tags, _ = TagBuilder.add_tag_if_missing(tags, "feedbackControl")
        if is_feedback_read:
            tags, _ = TagBuilder.add_tag_if_missing(tags, "feedbackRead")
        return tags

    # ─────────────────────────────────────────────────────────────────────────
    # enumConversion (from Discovery CSV possibleState) — ported from
    # PointListProcessor so rescued points get the same real enum handling
    # instead of the previous 'enum' -> 'enumConversion' string placeholder.
    # ─────────────────────────────────────────────────────────────────────────

    def _build_possible_state_lookup(self) -> Dict[str, Dict[str, str]]:
        by_tis: Dict[str, str] = {}
        by_bbai: Dict[str, str] = {}
        df = self._load_discovery_df()
        if df.empty:
            return {"by_tis": by_tis, "by_bbai": by_bbai}

        ps_col  = self._find_col(df, [DiscoveryCols.POSSIBLE_STATE])
        tis_col = self._find_col(df, DiscoveryCols.TIS_ALTS)
        bb_col  = self._find_col(df, ["bbaiPointName"])
        if not ps_col:
            return {"by_tis": by_tis, "by_bbai": by_bbai}

        for _, row in df.iterrows():
            val = TagBuilder.safe_str(row.get(ps_col, ""))
            if not val:
                continue
            if tis_col:
                key = TagBuilder.safe_str(row.get(tis_col, ""))
                if key:
                    by_tis.setdefault(key.strip().lower(), val)
            if bb_col:
                key = TagBuilder.safe_str(row.get(bb_col, ""))
                if key:
                    by_bbai.setdefault(key.strip().lower(), val)

        return {"by_tis": by_tis, "by_bbai": by_bbai}

    @staticmethod
    def _match_possible_state(
        dis_val: str, addr_val: str, lookup: Dict[str, Dict[str, str]]
    ) -> str:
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
        body = ",".join(f'""{k}"":{v}' for k, v in mapping.items())
        return f'"enumConversion:{{{body}}}"'

    def _build_enum_conversion_tag(
        self, dis_val: str, addr_val: str, lookup: Dict[str, Dict[str, str]]
    ) -> str:
        raw_ps = self._match_possible_state(dis_val, addr_val, lookup)
        mapping = self._parse_possible_state(raw_ps)
        if not mapping:
            return ""
        return self._format_enum_conversion_tag(mapping)

    _ENUM_KV_RE = re.compile(r'"+\s*([^":,{}]+?)\s*"+\s*:\s*(-?\d+)')

    @classmethod
    def _extract_enum_mapping(cls, raw: str) -> Dict[str, int]:
        mapping: Dict[str, int] = {}
        for k, v in cls._ENUM_KV_RE.findall(raw):
            k = TagBuilder.fix_enum_key_spelling(k.strip())
            if k and k not in mapping:
                try:
                    mapping[k] = int(v)
                except ValueError:
                    continue
        return mapping

    def _apply_enum_conversion(
        self,
        tags: List[str],
        dis_val: str,
        addr_val: str,
        kind_val: str,
        lookup: Dict[str, Dict[str, str]],
    ) -> List[str]:
        """
        Add ``enumConversion`` for bool/enumerate/str kind points (built from
        Discovery CSV ``possibleState``), and re-serialise any existing
        ``enumConversion`` tag to the canonical format.
        """
        if kind_val in ("bool", "enumerate", "enum", "str", "string"):
            has_enum = any(
                t.split(":")[0].strip().strip('"').lower() == "enumconversion"
                for t in tags
            )
            if not has_enum:
                enum_tag = self._build_enum_conversion_tag(dis_val, addr_val, lookup)
                if enum_tag:
                    tags = tags + [enum_tag]

        new_tags: List[str] = []
        for t in tags:
            key = t.split(":", 1)[0].strip().strip('"').strip()
            if key.lower() == "enumconversion":
                mapping = self._extract_enum_mapping(t)
                new_tags.append(self._format_enum_conversion_tag(mapping) if mapping else t.strip())
            else:
                new_tags.append(t)
        return new_tags

    @staticmethod
    def _is_deletable(fts: str) -> bool:
        """
        4 — flag a rescued point as deletable when its fullTagset contains
        nothing beyond the auto-added minVal/maxVal placeholders (i.e. no
        real tag data was ever found for it).
        ASSUMPTION: confirm this is the intended "can be deleted" criterion.
        """
        if not fts:
            return True
        keys = {t.strip().split(":")[0].strip().lower() for t in fts.split(",") if t.strip()}
        return keys.issubset({"minval", "maxval"})

    # ─────────────────────────────────────────────────────────────────────────
    # Sheet writer
    # ─────────────────────────────────────────────────────────────────────────

    def _write_back(self, ws: Worksheet, df: pd.DataFrame, deletable_rows: Set[int]) -> None:
        """Write updated cell values back, then overlay the deletable highlight."""
        headers = list(df.columns)
        equipid_col_name = self._find_col(df, ["equipId", "EquipId", "equip_id"])
        id_col_name      = self._find_col(df, ["id", "Id", "ID"])
        dis_col_name     = self._find_col(df, PointListCols.DIS_ALTS)
        dis_idx          = (headers.index(dis_col_name) + 1) if dis_col_name else None
        corr_col_name    = self._find_col(df, [PointListCols.VALIDATION_NOTES])

        # Defensive: keep the header row in sync in case a column (e.g.
        # 'ValidationNotes') didn't already exist in the source worksheet.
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
                    if sval:
                        try:
                            fval = float(sval)
                            num_val = int(fval) if fval.is_integer() else fval
                            cell = ws.cell(row=i, column=j, value=num_val)
                            cell.number_format = '0'
                        except (ValueError, TypeError):
                            cell = ws.cell(row=i, column=j, value=sval)
                            cell.number_format = '0'
                    else:
                        cell = ws.cell(row=i, column=j, value="")
                        cell.number_format = '0'
                elif col.lower().endswith("ref"):
                    sval = TagBuilder.safe_str(val)
                    std_val = TagBuilder.format_ref_literal(sval) if sval else ""
                    ws.cell(row=i, column=j, value=std_val)
                else:
                    ws.cell(row=i, column=j, value=str(val))
            if int(df_idx) in deletable_rows:
                highlight_row(ws, i, DELETABLE_FILL)
            if corr_col_name and dis_idx:
                status = str(row.get(corr_col_name, "")).lower()
                if "point name not found in flat_name_convention primarykey" in status:
                    highlight_cell(ws, i, dis_idx, VERIFY_FILL)
