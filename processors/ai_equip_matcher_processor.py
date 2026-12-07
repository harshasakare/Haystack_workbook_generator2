"""
ai_equip_matcher_processor.py — Optional sub-tool that asks Azure OpenAI to
suggest a BB Equip Abbreviation for rescuedEquip rows the deterministic
matcher (TagBuilder.match_equip_abbreviation) couldn't resolve.

Like rescued_points_processor.py, this runs standalone against an
already-saved output workbook. Suggestions are appended to the 'ReviewNotes'
column for manual review — the equipment 'dis' name is never overwritten.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from config import EquipListCols, FlatNameConvention, SheetNames
from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.base_processor import BaseProcessor
from services.ai_equip_matching_service import AIEquipMatcher, AIEquipMatchError, AzureOpenAIConfig
from services.mcp_memory_service import EquipMatchMemory, MCPMemoryConfig, MCPMemoryError
from utils.tag_builder import TagBuilder

_AI_SUGGESTION_RE = re.compile(r"AI suggestion: (\S+)")


class AIEquipMatcherProcessor(BaseProcessor):
    """Suggests BB Equip Abbreviation matches for unresolved rescuedEquip rows."""

    def __init__(
        self,
        workbook_path: Path,
        flat_name_convention_path: Optional[Path],
        ai_config: AzureOpenAIConfig,
        memory_config: Optional[MCPMemoryConfig] = None,
    ) -> None:
        super().__init__(ProcessingConfig(), ProcessingResult())
        self._wb_path   = Path(workbook_path)
        self._flat_path = Path(flat_name_convention_path) if flat_name_convention_path else None
        self._ai_config = ai_config
        self._memory_config = memory_config
        self.messages: List[str] = []

    def _info(self, msg: str) -> None:
        super()._info(msg)
        self.messages.append(msg)

    def _warn(self, msg: str) -> None:
        super()._warn(msg)
        self.messages.append(f"WARNING: {msg}")

    def _error(self, msg: str) -> None:
        super()._error(msg)
        self.messages.append(f"ERROR: {msg}")

    def process(self) -> bool:
        wb = load_workbook(str(self._wb_path))
        sheet_name = self._find_sheet(wb, SheetNames.RESCUED_EQUIP)
        if not sheet_name:
            self._error(f"'{SheetNames.RESCUED_EQUIP}' sheet not found in {self._wb_path.name}.")
            return False

        ws: Worksheet = wb[sheet_name]
        df = self._ws_to_df(ws)
        if df.empty:
            self._info("rescuedEquip sheet is empty — nothing to match.")
            return True

        corr_col = self._find_col(df, [EquipListCols.REVIEW_NOTES])
        dis_col  = self._find_col(df, EquipListCols.EQUIP_ALTS)
        type_col = self._find_col(df, ["equipment_type", "asset_type", "equipmentType"])
        if not corr_col or not dis_col:
            self._warn("No 'ReviewNotes'/'dis' column found — run the main pipeline first.")
            return False

        abbreviations = self._get_equip_abbreviations()
        if not abbreviations:
            self._warn(
                "No BB Equip Abbreviations available (flat_Name_Convention / "
                "Equipment Master not loaded) — nothing to suggest against."
            )
            return True

        # Rows still needing a name (no AI suggestion recorded yet) go to
        # AI-matching below. Rows that already carry an old "AI suggestion: X"
        # note are instead checked for confirmation — if the equipment's dis/
        # type now deterministically resolves to that same X (the user
        # manually renamed it), the match is human-confirmed and worth
        # remembering via MCP for future runs.
        candidates: List[Dict[str, str]] = []
        row_idx_by_item: Dict[int, int] = {}
        confirmations: List[Tuple[str, str, str]] = []
        for pos, idx in enumerate(df.index):
            note = TagBuilder.safe_str(df.at[idx, corr_col])
            name = TagBuilder.safe_str(df.at[idx, dis_col])
            equip_type = TagBuilder.safe_str(df.at[idx, type_col]) if type_col else ""
            if note and "AI suggestion" in note:
                confirmed = self._detect_confirmed_suggestion(note, name, equip_type, abbreviations)
                if confirmed:
                    confirmations.append((name, equip_type, confirmed))
                continue
            if not note:
                continue
            candidates.append({"index": pos, "name": name, "equipment_type": equip_type})
            row_idx_by_item[pos] = idx

        memory = EquipMatchMemory(self._memory_config) if self._memory_config and self._memory_config.is_usable() else None

        if memory and confirmations:
            try:
                memory.remember_many(confirmations)
                self._info(f"Remembered {len(confirmations)} confirmed equipment match(es) via MCP memory.")
            except MCPMemoryError as exc:
                self._warn(f"MCP memory write skipped: {exc}")

        applied = 0
        if memory and candidates:
            try:
                memory_hits = memory.lookup_many(candidates)
            except MCPMemoryError as exc:
                self._warn(f"MCP memory lookup skipped: {exc}")
                memory_hits = {}
            if memory_hits:
                for item_index, abbrev in memory_hits.items():
                    idx = row_idx_by_item.get(item_index)
                    if idx is None:
                        continue
                    df.at[idx, corr_col] = TagBuilder.append_note(
                        df.at[idx, corr_col],
                        f"Learned match: {abbrev} (remembered via MCP from a previously confirmed AI-assist match)",
                    )
                    applied += 1
                candidates = [c for c in candidates if c["index"] not in memory_hits]
                self._info(f"Applied {len(memory_hits)} remembered match(es) from MCP memory — skipping AI for those.")

        if not candidates:
            self._info("No unresolved equipment rows need AI matching.")
            if applied:
                self._write_back(ws, df, corr_col)
                wb.save(str(self._wb_path))
            return True

        self._info(f"Sending {len(candidates)} unresolved equipment name(s) to Azure OpenAI…")
        try:
            matcher = AIEquipMatcher(self._ai_config)
            suggestions = matcher.suggest_matches(candidates, abbreviations)
        except AIEquipMatchError as exc:
            self._error(str(exc))
            return False

        for item_index, abbrev in suggestions.items():
            idx = row_idx_by_item.get(item_index)
            if idx is None:
                continue
            df.at[idx, corr_col] = TagBuilder.append_note(
                df.at[idx, corr_col], f"AI suggestion: {abbrev} (review before applying)"
            )
            applied += 1

        self._write_back(ws, df, corr_col)
        wb.save(str(self._wb_path))
        self._info(
            f"AI suggested a match for {len(suggestions)}/{len(candidates)} unresolved row(s). "
            f"Review the 'ReviewNotes' column before renaming any equipment."
        )
        return True

    @staticmethod
    def _detect_confirmed_suggestion(
        note: str, name: str, equipment_type: str, abbreviations: List[str]
    ) -> Optional[str]:
        """If *note* recorded 'AI suggestion: X' and the row's current name/type
        now deterministically resolves to that same X, the user accepted it
        by manually renaming the equipment — treat X as human-confirmed."""
        m = _AI_SUGGESTION_RE.search(note)
        if not m:
            return None
        suggested = m.group(1)
        resolved = TagBuilder.match_equip_abbreviation(equipment_type, abbreviations, equipment_name=name)
        return suggested if resolved == suggested else None

    def _get_equip_abbreviations(self) -> List[str]:
        if not self._flat_path or not self._flat_path.exists():
            self._warn("flat_Name_Convention file not available.")
            return []
        xl = pd.ExcelFile(str(self._flat_path))
        if FlatNameConvention.EQUIP_SHEET not in xl.sheet_names:
            self._warn(f"Sheet '{FlatNameConvention.EQUIP_SHEET}' not found in {self._flat_path.name}.")
            return []
        equip_master_df = xl.parse(FlatNameConvention.EQUIP_SHEET)
        col = self._find_col(equip_master_df, FlatNameConvention.EQUIP_TYPE_ALTS)
        if not col:
            return []
        raw = [
            TagBuilder.safe_str(v)
            for v in equip_master_df[col]
            if TagBuilder.safe_str(v)
        ]
        return TagBuilder.expand_equip_abbreviations(raw)

    def _write_back(self, ws: Worksheet, df: pd.DataFrame, corr_col: str) -> None:
        headers = list(df.columns)
        corr_idx = headers.index(corr_col) + 1
        for i, (_, row) in enumerate(df.iterrows(), start=2):
            ws.cell(row=i, column=corr_idx, value=str(row[corr_col]))
