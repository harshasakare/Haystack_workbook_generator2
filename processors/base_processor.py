"""
base_processor.py — Abstract base class shared by all concrete processors.

Provides:
  • Shared references to config and result objects.
  • Convenience log helpers that also push errors / warnings to the result.
  • A ``_ws_to_df`` utility for reading worksheet data into a pandas DataFrame.
  • A ``_find_col`` utility for flexible column name resolution.
"""
from __future__ import annotations

import logging
from abc import ABC, abstractmethod
from typing import List, Optional

import pandas as pd
from openpyxl.worksheet.worksheet import Worksheet

from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult


class BaseProcessor(ABC):
    """Abstract base for PointList, Unmapped, EquipList, and Summary processors."""

    def __init__(self, config: ProcessingConfig, result: ProcessingResult) -> None:
        self.config = config
        self.result = result
        self.logger = logging.getLogger(self.__class__.__name__)

    # ─── Abstract interface ───────────────────────────────────────────────────

    @abstractmethod
    def process(self) -> bool:
        """
        Execute the processor's main logic.

        Returns
        -------
        bool
            ``True`` on success, ``False`` if a non-fatal error caused the
            processor to stop early.
        """

    # ─── Log helpers ─────────────────────────────────────────────────────────

    def _info(self, msg: str) -> None:
        self.logger.info(msg)

    def _warn(self, msg: str) -> None:
        self.logger.warning(msg)
        self.result.add_warning(msg)

    def _error(self, msg: str) -> None:
        self.logger.error(msg)
        self.result.add_error(msg)

    # ─── Shared utilities ─────────────────────────────────────────────────────

    @staticmethod
    def _ws_to_df(ws: Worksheet) -> pd.DataFrame:
        """
        Read a worksheet into a DataFrame using the first row as column headers.
        Uses ``values_only=True`` to avoid merged-cell complications.
        Returns an empty DataFrame if the sheet has no rows.
        """
        data = [row for row in ws.iter_rows(values_only=True)]
        if not data:
            return pd.DataFrame()
        headers = [
            str(c) if c is not None else f"Col_{i}"
            for i, c in enumerate(data[0])
        ]
        rows = data[1:]
        return pd.DataFrame(rows, columns=headers)

    @staticmethod
    def _find_col(df: pd.DataFrame, alternatives: List[str]) -> Optional[str]:
        """
        Return the first matching column name from *alternatives*.

        Resolution order:
          1. Exact match against ``df.columns``.
          2. Case-insensitive exact match (handles sheets where headers use
             different capitalisation, e.g. ``Point_Identifiers`` vs
             ``point_identifiers``).

        Returns ``None`` when no match is found.
        """
        # Pass 1 — exact match
        for name in alternatives:
            if name in df.columns:
                return name
        # Pass 2 — case-insensitive match
        cols_lower: dict = {c.lower(): c for c in df.columns}
        for name in alternatives:
            actual = cols_lower.get(name.lower())
            if actual:
                return actual
        return None
        return None

    @staticmethod
    def _find_sheet(wb, target: str) -> Optional[str]:
        """
        Locate a worksheet by name using three-tier matching:

        1. Exact match.
        2. Case-insensitive exact match.
        3. Case-insensitive match ignoring a trailing 's'
           (handles e.g. ``unmappedPointsList`` → ``unmappedPointList``).

        Returns the actual sheet name string, or ``None`` if not found.
        """
        # Tier 1 — exact match
        if target in wb.sheetnames:
            return target
        # Tier 2 — case-insensitive exact match
        #          catches: 'pointList' vs 'PointList', 'equipList' vs 'EquipList'
        target_lower = target.lower()
        for name in wb.sheetnames:
            if name.lower() == target_lower:
                return name
        # Tier 3 — case-insensitive, all 's' characters stripped
        #          catches mid-string plural variants such as
        #          'unmappedPointsList' vs 'unmappedPointList' ('Points' vs 'Point')
        target_no_s = target_lower.replace("s", "")
        for name in wb.sheetnames:
            if name.lower().replace("s", "") == target_no_s:
                return name
        return None
