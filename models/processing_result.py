"""
processing_result.py — Accumulates statistics, diagnostics, and output
metadata produced during a single processing run.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Dict, List


@dataclass
class ProcessingResult:
    """
    Mutable result object that every processor reads and writes during the run.
    At the end of the pipeline the UI reads it to display the summary.
    """

    # ── Counters ─────────────────────────────────────────────────────────────
    total_points:          int = 0
    duplicate_points:      int = 0
    fulltagset_corrections: int = 0
    fulltagset_column_corrections: int = 0
    rescued_points:        int = 0
    not_rescued_points:    int = 0
    rescued_equips:        int = 0
    extra_discovery_points: int = 0
    tag_name_fixes:        int = 0   # fullTagset cells repaired by utils.tag_sanitizer
    blank_rows_removed:    int = 0

    # ── Diagnostics ──────────────────────────────────────────────────────────
    errors:   List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)

    # ── Output metadata ──────────────────────────────────────────────────────
    output_path: str = ""
    timestamp:   datetime = field(default_factory=datetime.now)
    success:     bool = False

    # ─────────────────────────────────────────────────────────────────────────

    def add_error(self, msg: str) -> None:
        self.errors.append(msg)

    def add_warning(self, msg: str) -> None:
        self.warnings.append(msg)

    def to_summary_dict(self) -> Dict[str, List[Any]]:
        """
        Return a dict with 'Metric' and 'Value' lists suitable for
        writing a summary sheet or populating a QTableWidget.
        """
        metrics = [
            "Total Points Processed",
            "Duplicate Points Detected",
            "fullTagSet Corrections Applied",
            "fullTagset Column Corrections Applied",
            "Points Rescued from unmappedPointList",
            "Points NOT Rescued",
            "Extra Points from Discovery CSV",
            "Equipment Rescued",
            "fullTagset Tag-Name Fixes (Haystack QA)",
            "Blank Rows Removed",
            "Errors Encountered",
            "Warnings",
            "Output File",
            "Processing Timestamp",
        ]
        values = [
            self.total_points,
            self.duplicate_points,
            self.fulltagset_corrections,
            self.fulltagset_column_corrections,
            self.rescued_points,
            self.not_rescued_points,
            self.extra_discovery_points,
            self.rescued_equips,
            self.tag_name_fixes,
            self.blank_rows_removed,
            len(self.errors),
            len(self.warnings),
            self.output_path or "—",
            self.timestamp.strftime("%Y-%m-%d %H:%M:%S"),
        ]
        return {"Metric": metrics, "Value": values}
