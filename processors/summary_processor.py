"""
summary_processor.py — Writes the ProcessingSummary sheet with formatted
statistics from ProcessingResult.  Also lists any errors encountered.
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.worksheet import Worksheet

from config import SheetNames
from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.base_processor import BaseProcessor
from utils.excel_formatter import (
    BOLD_FONT,
    COLOUR_LEGEND,
    ROW_ALT_FILL,
    WHITE_FILL,
    apply_summary_header_row,
    auto_column_width,
    freeze_first_row,
    solid_fill,
)


class SummaryProcessor(BaseProcessor):
    """Generates the ProcessingSummary sheet from the accumulated result object."""

    def __init__(
        self,
        config: ProcessingConfig,
        result: ProcessingResult,
        wb: Workbook,
    ) -> None:
        super().__init__(config, result)
        self._wb = wb

    # ─────────────────────────────────────────────────────────────────────────
    # Public entry point
    # ─────────────────────────────────────────────────────────────────────────

    def process(self) -> bool:
        self._info(f"Writing sheet: {SheetNames.PROCESSING_SUMMARY}")

        if SheetNames.PROCESSING_SUMMARY in self._wb.sheetnames:
            del self._wb[SheetNames.PROCESSING_SUMMARY]

        ws: Worksheet = self._wb.create_sheet(SheetNames.PROCESSING_SUMMARY)
        self._write_summary(ws)
        self._info("  ProcessingSummary written.")
        return True

    # ─────────────────────────────────────────────────────────────────────────
    # Sheet construction
    # ─────────────────────────────────────────────────────────────────────────

    def _write_summary(self, ws: Worksheet) -> None:
        summary = self.result.to_summary_dict()
        metrics = summary["Metric"]
        values  = summary["Value"]

        # ── Header row ───────────────────────────────────────────────────────
        ws.append(["Metric", "Value"])
        apply_summary_header_row(ws, row=1)

        # ── Data rows with alternating fill ──────────────────────────────────
        for row_idx, (metric, value) in enumerate(zip(metrics, values), start=2):
            ws.append([metric, str(value)])
            fill = ROW_ALT_FILL if row_idx % 2 == 0 else WHITE_FILL
            ws[f"A{row_idx}"].fill = fill
            ws[f"B{row_idx}"].fill = fill
            ws[f"A{row_idx}"].font = BOLD_FONT

            # Highlight error count in red when > 0
            if metric == "Errors Encountered" and int(value or 0) > 0:
                ws[f"B{row_idx}"].font = Font(
                    bold=True, color="FF0000", name="Arial", size=10
                )

        # ── Error detail section ──────────────────────────────────────────────
        if self.result.errors:
            ws.append([])                                  # blank row
            err_hdr_row = ws.max_row + 1
            ws.append(["Errors Encountered", "Detail"])
            apply_summary_header_row(ws, row=err_hdr_row)

            err_fill = solid_fill("FFD7D7")
            for err in self.result.errors:
                ws.append(["", err])
                last = ws.max_row
                ws[f"A{last}"].fill = err_fill
                ws[f"B{last}"].fill = err_fill

        # ── Warnings section ──────────────────────────────────────────────────
        if self.result.warnings:
            ws.append([])
            warn_hdr_row = ws.max_row + 1
            ws.append(["Warnings", "Detail"])
            apply_summary_header_row(ws, row=warn_hdr_row)

            warn_fill = solid_fill("FFF3CD")
            for warn in self.result.warnings:
                ws.append(["", warn])
                last = ws.max_row
                ws[f"A{last}"].fill = warn_fill
                ws[f"B{last}"].fill = warn_fill

        # ── Colour legend ─────────────────────────────────────────────────────
        ws.append([])
        ws.append(["Colour legend", "Meaning (reason is in ValidationNotes / ReviewNotes)"])
        apply_summary_header_row(ws, row=ws.max_row)
        for hex_color, name, meaning in COLOUR_LEGEND:
            ws.append([name, meaning])
            ws[f"A{ws.max_row}"].fill = solid_fill(hex_color)
            ws[f"A{ws.max_row}"].font = BOLD_FONT

        # ── Column sizing ─────────────────────────────────────────────────────
        ws.column_dimensions["A"].width = 42
        ws.column_dimensions["B"].width = 65
        freeze_first_row(ws)
