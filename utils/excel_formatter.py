"""
excel_formatter.py — openpyxl helper functions used by every processor.

All style objects (fills, fonts, borders) are module-level singletons so they
are created once and reused, keeping the openpyxl style cache small.
"""
from __future__ import annotations

import re
from typing import Any, List, Optional, Set, Tuple, Union

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# ── Rich-text support (openpyxl ≥ 3.1) ───────────────────────────────────────
try:
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    _RICH_TEXT_AVAILABLE = True
except ImportError:
    _RICH_TEXT_AVAILABLE = False


# ─── Private colour helper ────────────────────────────────────────────────────

def _solid(hex_color: str) -> PatternFill:
    """Return a solid PatternFill for the given 6-char hex colour string."""
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def solid_fill(hex_color: str) -> PatternFill:
    """Public alias – create a solid PatternFill from a hex colour string."""
    return _solid(hex_color)


# ─── Module-level style singletons ───────────────────────────────────────────

YELLOW_FILL      = _solid("FFFF00")
LIGHT_GREEN_FILL = _solid("90EE90")
GREEN_FILL       = _solid("00CC44")
RED_FILL         = _solid("FF6B6B")
ORANGE_FILL      = _solid("FFA500")
DELETABLE_FILL   = _solid("FFA500")
HEADER_FILL      = _solid("4472C4")
SUMMARY_HDR_FILL = _solid("2F5496")
ROW_ALT_FILL     = _solid("EBF0FA")
WHITE_FILL       = _solid("FFFFFF")
PINK_FILL        = _solid("FF99CC")

# ─── Meaning-based fills ──────────────────────────────────────────────────────
# Each colour has ONE meaning, whether it is on a whole row or a single cell.
# The reason is always written in the row's ValidationNotes / ReviewNotes.
DUPLICATE_FILL = YELLOW_FILL       # duplicate point
CHANGED_FILL   = LIGHT_GREEN_FILL  # value changed automatically by the tool
ADDED_FILL     = GREEN_FILL        # row added / rescued by the tool
VERIFY_FILL    = PINK_FILL         # not changed (or inferred) — please verify
ACTION_FILL    = ORANGE_FILL       # manual action needed (fix, move or delete)
FAILED_FILL    = RED_FILL          # could not resolve / conflict / missing

# (hex, name, meaning) — written to the ProcessingSummary legend and README.
COLOUR_LEGEND: List[Tuple[str, str, str]] = [
    ("FFFF00", "Yellow", "Duplicate point (row)"),
    ("90EE90", "Light green", "Value changed automatically by the tool (cell) — reason in notes"),
    ("00CC44", "Green", "Row added or rescued by the tool"),
    ("FF99CC", "Pink", "Not changed, or tag inferred — please verify (reason in notes)"),
    ("FFA500", "Orange", "Manual action needed: fix the cell, move the point, or delete the row (candidate for deletion)"),
    ("FF6B6B", "Red", "Could not rescue / resolve, conflicting tag, or missing value"),
]

HEADER_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=11)
BOLD_FONT    = Font(bold=True, name="Arial", size=10)
DEFAULT_FONT = Font(name="Arial", size=10)

_THIN        = Side(style="thin")
THIN_BORDER  = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_ALIGN   = Alignment(horizontal="left",   vertical="center", wrap_text=True)


# ─── Sheet-level helpers ──────────────────────────────────────────────────────

def apply_header_row(ws: Worksheet, row: int = 1) -> None:
    """Apply bold-blue header style to every cell in the given row."""
    for cell in ws[row]:
        cell.fill      = HEADER_FILL
        cell.font      = HEADER_FONT
        cell.alignment = CENTER_ALIGN


def apply_summary_header_row(ws: Worksheet, row: int = 1) -> None:
    """Dark-blue header variant for the ProcessingSummary sheet."""
    for cell in ws[row]:
        cell.fill      = SUMMARY_HDR_FILL
        cell.font      = HEADER_FONT
        cell.alignment = CENTER_ALIGN


def freeze_first_row(ws: Worksheet) -> None:
    """Freeze panes so row 1 (header) is always visible."""
    ws.freeze_panes = "A2"


def reset_sheet_view(ws: Worksheet) -> None:
    """
    Reset the saved viewport so the sheet always opens at row 1, and unhide
    any hidden rows/columns.  Source workbooks are frequently saved with the
    scroll position (``topLeftCell``) left deep in the sheet, which makes the
    corrected file look like it opens with rows hidden/scrolled away.
    """
    ws.sheet_view.topLeftCell = "A1"
    ws.sheet_view.selection = []
    for dim in ws.row_dimensions.values():
        dim.hidden = False
    for dim in ws.column_dimensions.values():
        dim.hidden = False


def add_auto_filter(ws: Worksheet) -> None:
    """Enable auto-filter dropdown on all columns (skipped for empty sheets)."""
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def auto_column_width(
    ws: Worksheet,
    min_w: int = 8,
    max_w: int = 55,
) -> None:
    """
    Set each column's width to fit its widest cell value.
    Width is clamped to [min_w, max_w] characters.
    """
    for col_cells in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            val = cell.value
            if val is None:
                continue
            # CellRichText objects: stringify before measuring
            text_len = len(str(val))
            if text_len > max_len:
                max_len = text_len
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, min_w), max_w)


# ─── Number formatting helpers ────────────────────────────────────────────────

POINT_NUMERIC_COL_KEYS: Set[str] = {
    "id",
    "equipid",
    "writable",
    "pointaddress",
    "cov",
    "extractionfrequency",
    "maxextractionfrequency",
}


def to_numeric_value(val: Any) -> Tuple[Optional[Union[int, float, str]], str]:
    """
    Convert a cell value to a Python numeric type (int or float) and return
    (num_val, number_format).

    If val is None or empty / blank, returns (None, '0').
    If val is boolean or 'T'/'F'/'True'/'False', returns (1 or 0, '0').
    If val is numeric string, returns (int or float, '0' or '0.0#').
    If val cannot be parsed as a number, returns (val, '').
    """
    if val is None or val == "":
        return None, "0"

    if isinstance(val, bool):
        return (1 if val else 0), "0"

    if isinstance(val, int):
        return val, "0"

    if isinstance(val, float):
        if val.is_integer():
            return int(val), "0"
        return val, "0.0#"

    sval = str(val).strip()
    if not sval or sval.lower() in ("nan", "none"):
        return None, "0"

    if sval.upper() in ("T", "TRUE"):
        return 1, "0"
    if sval.upper() in ("F", "FALSE"):
        return 0, "0"

    try:
        fval = float(sval)
        if fval.is_integer():
            return int(fval), "0"
        return fval, "0.0#"
    except (ValueError, TypeError):
        return val, ""


def format_sheet_numeric_columns(
    ws: Worksheet,
    target_col_keys: Optional[Set[str]] = None,
) -> None:
    """
    Ensure all cells under specified numeric columns in a worksheet have
    proper Python numeric types (int/float) and number formats ('0' or '0.0#').
    """
    if target_col_keys is None:
        target_col_keys = POINT_NUMERIC_COL_KEYS

    if ws.max_row < 2:
        return

    header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return

    col_indices: List[Tuple[int, str]] = []
    for j, h in enumerate(header_row, start=1):
        if h is not None:
            norm = str(h).lower().replace("_", "").replace(" ", "").strip()
            if norm in target_col_keys:
                col_indices.append((j, norm))

    if not col_indices:
        return

    for row_idx in range(2, ws.max_row + 1):
        for col_idx, _ in col_indices:
            cell = ws.cell(row=row_idx, column=col_idx)
            val = cell.value
            if val is None or val == "":
                cell.number_format = '0'
                continue

            num_val, num_fmt = to_numeric_value(val)
            if num_val is not None and not isinstance(num_val, str):
                cell.value = num_val
                cell.number_format = num_fmt or '0'
            elif num_val is None:
                cell.value = ""
                cell.number_format = '0'


def apply_standard_sheet_formatting(ws: Worksheet) -> None:
    """One-call convenience: header → freeze → filter → column widths."""
    apply_header_row(ws)
    freeze_first_row(ws)
    add_auto_filter(ws)
    auto_column_width(ws)


# ─── Row / cell highlights ────────────────────────────────────────────────────

def highlight_row(ws: Worksheet, row: int, fill: PatternFill) -> None:
    """Apply a fill colour to every cell in the given 1-based row."""
    try:
        for cell in ws[row]:
            cell.fill = fill
    except TypeError:
        # Safety: merged cells or other layout anomalies
        pass


def highlight_cell(ws: Worksheet, row: int, col: int, fill: PatternFill) -> None:
    """Apply a fill colour to a single cell (1-based row and column)."""
    try:
        ws.cell(row=row, column=col).fill = fill
    except TypeError:
        pass


# ─── Rich text (bracket highlighting) ────────────────────────────────────────

def build_bracket_rich_text(text: str, bracket_color: str = "FFD700"):
    """
    Return a CellRichText value where terms inside [...] are highlighted
    in the given colour (gold by default), and plain text uses the default font.

    Falls back to a plain string if openpyxl rich-text support is unavailable.
    """
    if not text:
        return text or ""

    if not _RICH_TEXT_AVAILABLE:
        return text  # plain string fallback

    parts = re.split(r"(\[[^\]]*\])", text)
    rich  = CellRichText()
    for part in parts:
        if not part:
            continue
        if part.startswith("[") and part.endswith("]"):
            rich.append(TextBlock(InlineFont(color=bracket_color, b=True), part))
        else:
            rich.append(part)
    return rich
