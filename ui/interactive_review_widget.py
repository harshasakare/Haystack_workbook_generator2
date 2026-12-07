"""
interactive_review_widget.py — Interactive Equipment & Points Review and Bulk Editor.

Provides an advanced, responsive GUI for:
  • Reviewing equipment & points with status badges (Needs Review, Duplicate, etc.)
  • Inline editing of equipment names, point primary keys, object types, units, and dis
  • Global propagation of renames across all points, equipment, and sheets
  • Bulk find & replace and pattern renaming across multiple points & equips
  • Skipping or deleting points and equipment with visual state tracking
  • Direct safe saving back to the Excel workbook with style and format preservation
"""
from __future__ import annotations

import logging
import os
import re
import shutil
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.worksheet.worksheet import Worksheet

from PySide6.QtCore import QEvent, QObject, QRect, Qt, QTimer, Signal, Slot
from PySide6.QtGui import QAction, QBrush, QColor, QFont, QIcon
from PySide6.QtWidgets import (
    QAbstractItemView,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSplitter,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from config import Colors, PointListCols, SheetNames
from utils.excel_formatter import (
    ADDED_FILL,
    VERIFY_FILL,
    LIGHT_GREEN_FILL,
    POINT_NUMERIC_COL_KEYS,
    RED_FILL,
    YELLOW_FILL,
    apply_standard_sheet_formatting,
    format_sheet_numeric_columns,
    highlight_cell,
    highlight_row,
    solid_fill,
    to_numeric_value,
)
from utils.tag_builder import TagBuilder
from utils.tag_sanitizer import sanitize_workbook

DELETABLE_FILL_HEX = Colors.DELETABLE_ROW

logger = logging.getLogger("InteractiveReview")


def _numeric_sort_key(val: str) -> Tuple[int, Any]:
    """Sort key that orders numeric-looking ids by actual value, not text (so '2' < '10')."""
    try:
        return (0, float(val))
    except (ValueError, TypeError):
        return (1, str(val).lower())


_TRAILING_NUM_RE_FILL = re.compile(r"^(.*?)(\d+)$")


def _compute_fill_series(anchor_values: List[str], count: int) -> List[str]:
    """
    Extend a short series of cell values by ``count`` more entries, Excel
    fill-handle style:
      • Purely numeric values extrapolate by their step (e.g. 1, 2 -> 3, 4).
      • Text with a trailing number increments that number, preserving
        zero-padding width (e.g. 'AHU_01' -> 'AHU_02', 'AHU_03').
      • Anything else (no recognizable pattern) repeats the last value.
    A single anchor value assumes a step of 1 (numeric) — matches Excel's
    behavior when dragging a single-cell selection.
    """
    vals = [v for v in anchor_values if v is not None and v != ""]
    if not vals:
        return ["" for _ in range(count)]

    nums: List[float] = []
    all_numeric = True
    for v in vals:
        try:
            nums.append(float(v))
        except (TypeError, ValueError):
            all_numeric = False
            break
    if all_numeric:
        step = (nums[-1] - nums[0]) / (len(nums) - 1) if len(nums) > 1 else 1.0
        is_int_like = all(float(n).is_integer() for n in nums) and float(step).is_integer()
        out = []
        for i in range(1, count + 1):
            nxt = nums[-1] + step * i
            out.append(str(int(nxt)) if is_int_like else str(nxt))
        return out

    matches = [_TRAILING_NUM_RE_FILL.match(v) for v in vals]
    if all(matches):
        prefixes = {m.group(1) for m in matches}
        if len(prefixes) == 1:
            prefix = matches[0].group(1)
            width = len(matches[-1].group(2))
            tail_nums = [int(m.group(2)) for m in matches]
            step2 = (tail_nums[-1] - tail_nums[0]) // (len(tail_nums) - 1) if len(tail_nums) > 1 else 1
            out = []
            for i in range(1, count + 1):
                nxt = tail_nums[-1] + step2 * i
                out.append(f"{prefix}{nxt:0{width}d}" if nxt >= 0 else f"{prefix}{nxt}")
            return out

    return [vals[-1] for _ in range(count)]


class _FillHandleFilter(QObject):
    """
    Adds an Excel-style fill handle to a ``QTableWidget``: hovering the
    bottom-right corner of the current (single-column) selection shows a
    cross cursor; dragging it down extends the selected cells' values as a
    sequential series (see ``_compute_fill_series``) into the rows below.
    """
    HANDLE = 5  # px around the corner that activates the drag

    def __init__(self, table: QTableWidget) -> None:
        super().__init__(table)
        self._table = table
        self._dragging = False
        self._anchor_col: Optional[int] = None
        self._anchor_rows: List[int] = []
        self._anchor_values: List[str] = []
        self._hovering = False

    def _selection_handle_rect(self):
        """
        Returns (handle_rect, column, selected_rows) for the table's current
        selection. Both tables use SelectRows selection behavior (clicking
        any cell selects the whole row, for other bulk-action features), so
        ``selectedItems()`` always spans every column — the column to fill
        is instead taken from ``currentColumn()`` (wherever the user
        actually clicked/is focused), not inferred from the selection span.
        """
        sel_model = self._table.selectionModel()
        if not sel_model or not sel_model.hasSelection():
            return None, None, []
        rows = sorted({idx.row() for idx in sel_model.selectedIndexes()})
        if not rows:
            return None, None, []
        col = self._table.currentColumn()
        if col < 0:
            col = sel_model.selectedIndexes()[0].column()
        last_item = self._table.item(rows[-1], col)
        if not last_item:
            return None, None, []
        rect = self._table.visualItemRect(last_item)
        handle = QRect(rect.right() - self.HANDLE, rect.bottom() - self.HANDLE, self.HANDLE * 2, self.HANDLE * 2)
        return handle, col, rows

    def eventFilter(self, watched: QObject, event: QEvent) -> bool:
        if watched is not self._table.viewport():
            return False

        if event.type() == QEvent.Type.MouseButtonPress:
            handle, col, rows = self._selection_handle_rect()
            if handle and handle.contains(event.pos()):
                self._dragging = True
                self._anchor_col = col
                self._anchor_rows = rows
                self._anchor_values = [self._table.item(r, col).text() for r in rows]
                return True
            return False

        if event.type() == QEvent.Type.MouseMove:
            if self._dragging:
                return True  # swallow — actual fill happens on release
            handle, _, _ = self._selection_handle_rect()
            if handle and handle.contains(event.pos()):
                if not self._hovering:
                    self._table.viewport().setCursor(Qt.CursorShape.CrossCursor)
                    self._hovering = True
            elif self._hovering:
                self._table.viewport().unsetCursor()
                self._hovering = False
            return False

        if event.type() == QEvent.Type.MouseButtonRelease and self._dragging:
            target_row = self._table.rowAt(event.pos().y())
            if target_row < 0:
                target_row = self._table.rowCount() - 1
            self._dragging = False
            last_anchor_row = self._anchor_rows[-1]
            if target_row > last_anchor_row and self._anchor_col is not None:
                count = target_row - last_anchor_row
                new_vals = _compute_fill_series(self._anchor_values, count)
                col = self._anchor_col
                for offset, val in enumerate(new_vals, start=1):
                    item = self._table.item(last_anchor_row + offset, col)
                    if item:
                        item.setText(val)
            self._anchor_col = None
            self._anchor_rows = []
            self._anchor_values = []
            return True

        return False


def _install_fill_handle(table: QTableWidget) -> "_FillHandleFilter":
    """Attach the Excel-style fill-handle behavior to a table; returns the filter (keep a reference alive)."""
    table.viewport().setMouseTracking(True)
    handler = _FillHandleFilter(table)
    table.viewport().installEventFilter(handler)
    return handler


# ─── Data Models for Review State ─────────────────────────────────────────────

@dataclass
class PointRecord:
    row_idx: int                 # 0-based index in sheet data
    sheet_name: str              # 'rescuedPoints', 'pointList', etc.
    id_val: str
    equip_id: str
    equip_name: str
    point_name: str              # primaryKey / pointDisName / short name
    dis: str                     # full display name
    object_type: str             # AV, AI, AO, BV, BI, BO, MV, MI, MO
    unit: str
    kind: str
    writable: str
    full_tag_set: str
    corrected: str
    original_dis: str = ""
    status: str = "normal"       # 'review', 'duplicate', 'unrescued', 'deletable', 'normal'
    action_state: str = "active" # 'active', 'skipped', 'deleted'
    raw_row: Dict[str, Any] = field(default_factory=dict)
    is_modified: bool = False
    is_selected: bool = False
    # equipId as loaded from the workbook — equipment id changes are applied
    # from this on Save (one mapping for all edits, any order). A point whose
    # equipId the user edited directly keeps that value.
    orig_equip_id: str = ""
    equip_id_user_set: bool = False

    def __post_init__(self) -> None:
        if not self.orig_equip_id:
            self.orig_equip_id = self.equip_id

    def recalculate_dis(self, device_prefix: str = "100") -> str:
        """Reconstruct standardized <device_no>-<equip>-<pkey>-<otype>-<unit> string."""
        parts = [p for p in (device_prefix, self.equip_name, self.point_name, self.object_type, self.unit) if p]
        return "-".join(parts)


@dataclass
class EquipRecord:
    row_idx: int
    sheet_name: str              # 'equipList', 'rescuedEquip'
    id_val: str
    equip_name: str              # dis
    asset_type: str
    controller_id: str
    full_tag_set: str
    corrections: str
    point_count: int = 0
    status: str = "normal"       # 'rescued', 'review', 'normal'
    action_state: str = "active" # 'active', 'skipped', 'deleted'
    raw_row: Dict[str, Any] = field(default_factory=dict)
    is_modified: bool = False
    is_selected: bool = False
    orig_id: str = ""            # id as loaded from the workbook

    def __post_init__(self) -> None:
        if not self.orig_id:
            self.orig_id = self.id_val


# ─── Equipment id references (Ref tags) ───────────────────────────────────────

# 'hotWaterPlantRef:151', 'ahuRef:@5', 'ahuRef:(5,6)', 'ahuRef:[@5, @6]'. spaceRef
# / siteRef point at spaceList / the site, not at EquipList ids.
_REF_TAG_RE = re.compile(r"\b([A-Za-z]\w*Ref)\s*:\s*(\([^)]*\)|\[[^\]]*\]|@?[\w.\-]+)")
_NON_EQUIP_REFS = {"spaceref", "siteref"}


def equip_ref_ids(full_tag_set: str) -> Set[str]:
    """Normalized EquipList ids referenced by the Ref tags of *full_tag_set*."""
    ids: Set[str] = set()
    for key, val in _REF_TAG_RE.findall(full_tag_set or ""):
        if key.lower() in _NON_EQUIP_REFS:
            continue
        ids.update(TagBuilder.normalize_id(t) for t in re.findall(r"@?([\w.\-]+)", val))
    return ids


def remap_equip_refs(
    full_tag_set: str, mapping: Dict[str, str], deleted: Set[str]
) -> Tuple[str, int, List[str]]:
    """
    Rewrite every EquipList id in the Ref tags of *full_tag_set* through
    *mapping* (old id -> new id, all at once). A reference to a *deleted*
    equipment is removed (the key is kept bare, e.g. 'hotWaterPlantRef') so it
    can never point at whichever row now holds that id. Keeps the existing
    literal style ('@' prefix, '(a,b)' / '[@a, @b]' lists).
    Returns ``(new_full_tag_set, ids_changed, dangling_tags)``.
    """
    changed = 0
    dangling: List[str] = []

    def repl(m: "re.Match[str]") -> str:
        nonlocal changed
        key, val = m.group(1), m.group(2)
        if key.lower() in _NON_EQUIP_REFS:
            return m.group(0)
        tokens = re.findall(r"(@?)([\w.\-]+)", val)
        out: List[str] = []
        for at, tok in tokens:
            norm = TagBuilder.normalize_id(tok)
            if norm in deleted and norm not in mapping:
                changed += 1
                continue
            new = mapping.get(norm, norm if norm else tok)
            if new != norm:
                changed += 1
            out.append(f"{at}{new}")
        if not out:
            dangling.append(f"{key}:{val}")
            return key
        if val.startswith("("):
            return f"{key}:({','.join(out)})"
        if val.startswith("["):
            return f"{key}:[{', '.join(out)}]"
        return f"{key}:{out[0]}"

    new_fts = _REF_TAG_RE.sub(repl, full_tag_set or "")
    return new_fts, changed, dangling


# ─── Delete Matching Points Dialog ────────────────────────────────────────────

class DeleteMatchingPointsDialog(QDialog):
    """
    Confirmation dialog for deleting points with the same point name across different equipment.
    """
    def __init__(
        self,
        point_name: str,
        current_equip: str,
        matching_points: List[PointRecord],
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.point_name = point_name
        self.current_equip = current_equip
        self.matching_points = matching_points
        self.setWindowTitle(f"🗑️ Delete Same Point Across Equipment: '{point_name}'")
        self.setMinimumSize(700, 460)
        self._build_ui()

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setSpacing(10)

        # Header Info Banner
        header = QFrame()
        header.setStyleSheet("""
            QFrame {
                background-color: #181825;
                border: 1px solid #45475a;
                border-radius: 6px;
                padding: 6px 10px;
            }
        """)
        h_layout = QVBoxLayout(header)
        h_layout.setSpacing(4)

        other_pts = [p for p in self.matching_points if p.equip_name.lower() != self.current_equip.lower()]
        other_equips = sorted(list(set(p.equip_name for p in other_pts)))

        lbl_title = QLabel(
            f"<b>Target Point:</b> <span style='color: #89b4fa; font-size: 11pt;'>{self.point_name}</span>  |  "
            f"<b>Current Equip:</b> <span style='color: #a6e3a1; font-size: 11pt;'>{self.current_equip or '(None)'}</span>"
        )
        h_layout.addWidget(lbl_title)

        lbl_sub = QLabel(
            f"Found <b>{len(other_pts)}</b> matching point(s) with name '<b>{self.point_name}</b>' across <b>{len(other_equips)}</b> other equipment."
        )
        lbl_sub.setStyleSheet("color: #f9e2af; font-size: 9.5pt;")
        h_layout.addWidget(lbl_sub)
        layout.addWidget(header)

        # Scope Selection
        scope_group = QGroupBox("Select Deletion Scope")
        scope_layout = QVBoxLayout(scope_group)
        scope_layout.setSpacing(6)

        self._btn_group = QButtonGroup(self)

        self._rb_other_only = QRadioButton(
            f"Delete from other equipment only ({len(other_pts)} point(s)) — KEEP on '{self.current_equip}'"
        )
        self._rb_other_only.setChecked(True)
        self._btn_group.addButton(self._rb_other_only)
        scope_layout.addWidget(self._rb_other_only)

        self._rb_all_equips = QRadioButton(
            f"Delete from ALL equipment ({len(self.matching_points)} point(s)) — INCLUDING '{self.current_equip}'"
        )
        self._btn_group.addButton(self._rb_all_equips)
        scope_layout.addWidget(self._rb_all_equips)

        layout.addWidget(scope_group)

        # Preview Table
        layout.addWidget(QLabel("<b>Matching Points List:</b>"))
        self._preview_table = QTableWidget(len(self.matching_points), 6)
        self._preview_table.setHorizontalHeaderLabels([
            "Equipment Name", "Point Name", "Sheet", "Display Name (dis)", "ObjectType", "Current Action"
        ])
        self._preview_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        self._preview_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Interactive)
        self._preview_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self._preview_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self._preview_table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        self._preview_table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        self._preview_table.setAlternatingRowColors(True)
        self._preview_table.verticalHeader().setVisible(False)
        self._preview_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)

        for i, pt in enumerate(self.matching_points):
            is_current = (pt.equip_name.lower() == self.current_equip.lower())
            eq_item = QTableWidgetItem(f"{pt.equip_name} (Current)" if is_current else pt.equip_name)
            p_item = QTableWidgetItem(pt.point_name)
            sh_item = QTableWidgetItem(pt.sheet_name)
            dis_item = QTableWidgetItem(pt.dis)
            ot_item = QTableWidgetItem(pt.object_type)
            act_item = QTableWidgetItem(pt.action_state.upper())

            for it in (eq_item, p_item, sh_item, dis_item, ot_item, act_item):
                it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)

            if is_current:
                eq_item.setForeground(QColor("#a6e3a1"))
            else:
                eq_item.setForeground(QColor("#f38ba8"))

            self._preview_table.setItem(i, 0, eq_item)
            self._preview_table.setItem(i, 1, p_item)
            self._preview_table.setItem(i, 2, sh_item)
            self._preview_table.setItem(i, 3, dis_item)
            self._preview_table.setItem(i, 4, ot_item)
            self._preview_table.setItem(i, 5, act_item)

        layout.addWidget(self._preview_table, 1)

        # Dialog Buttons
        btn_box = QDialogButtonBox()
        self._btn_delete = QPushButton(f"🗑️ Confirm Delete ({len(other_pts)} points)")
        self._btn_delete.setStyleSheet("background-color: #f38ba8; color: #1e1e2e; font-weight: bold; padding: 6px 16px;")
        btn_cancel = btn_box.addButton(QDialogButtonBox.StandardButton.Cancel)

        btn_box.addButton(self._btn_delete, QDialogButtonBox.ButtonRole.AcceptRole)
        self._btn_delete.clicked.connect(self.accept)
        btn_cancel.clicked.connect(self.reject)

        self._rb_other_only.toggled.connect(self._on_scope_changed)

        layout.addWidget(btn_box)

    def _on_scope_changed(self) -> None:
        if self._rb_other_only.isChecked():
            other_pts = [p for p in self.matching_points if p.equip_name.lower() != self.current_equip.lower()]
            self._btn_delete.setText(f"🗑️ Confirm Delete ({len(other_pts)} points)")
        else:
            self._btn_delete.setText(f"🗑️ Confirm Delete ALL ({len(self.matching_points)} points)")

    def should_delete_all(self) -> bool:
        return self._rb_all_equips.isChecked()


# ─── Find & Replace Dialog ───────────────────────────────────────────────────

class FindReplaceDialog(QDialog):
    """Dialog for bulk find and replace operations across points and equipment."""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("⚡ Global Find & Replace")
        self.setMinimumWidth(480)
        self._build_ui()

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        info = QLabel(
            "Find and replace text across point names, equipment names, units, or full display names.\n"
            "Changes will automatically propagate and rebuild standard naming formulas."
        )
        info.setWordWrap(True)
        info.setStyleSheet("color: #a6adc8; font-size: 9.5pt;")
        layout.addWidget(info)

        form = QFormLayout()
        form.setSpacing(8)

        self._find_edit = QLineEdit()
        self._find_edit.setPlaceholderText("Text to search for…")
        form.addRow("Find what:", self._find_edit)

        self._replace_edit = QLineEdit()
        self._replace_edit.setPlaceholderText("Replacement text…")
        form.addRow("Replace with:", self._replace_edit)

        self._target_field = QComboBox()
        self._target_field.addItems([
            "Point Name / PrimaryKey",
            "Equipment Name",
            "Full Display Name (dis)",
            "Unit",
            "Object Type",
        ])
        form.addRow("Target Field:", self._target_field)

        self._scope = QComboBox()
        self._scope.addItems([
            "All Rows (Points & Equipment)",
            "Selected Rows Only",
            "Filtered / Visible Rows Only",
        ])
        form.addRow("Scope:", self._scope)

        self._match_case = QCheckBox("Match exact case")
        self._whole_word = QCheckBox("Match whole word only")
        form.addRow("", self._match_case)
        form.addRow("", self._whole_word)

        layout.addLayout(form)

        btn_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        btn_box.button(QDialogButtonBox.StandardButton.Ok).setText("Replace All")
        btn_box.accepted.connect(self.accept)
        btn_box.rejected.connect(self.reject)
        layout.addWidget(btn_box)

    def get_params(self) -> Dict[str, Any]:
        return {
            "find": self._find_edit.text(),
            "replace": self._replace_edit.text(),
            "target_field": self._target_field.currentText(),
            "scope": self._scope.currentText(),
            "match_case": self._match_case.isChecked(),
            "whole_word": self._whole_word.isChecked(),
        }


# ─── Batch Pattern Edit Dialog ────────────────────────────────────────────────

class BatchEditDialog(QDialog):
    """Dialog for batch modifying ObjectType, Unit, Prefix/Suffix, or Action State."""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("⚡ Batch Point & Equip Editor")
        self.setMinimumWidth(460)
        self._build_ui()

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        info = QLabel("Apply bulk modifications to selected or filtered points/equipment.")
        info.setStyleSheet("color: #a6adc8; font-size: 9.5pt;")
        layout.addWidget(info)

        form = QFormLayout()
        form.setSpacing(8)

        self._set_otype = QComboBox()
        self._set_otype.addItems(["(Don't Change)", "AV", "AI", "AO", "BV", "BI", "BO", "MV", "MI", "MO"])
        form.addRow("Set Object Type:", self._set_otype)

        self._set_unit = QLineEdit()
        self._set_unit.setPlaceholderText("e.g. F, CFM, P, PRH, N (leave blank to keep)")
        form.addRow("Set Unit:", self._set_unit)

        self._prefix = QLineEdit()
        self._prefix.setPlaceholderText("Prefix to add to point name (optional)")
        form.addRow("Add Point Prefix:", self._prefix)

        self._suffix = QLineEdit()
        self._suffix.setPlaceholderText("Suffix to add to point name (optional)")
        form.addRow("Add Point Suffix:", self._suffix)

        self._set_equip = QLineEdit()
        self._set_equip.setPlaceholderText("Assign to Equipment Name (optional)")
        form.addRow("Set Equipment:", self._set_equip)

        self._set_action = QComboBox()
        self._set_action.addItems(["(Don't Change)", "Set Active", "Mark Skipped", "Mark Deleted"])
        form.addRow("Action Status:", self._set_action)

        layout.addLayout(form)

        btn_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        btn_box.button(QDialogButtonBox.StandardButton.Ok).setText("Apply Changes")
        btn_box.accepted.connect(self.accept)
        btn_box.rejected.connect(self.reject)
        layout.addWidget(btn_box)

    def get_params(self) -> Dict[str, Any]:
        return {
            "object_type": self._set_otype.currentText(),
            "unit": self._set_unit.text().strip(),
            "prefix": self._prefix.text().strip(),
            "suffix": self._suffix.text().strip(),
            "equip_name": self._set_equip.text().strip(),
            "action": self._set_action.currentText(),
        }


# ─── Main Interactive Review Widget ──────────────────────────────────────────

class InteractiveReviewWidget(QWidget):
    """
    Main interactive workspace for reviewing and editing Equips & Points.
    Can be embedded directly into MainWindow's tab widget.
    """
    status_message = Signal(str)
    changes_saved = Signal(str)

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._workbook_path: Optional[Path] = None
        self._wb: Optional[Workbook] = None
        self._points: List[PointRecord] = []
        self._equips: List[EquipRecord] = []
        self._device_prefix: str = "100"
        self._is_loading_table: bool = False
        self._points_sort_col: Optional[int] = None
        self._points_sort_asc: bool = True
        self._equips_sort_col: Optional[int] = None
        self._equips_sort_asc: bool = True

        self._build_ui()

    # ─────────────────────────────────────────────────────────────────────────
    # UI Building
    # ─────────────────────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(6, 6, 6, 6)
        main_layout.setSpacing(8)

        # ── Top Toolbar Banner ────────────────────────────────────────────────
        main_layout.addWidget(self._build_top_toolbar())

        # ── Sub-Tabs: Points Review | Equipment Review ────────────────────────
        self._sub_tabs = QTabWidget()

        self._sub_tabs.addTab(self._build_points_tab(), "📍 Points Review & Editor")
        self._sub_tabs.addTab(self._build_equips_tab(), "🏢 Equipment Review & Editor")

        main_layout.addWidget(self._sub_tabs, 1)

        # ── Bottom Status & Save Bar ──────────────────────────────────────────
        main_layout.addWidget(self._build_bottom_bar())

    def _build_top_toolbar(self) -> QWidget:
        banner = QFrame()
        banner.setStyleSheet("""
            QFrame {
                background-color: #181825;
                border: 1px solid #313244;
                border-radius: 6px;
                padding: 4px;
            }
        """)
        layout = QHBoxLayout(banner)
        layout.setContentsMargins(8, 4, 8, 4)
        layout.setSpacing(10)

        # Workbook path display
        self._lbl_wb = QLabel("No workbook loaded for review.")
        self._lbl_wb.setStyleSheet("color: #fab387; font-weight: bold; font-size: 9.5pt;")
        layout.addWidget(self._lbl_wb, 1)

        btn_load = QPushButton("📂 Open Workbook…")
        btn_load.setToolTip("Open an existing Haystack output workbook to review and edit.")
        btn_load.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_load.clicked.connect(self._on_browse_and_load)

        btn_reload = QPushButton("🔄 Reload")
        btn_reload.setToolTip("Discard all unsaved edits and reload from disk.")
        btn_reload.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_reload.clicked.connect(self.reload_workbook)

        btn_find_replace = QPushButton("⚡ Find & Replace…")
        btn_find_replace.setToolTip("Bulk search and replace text across points and equipment.")
        btn_find_replace.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_find_replace.setStyleSheet("background-color: #313244; color: #89b4fa; font-weight: bold;")
        btn_find_replace.clicked.connect(self._on_find_replace_dialog)

        btn_batch = QPushButton("🛠️ Batch Edit…")
        btn_batch.setToolTip("Bulk edit ObjectType, Unit, Prefix/Suffix or Status on selected points.")
        btn_batch.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_batch.clicked.connect(self._on_batch_edit_dialog)

        layout.addWidget(btn_load)
        layout.addWidget(btn_reload)
        layout.addWidget(btn_find_replace)
        layout.addWidget(btn_batch)

        return banner

    def _build_points_tab(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(6)

        # ── Filter Bar ────────────────────────────────────────────────────────
        filter_bar = QHBoxLayout()
        filter_bar.setSpacing(8)

        filter_bar.addWidget(QLabel("Search:"))
        self._point_search = QLineEdit()
        self._point_search.setPlaceholderText("Filter by text (point name, dis, equip, unit, notes)…")
        self._point_search.textChanged.connect(self._filter_points_table)
        filter_bar.addWidget(self._point_search, 2)

        filter_bar.addWidget(QLabel("Sheet:"))
        self._point_sheet_combo = QComboBox()
        self._point_sheet_combo.addItems(["All Sheets", "rescuedPoints", "pointList", "discoveryPoints", "unmappedPointsList"])
        self._point_sheet_combo.currentTextChanged.connect(self._filter_points_table)
        filter_bar.addWidget(self._point_sheet_combo)

        filter_bar.addWidget(QLabel("Review Status:"))
        self._point_status_combo = QComboBox()
        self._point_status_combo.addItems([
            "All Statuses",
            "🟡 Needs Review (Yellow)",
            "🔴 Duplicate / Unrescued",
            "🟠 Deletable Candidates",
            "🟢 Rescued",
            "✏️ Modified Items",
            "🗑️ Deleted / Skipped",
        ])
        self._point_status_combo.currentTextChanged.connect(self._filter_points_table)
        filter_bar.addWidget(self._point_status_combo)

        filter_bar.addWidget(QLabel("Equip:"))
        self._point_equip_combo = QComboBox()
        self._point_equip_combo.addItem("All Equipment")
        self._point_equip_combo.currentTextChanged.connect(self._filter_points_table)
        filter_bar.addWidget(self._point_equip_combo)

        filter_bar.addWidget(QLabel("ObjectType:"))
        self._point_otype_combo = QComboBox()
        self._point_otype_combo.addItems(["All Types", "AV", "AI", "AO", "BV", "BI", "BO", "MV", "MI", "MO"])
        self._point_otype_combo.currentTextChanged.connect(self._filter_points_table)
        filter_bar.addWidget(self._point_otype_combo)

        filter_bar.addWidget(QLabel("Sort By:"))
        self._point_sort_combo = QComboBox()
        self._point_sort_combo.addItems([
            "Default (Sheet Order)",
            "Equip Name (A → Z)",
            "Equip Name (Z → A)",
            "Point Name (A → Z)",
            "Point Name (Z → A)",
            "Status (Review First)",
            "Sheet (A → Z)",
            "Display Name (dis) (A → Z)",
            "Display Name (dis) (Z → A)",
            "ObjectType (A → Z)",
            "Unit (A → Z)",
            "Action (Active First)",
        ])
        self._point_sort_combo.currentTextChanged.connect(self._on_point_sort_combo_changed)
        filter_bar.addWidget(self._point_sort_combo)

        layout.addLayout(filter_bar)

        # ── Table Action Buttons ──────────────────────────────────────────────
        action_bar = QHBoxLayout()
        action_bar.setSpacing(6)

        btn_select_all = QPushButton("Select All")
        btn_select_all.clicked.connect(lambda: self._set_all_points_selected(True))
        btn_select_none = QPushButton("Clear Selection")
        btn_select_none.clicked.connect(lambda: self._set_all_points_selected(False))

        btn_mark_skip = QPushButton("⏭️ Skip Selected")
        btn_mark_skip.setToolTip("Mark selected points as Skipped (excluded from output).")
        btn_mark_skip.clicked.connect(lambda: self._set_selected_points_action("skipped"))

        btn_mark_delete = QPushButton("🗑️ Delete Selected")
        btn_mark_delete.setToolTip("Mark selected points as Deleted.")
        btn_mark_delete.clicked.connect(lambda: self._set_selected_points_action("deleted"))

        btn_restore = QPushButton("↩️ Restore Selected")
        btn_restore.setToolTip("Restore selected points back to Active.")
        btn_restore.clicked.connect(lambda: self._set_selected_points_action("active"))

        btn_del_cross_equip = QPushButton("🗑️ Delete Same Point in Other Equips…")
        btn_del_cross_equip.setToolTip(
            "Find all occurrences of the selected point name across other equipment and prompt to delete them upon confirmation."
        )
        btn_del_cross_equip.setStyleSheet("background-color: #3b2a3a; color: #f38ba8; font-weight: bold; border: 1px solid #f38ba8;")
        btn_del_cross_equip.clicked.connect(lambda: self._on_delete_same_point_across_equips())

        btn_del_candidates = QPushButton("🧹 Delete All Deletable Candidates")
        btn_del_candidates.setToolTip("Automatically mark all flagged deletable placeholder points as Deleted.")
        btn_del_candidates.clicked.connect(self._delete_all_deletable_candidates)

        action_bar.addWidget(btn_select_all)
        action_bar.addWidget(btn_select_none)
        action_bar.addWidget(btn_mark_skip)
        action_bar.addWidget(btn_mark_delete)
        action_bar.addWidget(btn_restore)
        action_bar.addWidget(btn_del_cross_equip)
        action_bar.addStretch()
        action_bar.addWidget(btn_del_candidates)

        layout.addLayout(action_bar)

        # ── Points Table ──────────────────────────────────────────────────────
        self._points_table = QTableWidget(0, 13)
        self._points_table.setHorizontalHeaderLabels([
            "✓", "Status", "Action", "Sheet", "Equip Name", "Point Name / PKEY",
            "Display Name (dis)", "ObjectType", "Unit", "Kind", "Writable", "equipId", "ValidationNotes"
        ])
        self._points_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self._points_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self._points_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self._points_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self._points_table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.Interactive)
        self._points_table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.Interactive)
        self._points_table.horizontalHeader().setSectionResizeMode(6, QHeaderView.ResizeMode.Stretch)
        self._points_table.horizontalHeader().setSectionResizeMode(7, QHeaderView.ResizeMode.ResizeToContents)
        self._points_table.horizontalHeader().setSectionResizeMode(8, QHeaderView.ResizeMode.ResizeToContents)
        self._points_table.horizontalHeader().setSectionResizeMode(9, QHeaderView.ResizeMode.ResizeToContents)
        self._points_table.horizontalHeader().setSectionResizeMode(10, QHeaderView.ResizeMode.ResizeToContents)
        self._points_table.horizontalHeader().setSectionResizeMode(11, QHeaderView.ResizeMode.ResizeToContents)
        self._points_table.horizontalHeader().setSectionResizeMode(12, QHeaderView.ResizeMode.Interactive)

        self._points_table.horizontalHeader().setSortIndicatorShown(True)
        self._points_table.horizontalHeader().sectionClicked.connect(self._on_points_header_clicked)
        self._points_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._points_table.customContextMenuRequested.connect(self._show_point_context_menu)

        self._points_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._points_table.setAlternatingRowColors(True)
        self._points_table.verticalHeader().setVisible(False)
        self._points_table.cellChanged.connect(self._on_point_cell_changed)
        self._points_fill_handle = _install_fill_handle(self._points_table)

        layout.addWidget(self._points_table, 1)

        return widget

    def _build_equips_tab(self) -> QWidget:
        widget = QWidget()
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(6)

        # ── Equip Filters & Actions ───────────────────────────────────────────
        bar = QHBoxLayout()
        bar.setSpacing(8)

        bar.addWidget(QLabel("Search:"))
        self._equip_search = QLineEdit()
        self._equip_search.setPlaceholderText("Filter equipment by name, type, controllerId…")
        self._equip_search.textChanged.connect(self._filter_equips_table)
        bar.addWidget(self._equip_search, 2)

        bar.addWidget(QLabel("Sheet:"))
        self._equip_sheet_combo = QComboBox()
        self._equip_sheet_combo.addItems(["All Sheets", "rescuedEquip", "equipList"])
        self._equip_sheet_combo.currentTextChanged.connect(self._filter_equips_table)
        bar.addWidget(self._equip_sheet_combo)

        bar.addWidget(QLabel("Sort By:"))
        self._equip_sort_combo = QComboBox()
        self._equip_sort_combo.addItems([
            "Default (Sheet Order)",
            "Equipment Name (A → Z)",
            "Equipment Name (Z → A)",
            "Asset Type (A → Z)",
            "Points Count (High → Low)",
            "Points Count (Low → High)",
            "Status (Review First)",
            "Sheet (A → Z)",
        ])
        self._equip_sort_combo.currentTextChanged.connect(self._on_equip_sort_combo_changed)
        bar.addWidget(self._equip_sort_combo)

        btn_propagate = QPushButton("🔄 Propagate Equip Renames to All Points")
        btn_propagate.setToolTip("Updates all point dis names and equipName references across pointList and rescuedPoints.")
        btn_propagate.setStyleSheet("background-color: #313244; color: #a6e3a1; font-weight: bold;")
        btn_propagate.clicked.connect(self._propagate_all_equip_renames)
        bar.addWidget(btn_propagate)

        layout.addLayout(bar)

        # ── Equip Table ───────────────────────────────────────────────────────
        self._equips_table = QTableWidget(0, 9)
        self._equips_table.setHorizontalHeaderLabels([
            "Status", "Action", "Sheet", "ID", "Equipment Name (dis)", "Asset Type", "controllerId", "Points Count", "ReviewNotes"
        ])
        self._equips_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self._equips_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self._equips_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self._equips_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self._equips_table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeMode.Interactive)
        self._equips_table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeMode.Interactive)
        self._equips_table.horizontalHeader().setSectionResizeMode(6, QHeaderView.ResizeMode.Interactive)
        self._equips_table.horizontalHeader().setSectionResizeMode(7, QHeaderView.ResizeMode.ResizeToContents)
        self._equips_table.horizontalHeader().setSectionResizeMode(8, QHeaderView.ResizeMode.Stretch)

        self._equips_table.horizontalHeader().setSortIndicatorShown(True)
        self._equips_table.horizontalHeader().sectionClicked.connect(self._on_equips_header_clicked)

        self._equips_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._equips_table.setAlternatingRowColors(True)
        self._equips_table.verticalHeader().setVisible(False)
        self._equips_table.cellChanged.connect(self._on_equip_cell_changed)
        self._equips_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._equips_table.customContextMenuRequested.connect(self._show_equip_context_menu)
        self._equips_fill_handle = _install_fill_handle(self._equips_table)

        layout.addWidget(self._equips_table, 1)

        return widget

    def _build_bottom_bar(self) -> QWidget:
        bar = QFrame()
        bar.setStyleSheet("""
            QFrame {
                background-color: #181825;
                border: 1px solid #313244;
                border-radius: 6px;
                padding: 4px 8px;
            }
        """)
        layout = QHBoxLayout(bar)
        layout.setContentsMargins(6, 4, 6, 4)
        layout.setSpacing(12)

        self._lbl_stats = QLabel("Total: 0 Points | 0 Equips")
        self._lbl_stats.setStyleSheet("font-weight: bold; color: #cdd6f4;")
        layout.addWidget(self._lbl_stats, 1)

        btn_revert = QPushButton("↩️ Reset Edits")
        btn_revert.setToolTip("Discard all unsaved edits and reload workbook state.")
        btn_revert.clicked.connect(self.reload_workbook)

        self._btn_save = QPushButton("💾 Apply & Save to Workbook")
        self._btn_save.setObjectName("startBtn")
        self._btn_save.setToolTip("Write all changes, deletions, and name standardizations back to the Excel workbook.")
        self._btn_save.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_save.clicked.connect(self.save_changes_to_workbook)

        layout.addWidget(btn_revert)
        layout.addWidget(self._btn_save)

        return bar

    # ─────────────────────────────────────────────────────────────────────────
    # Workbook Loading & Parsing
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _on_browse_and_load(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, "Open Haystack Output Workbook to Review", "", "Excel Files (*.xlsx *.xls);;All Files (*.*)"
        )
        if path:
            self.load_workbook(Path(path))

    def load_workbook(self, path: Path) -> bool:
        """Load a workbook into the interactive review session."""
        if not path.exists():
            QMessageBox.warning(self, "File Not Found", f"Cannot find workbook:\n{path}")
            return False

        self._workbook_path = path
        self._lbl_wb.setText(f"📖 Reviewing: {path.name}")
        self.status_message.emit(f"Loading {path.name} into review workspace…")

        try:
            wb = load_workbook(str(path), data_only=False)
            self._wb = wb
            self._parse_workbook_data(wb)
            self._populate_tables()
            self._refresh_stats()
            self.status_message.emit(f"Loaded {len(self._points):,} points and {len(self._equips):,} equips for review.")
            return True
        except Exception as exc:
            logger.exception("Failed to load workbook for review")
            QMessageBox.critical(self, "Load Failed", f"Could not open workbook for review:\n\n{exc}")
            return False

    @Slot()
    def reload_workbook(self) -> None:
        if self._workbook_path:
            self.load_workbook(self._workbook_path)

    def _parse_workbook_data(self, wb: Workbook) -> None:
        """Extract PointRecord and EquipRecord models from workbook sheets."""
        self._points.clear()
        self._equips.clear()
        self._device_prefix = ""

        # ── 1. Parse Equipment Sheets (rescuedEquip, equipList) ───────────────
        equip_names_set: Set[str] = set()
        seen_equip_sheets: Set[str] = set()

        for sheet_target in ("rescuedequip", "equiplist"):
            for actual_name in wb.sheetnames:
                if actual_name.lower() == sheet_target and actual_name not in seen_equip_sheets:
                    seen_equip_sheets.add(actual_name)
                    ws: Worksheet = wb[actual_name]
                    rows = list(ws.iter_rows(values_only=True))
                    if len(rows) < 2:
                        continue
                    headers = [str(c) if c is not None else f"col_{j}" for j, c in enumerate(rows[0])]
                    h_map = {h.lower(): j for j, h in enumerate(headers)}

                    id_idx = h_map.get("id")
                    dis_idx = h_map.get("dis") or h_map.get("equipmentname") or h_map.get("equipname")
                    asset_idx = h_map.get("assettype") or h_map.get("equipmenttype")
                    ctrl_idx = h_map.get("controllerid")
                    fts_idx = h_map.get("fulltagset")
                    corr_idx = h_map.get("reviewnotes")

                    for r_idx, row_vals in enumerate(rows[1:]):
                        id_v = TagBuilder.safe_str(row_vals[id_idx]) if id_idx is not None and id_idx < len(row_vals) else ""
                        dis_v = TagBuilder.safe_str(row_vals[dis_idx]) if dis_idx is not None and dis_idx < len(row_vals) else ""
                        asset_v = TagBuilder.safe_str(row_vals[asset_idx]) if asset_idx is not None and asset_idx < len(row_vals) else ""
                        ctrl_v = TagBuilder.safe_str(row_vals[ctrl_idx]) if ctrl_idx is not None and ctrl_idx < len(row_vals) else ""
                        fts_v = TagBuilder.safe_str(row_vals[fts_idx]) if fts_idx is not None and fts_idx < len(row_vals) else ""
                        corr_v = TagBuilder.safe_str(row_vals[corr_idx]) if corr_idx is not None and corr_idx < len(row_vals) else ""

                        if not dis_v:
                            continue

                        equip_names_set.add(dis_v)
                        status = "rescued" if "rescue" in actual_name.lower() else "normal"
                        if "review" in corr_v.lower() or "suggest" in corr_v.lower():
                            status = "review"

                        raw_d = {headers[j]: row_vals[j] for j in range(min(len(headers), len(row_vals)))}

                        self._equips.append(EquipRecord(
                            row_idx=r_idx,
                            sheet_name=actual_name,
                            id_val=id_v,
                            equip_name=dis_v,
                            asset_type=asset_v,
                            controller_id=ctrl_v,
                            full_tag_set=fts_v,
                            corrections=corr_v,
                            status=status,
                            raw_row=raw_d,
                        ))

        # ── 2. Parse Points Sheets (rescuedPoints, pointList, discoveryPoints, unmappedPointList)
        equip_point_counts: Dict[str, int] = {}
        seen_point_sheets: Set[str] = set()

        for sheet_target in ("rescuedpoints", "pointlist", "discoverypoints", "unmappedpointlist", "unmappedpointslist"):
            for actual_name in wb.sheetnames:
                if actual_name.lower() == sheet_target and actual_name not in seen_point_sheets:
                    seen_point_sheets.add(actual_name)
                    ws = wb[actual_name]
                    rows = list(ws.iter_rows(values_only=True))
                    if len(rows) < 2:
                        continue
                    headers = [str(c) if c is not None else f"col_{j}" for j, c in enumerate(rows[0])]
                    h_map = {h.lower(): j for j, h in enumerate(headers)}

                    id_idx = h_map.get("id")
                    dis_idx = h_map.get("dis")
                    eq_idx = h_map.get("equipname") or h_map.get("equipmentname")
                    eqid_idx = h_map.get("equipid")
                    pdis_idx = h_map.get("pointdisname") or h_map.get("primarykey") or h_map.get("pointname")
                    otype_idx = h_map.get("objecttype")
                    unit_idx = h_map.get("unit")
                    kind_idx = h_map.get("kind")
                    w_idx = h_map.get("writable")
                    fts_idx = h_map.get("fulltagset")
                    corr_idx = h_map.get("validationnotes")

                    for r_idx, row_vals in enumerate(rows[1:]):
                        dis_v = TagBuilder.safe_str(row_vals[dis_idx]) if dis_idx is not None and dis_idx < len(row_vals) else ""
                        eq_v = TagBuilder.safe_str(row_vals[eq_idx]) if eq_idx is not None and eq_idx < len(row_vals) else ""
                        pdis_v = TagBuilder.safe_str(row_vals[pdis_idx]) if pdis_idx is not None and pdis_idx < len(row_vals) else ""
                        otype_v = TagBuilder.safe_str(row_vals[otype_idx]) if otype_idx is not None and otype_idx < len(row_vals) else ""
                        unit_v = TagBuilder.safe_str(row_vals[unit_idx]) if unit_idx is not None and unit_idx < len(row_vals) else ""
                        kind_v = TagBuilder.safe_str(row_vals[kind_idx]) if kind_idx is not None and kind_idx < len(row_vals) else ""
                        w_v = TagBuilder.safe_str(row_vals[w_idx]) if w_idx is not None and w_idx < len(row_vals) else ""
                        fts_v = TagBuilder.safe_str(row_vals[fts_idx]) if fts_idx is not None and fts_idx < len(row_vals) else ""
                        corr_v = TagBuilder.safe_str(row_vals[corr_idx]) if corr_idx is not None and corr_idx < len(row_vals) else ""
                        id_v = TagBuilder.safe_str(row_vals[id_idx]) if id_idx is not None and id_idx < len(row_vals) else ""
                        eqid_v = TagBuilder.safe_str(row_vals[eqid_idx]) if eqid_idx is not None and eqid_idx < len(row_vals) else ""

                        if not dis_v and not pdis_v:
                            continue

                        # Infer equipment name & point name from dis if separate columns are blank
                        # Standard format: <device_prefix>-<equip>-<pkey>-<otype>-<unit>
                        if dis_v and "-" in dis_v:
                            parts = dis_v.split("-")
                            if len(parts) >= 3:
                                if not self._device_prefix and parts[0].isdigit():
                                    self._device_prefix = parts[0]
                                if not eq_v:
                                    eq_v = parts[1]
                                if not pdis_v:
                                    pdis_v = parts[2]
                                if not otype_v and len(parts) >= 4:
                                    otype_v = parts[3]
                                if not unit_v and len(parts) >= 5:
                                    unit_v = parts[4]

                        # Tally point counts for equipment
                        if eq_v:
                            equip_point_counts[eq_v.lower()] = equip_point_counts.get(eq_v.lower(), 0) + 1
                            equip_names_set.add(eq_v)

                        # Determine status
                        corr_lower = corr_v.lower()
                        status = "normal"
                        if "candidate for deletion" in corr_lower:
                            status = "deletable"
                        elif "point name not found in flat_name_convention primarykey" in corr_lower or "manual review" in corr_lower:
                            status = "review"
                        elif "duplicate" in corr_lower:
                            status = "duplicate"
                        elif "not rescued" in corr_lower:
                            status = "unrescued"
                        elif "rescue" in actual_name.lower():
                            status = "rescued"

                        # Check if deletable candidate
                        if not fts_v or all(k in ("minval", "maxval") for k in [t.split(":")[0].strip().lower() for t in fts_v.split(",") if t.strip()]):
                            if "rescue" in actual_name.lower():
                                status = "deletable" if status == "normal" else status

                        raw_d = {headers[j]: row_vals[j] for j in range(min(len(headers), len(row_vals)))}

                        self._points.append(PointRecord(
                            row_idx=r_idx,
                            sheet_name=actual_name,
                            id_val=id_v,
                            equip_id=eqid_v,
                            equip_name=eq_v,
                            point_name=pdis_v,
                            dis=dis_v,
                            object_type=otype_v,
                            unit=unit_v,
                            kind=kind_v,
                            writable=w_v,
                            full_tag_set=fts_v,
                            corrected=corr_v,
                            original_dis=dis_v,
                            status=status,
                            raw_row=raw_d,
                        ))

        if not self._device_prefix:
            self._device_prefix = "100"

        # Update point counts in equips
        for eq in self._equips:
            eq.point_count = equip_point_counts.get(eq.equip_name.lower(), 0)

        # Update Equip filter combo
        self._point_equip_combo.blockSignals(True)
        self._point_equip_combo.clear()
        self._point_equip_combo.addItem("All Equipment")
        for ename in sorted(list(equip_names_set)):
            if ename:
                self._point_equip_combo.addItem(ename)
        self._point_equip_combo.blockSignals(False)

    # ─────────────────────────────────────────────────────────────────────────
    # Table Population & Rendering
    # ─────────────────────────────────────────────────────────────────────────

    def _populate_tables(self) -> None:
        self._is_loading_table = True
        self._populate_points_table()
        self._populate_equips_table()
        self._is_loading_table = False

    def _populate_points_table(self) -> None:
        self._points_table.setRowCount(0)
        self._points_table.setRowCount(len(self._points))

        yellow_bg = QColor("#594800")
        red_bg    = QColor("#591c24")
        green_bg  = QColor("#1c4d29")
        orange_bg = QColor("#5c3800")

        for row_i, pt in enumerate(self._points):
            # 0: Checkbox
            chk_item = QTableWidgetItem()
            chk_item.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
            chk_item.setCheckState(Qt.CheckState.Checked if pt.is_selected else Qt.CheckState.Unchecked)
            chk_item.setData(Qt.ItemDataRole.UserRole, pt)
            self._points_table.setItem(row_i, 0, chk_item)

            # 1: Status Badge
            badge = "⚪ Normal"
            if pt.status == "review":
                badge = "🟡 Review"
            elif pt.status == "duplicate":
                badge = "🔴 Duplicate"
            elif pt.status == "unrescued":
                badge = "🔴 Unrescued"
            elif pt.status == "deletable":
                badge = "🟠 Deletable"
            elif pt.status == "rescued":
                badge = "🟢 Rescued"
            s_item = QTableWidgetItem(badge)
            s_item.setFlags(s_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self._points_table.setItem(row_i, 1, s_item)

            # 2: Action State
            act_item = QTableWidgetItem(pt.action_state.upper())
            act_item.setFlags(act_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self._points_table.setItem(row_i, 2, act_item)

            # 3: Sheet
            sheet_item = QTableWidgetItem(pt.sheet_name)
            sheet_item.setFlags(sheet_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self._points_table.setItem(row_i, 3, sheet_item)

            # 4: Equip Name (Editable)
            eq_item = QTableWidgetItem(pt.equip_name)
            self._points_table.setItem(row_i, 4, eq_item)

            # 5: Point Name / PKEY (Editable)
            p_item = QTableWidgetItem(pt.point_name)
            self._points_table.setItem(row_i, 5, p_item)

            # 6: Full Display Name (dis) (Editable)
            dis_item = QTableWidgetItem(pt.dis)
            self._points_table.setItem(row_i, 6, dis_item)

            # 7: ObjectType (Editable)
            otype_item = QTableWidgetItem(pt.object_type)
            self._points_table.setItem(row_i, 7, otype_item)

            # 8: Unit (Editable)
            unit_item = QTableWidgetItem(pt.unit)
            self._points_table.setItem(row_i, 8, unit_item)

            # 9: Kind
            kind_item = QTableWidgetItem(pt.kind)
            self._points_table.setItem(row_i, 9, kind_item)

            # 10: Writable
            w_item = QTableWidgetItem(str(pt.writable))
            self._points_table.setItem(row_i, 10, w_item)

            # 11: equipId
            eqid_item = QTableWidgetItem(str(pt.equip_id))
            self._points_table.setItem(row_i, 11, eqid_item)

            # 12: Notes / Corrected
            corr_item = QTableWidgetItem(pt.corrected)
            corr_item.setFlags(corr_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self._points_table.setItem(row_i, 12, corr_item)

            # Visual highlights
            if pt.status == "review":
                dis_item.setBackground(yellow_bg)
                p_item.setBackground(yellow_bg)
            elif pt.status in ("duplicate", "unrescued"):
                s_item.setBackground(red_bg)
            elif pt.status == "deletable":
                s_item.setBackground(orange_bg)
            elif pt.status == "rescued":
                s_item.setBackground(green_bg)

            if pt.is_modified:
                for col_idx in range(13):
                    it = self._points_table.item(row_i, col_idx)
                    if it:
                        it.setForeground(QColor("#89dceb"))

            if pt.action_state in ("deleted", "skipped"):
                for col_idx in range(13):
                    it = self._points_table.item(row_i, col_idx)
                    if it:
                        it.setForeground(QColor("#7f849c"))
                        f = it.font()
                        f.setStrikeOut(pt.action_state == "deleted")
                        f.setItalic(pt.action_state == "skipped")
                        it.setFont(f)

    def _populate_equips_table(self) -> None:
        self._equips_table.setRowCount(0)
        self._equips_table.setRowCount(len(self._equips))

        green_bg = QColor("#1c4d29")
        yellow_bg = QColor("#594800")

        for row_i, eq in enumerate(self._equips):
            # 0: Status
            badge = "🟢 Rescued" if eq.status == "rescued" else "⚪ Existing"
            if eq.status == "review":
                badge = "🟡 Review"
            s_item = QTableWidgetItem(badge)
            s_item.setFlags(s_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            s_item.setData(Qt.ItemDataRole.UserRole, eq)
            if eq.status == "rescued":
                s_item.setBackground(green_bg)
            elif eq.status == "review":
                s_item.setBackground(yellow_bg)
            self._equips_table.setItem(row_i, 0, s_item)

            # 1: Action State
            act_item = QTableWidgetItem(eq.action_state.upper())
            act_item.setFlags(act_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self._equips_table.setItem(row_i, 1, act_item)

            # 2: Sheet
            sheet_item = QTableWidgetItem(eq.sheet_name)
            sheet_item.setFlags(sheet_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self._equips_table.setItem(row_i, 2, sheet_item)

            # 3: ID (editable — supports manual renumber & fill-handle series)
            id_item = QTableWidgetItem(str(eq.id_val))
            self._equips_table.setItem(row_i, 3, id_item)

            # 4: Equipment Name (Editable)
            ename_item = QTableWidgetItem(eq.equip_name)
            self._equips_table.setItem(row_i, 4, ename_item)

            # 5: Asset Type (Editable)
            atype_item = QTableWidgetItem(eq.asset_type)
            self._equips_table.setItem(row_i, 5, atype_item)

            # 6: controllerId
            ctrl_item = QTableWidgetItem(eq.controller_id)
            ctrl_item.setFlags(ctrl_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self._equips_table.setItem(row_i, 6, ctrl_item)

            # 7: Points Count
            pc_item = QTableWidgetItem(str(eq.point_count))
            pc_item.setFlags(pc_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self._equips_table.setItem(row_i, 7, pc_item)

            # 8: Corrections / Notes
            corr_item = QTableWidgetItem(eq.corrections)
            self._equips_table.setItem(row_i, 8, corr_item)

            if eq.is_modified:
                for col_idx in range(9):
                    it = self._equips_table.item(row_i, col_idx)
                    if it:
                        it.setForeground(QColor("#89dceb"))

            if eq.action_state in ("deleted", "skipped"):
                for col_idx in range(9):
                    it = self._equips_table.item(row_i, col_idx)
                    if it:
                        it.setForeground(QColor("#7f849c"))
                        f = it.font()
                        f.setStrikeOut(eq.action_state == "deleted")
                        f.setItalic(eq.action_state == "skipped")
                        it.setFont(f)

    # ─────────────────────────────────────────────────────────────────────────
    # Filtering
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _filter_points_table(self) -> None:
        search_txt = self._point_search.text().strip().lower()
        sheet_filt = self._point_sheet_combo.currentText()
        status_filt = self._point_status_combo.currentText()
        equip_filt = self._point_equip_combo.currentText().lower()
        otype_filt = self._point_otype_combo.currentText()

        for row_i, pt in enumerate(self._points):
            show = True

            # Sheet filter
            if sheet_filt != "All Sheets" and pt.sheet_name != sheet_filt:
                show = False

            # Status filter
            if show and status_filt != "All Statuses":
                if "Needs Review" in status_filt and pt.status != "review":
                    show = False
                elif "Duplicate" in status_filt and pt.status not in ("duplicate", "unrescued"):
                    show = False
                elif "Deletable" in status_filt and pt.status != "deletable":
                    show = False
                elif "Rescued" in status_filt and pt.status != "rescued":
                    show = False
                elif "Modified" in status_filt and not pt.is_modified:
                    show = False
                elif "Deleted" in status_filt and pt.action_state not in ("deleted", "skipped"):
                    show = False

            # Equip filter
            if show and equip_filt != "all equipment" and pt.equip_name.lower() != equip_filt:
                show = False

            # ObjectType filter
            if show and otype_filt != "All Types" and pt.object_type != otype_filt:
                show = False

            # Search text
            if show and search_txt:
                combined = f"{pt.point_name} {pt.dis} {pt.equip_name} {pt.object_type} {pt.unit} {pt.corrected} {pt.full_tag_set}".lower()
                if search_txt not in combined:
                    show = False

            self._points_table.setRowHidden(row_i, not show)

    @Slot()
    def _filter_equips_table(self) -> None:
        search_txt = self._equip_search.text().strip().lower()
        sheet_filt = self._equip_sheet_combo.currentText()

        for row_i, eq in enumerate(self._equips):
            show = True
            if sheet_filt != "All Sheets" and eq.sheet_name != sheet_filt:
                show = False
            if show and search_txt:
                combined = f"{eq.equip_name} {eq.asset_type} {eq.controller_id} {eq.corrections}".lower()
                if search_txt not in combined:
                    show = False
            self._equips_table.setRowHidden(row_i, not show)

    # ─────────────────────────────────────────────────────────────────────────
    # Inline Editing Handlers
    # ─────────────────────────────────────────────────────────────────────────

    @Slot(int, int)
    def _on_point_cell_changed(self, row: int, col: int) -> None:
        if self._is_loading_table:
            return

        c0_item = self._points_table.item(row, 0)
        pt = c0_item.data(Qt.ItemDataRole.UserRole) if c0_item else None
        if not isinstance(pt, PointRecord):
            if row < len(self._points):
                pt = self._points[row]
            else:
                return

        item = self._points_table.item(row, col)
        if not item:
            return

        if col == 0:  # Checkbox toggle
            pt.is_selected = (item.checkState() == Qt.CheckState.Checked)
            return

        new_val = item.text().strip()
        changed = False

        if col == 4:  # Equip Name changed
            if pt.equip_name != new_val:
                pt.equip_name = new_val
                pt.dis = pt.recalculate_dis(self._device_prefix)
                changed = True
        elif col == 5:  # Point Name / PrimaryKey changed
            if pt.point_name != new_val:
                pt.point_name = new_val
                pt.dis = pt.recalculate_dis(self._device_prefix)
                changed = True
        elif col == 6:  # Full Display Name (dis) changed
            if pt.dis != new_val:
                pt.dis = new_val
                changed = True
        elif col == 7:  # ObjectType changed
            if pt.object_type != new_val:
                pt.object_type = new_val.upper()
                pt.dis = pt.recalculate_dis(self._device_prefix)
                changed = True
        elif col == 8:  # Unit changed
            if pt.unit != new_val:
                pt.unit = new_val
                pt.dis = pt.recalculate_dis(self._device_prefix)
                changed = True
        elif col == 9:  # Kind changed
            if pt.kind != new_val:
                pt.kind = new_val
                changed = True
        elif col == 10: # Writable changed
            if pt.writable != new_val:
                pt.writable = new_val
                changed = True
        elif col == 11: # equipId changed
            if pt.equip_id != new_val:
                pt.equip_id = new_val
                pt.equip_id_user_set = True  # explicit re-link — kept as typed on Save
                changed = True

        if changed:
            pt.is_modified = True
            self._is_loading_table = True
            # Update display name cell in table
            dis_cell = self._points_table.item(row, 6)
            if dis_cell:
                dis_cell.setText(pt.dis)
            # Style modified row text to cyan
            for c in range(13):
                it = self._points_table.item(row, c)
                if it:
                    it.setForeground(QColor("#89dceb"))
            self._is_loading_table = False
            self._refresh_stats()

    @Slot(int, int)
    def _on_equip_cell_changed(self, row: int, col: int) -> None:
        if self._is_loading_table:
            return

        c0_item = self._equips_table.item(row, 0)
        eq = c0_item.data(Qt.ItemDataRole.UserRole) if c0_item else None
        if not isinstance(eq, EquipRecord):
            if row < len(self._equips):
                eq = self._equips[row]
            else:
                return

        item = self._equips_table.item(row, col)
        if not item:
            return
        new_val = item.text().strip()

        if col == 3:  # ID changed (manual edit or fill-handle series)
            old_id = eq.id_val
            if old_id != new_val and new_val:
                eq.id_val = new_val
                eq.is_modified = True
                # Automatically propagate to every point/equip that
                # references this equipment by its (now stale) old id!
                self._propagate_single_equip_id_change(eq, old_id, new_val)
                self._refresh_stats()
        elif col == 4:  # Equipment Name changed
            old_name = eq.equip_name
            if old_name != new_val and new_val:
                eq.equip_name = new_val
                eq.is_modified = True
                # Automatically propagate to all points of this equipment!
                self._propagate_single_equip_rename(eq, old_name, new_val)
                self._refresh_stats()
        elif col == 5:  # Asset Type changed
            if eq.asset_type != new_val:
                eq.asset_type = new_val
                eq.is_modified = True
                self._refresh_stats()

    # ─────────────────────────────────────────────────────────────────────────
    # Global Propagation & Renaming
    # ─────────────────────────────────────────────────────────────────────────

    _CODE_PREFIX_RE = re.compile(r"^(.+?)_\d+$")

    @classmethod
    def _code_prefix(cls, dis: str) -> str:
        """Strip a trailing '_<number>' to get the equipment's code portion (e.g. 'VAV_01' -> 'VAV')."""
        m = cls._CODE_PREFIX_RE.match(dis or "")
        return m.group(1) if m else (dis or "")

    def _propagate_single_equip_rename(self, eq: EquipRecord, old_name: str, new_name: str) -> int:
        """
        Propagate an equipment rename to all points and recalculate their
        dis. Points are matched by the stable equipId (eq.id_val) whenever
        a point has one — falling back to matching by the OLD name only for
        points with no equipId link, so a point already linked by id is
        never missed due to stale/mismatched name text.
        """
        count = 0
        eq_id_norm = TagBuilder.normalize_id(eq.id_val)
        self._is_loading_table = True

        def _matches(pt: PointRecord) -> bool:
            pt_eid = TagBuilder.normalize_id(pt.equip_id)
            if pt_eid and eq_id_norm:
                return pt_eid == eq_id_norm
            return pt.equip_name.lower() == old_name.lower()

        for row_i in range(self._points_table.rowCount()):
            c0_item = self._points_table.item(row_i, 0)
            pt = c0_item.data(Qt.ItemDataRole.UserRole) if c0_item else (self._points[row_i] if row_i < len(self._points) else None)
            if pt and _matches(pt):
                pt.equip_name = new_name
                pt.dis = pt.recalculate_dis(self._device_prefix)
                pt.is_modified = True
                count += 1
                # Update cells in table
                eq_cell = self._points_table.item(row_i, 4)
                if eq_cell:
                    eq_cell.setText(new_name)
                dis_cell = self._points_table.item(row_i, 6)
                if dis_cell:
                    dis_cell.setText(pt.dis)
                for c in range(13):
                    it = self._points_table.item(row_i, c)
                    if it:
                        it.setForeground(QColor("#89dceb"))

        # Also update any points that might be filtered out
        for pt in self._points:
            if _matches(pt) and pt.equip_name != new_name:
                pt.equip_name = new_name
                pt.dis = pt.recalculate_dis(self._device_prefix)
                pt.is_modified = True

        self._is_loading_table = False

        extra_notes: List[str] = []

        # ── Flag a possible re-categorization (new name implies a
        #    different equipment code than before) — never blocks the
        #    rename, just surfaces it for manual review ─────────────────────
        old_prefix = TagBuilder._normalize_for_match(self._code_prefix(old_name))
        new_prefix = TagBuilder._normalize_for_match(self._code_prefix(new_name))
        if old_prefix and new_prefix and old_prefix != new_prefix:
            note = f"renamed '{old_name}' \u2192 '{new_name}' — equipment code changed; verify fullTagSet still matches the new type"
            eq.corrections = TagBuilder.append_note(eq.corrections, note)
            eq.is_modified = True
            extra_notes.append("possible re-categorization — see ReviewNotes")
            # Reflect the new note immediately in the equips table row
            for row_i2 in range(self._equips_table.rowCount()):
                item0 = self._equips_table.item(row_i2, 0)
                if item0 and item0.data(Qt.ItemDataRole.UserRole) is eq:
                    corr_item = self._equips_table.item(row_i2, 8)
                    if corr_item:
                        corr_item.setText(eq.corrections)
                    for col_idx in range(9):
                        it = self._equips_table.item(row_i2, col_idx)
                        if it:
                            it.setForeground(QColor("#89dceb"))
                    break

        # ── Flag (never rewrite) a linked spaceList row whose own number
        #    no longer matches the equipment's new name ─────────────────────
        space_note = self._flag_space_list_mismatch(eq, new_name)
        if space_note:
            extra_notes.append(space_note)

        msg = f"Propagated rename '{old_name}' → '{new_name}' to {count} point(s)."
        if extra_notes:
            msg += "  ⚠ " + "; ".join(extra_notes)
        self.status_message.emit(msg)
        return count

    def _propagate_single_equip_id_change(self, eq: EquipRecord, old_id: str, new_id: str) -> int:
        """
        Propagate an equipment ID change (manual edit or fill-handle
        series) to everything that references it by that stable id:
          • Every point's ``equipId`` is updated to the new id.
          • Every OTHER equipment's ``fullTagSet`` relationship ref tags
            (e.g. 'chilledWaterPlantRef:@<old_id>') are rewritten to point
            at the new id — unlike a free-text rename, the id IS the
            reference, so this is a safe mechanical substitution, not a
            guess; a note is still added for traceability.
        """
        # Points belong to this equipment by the equipId they had when the
        # workbook was loaded — never by their CURRENT equipId, which another
        # renumber may already have moved onto this value (renumbering
        # bottom-up, 6->5 then 5->4, used to pull both equipment's points to 4).
        orig_norm = TagBuilder.normalize_id(eq.orig_id)
        if not orig_norm or not TagBuilder.normalize_id(new_id):
            return 0

        def _belongs(pt: PointRecord) -> bool:
            return (
                not pt.equip_id_user_set
                and TagBuilder.normalize_id(pt.orig_equip_id) == orig_norm
            )

        count = 0
        self._is_loading_table = True
        for row_i in range(self._points_table.rowCount()):
            c0_item = self._points_table.item(row_i, 0)
            pt = c0_item.data(Qt.ItemDataRole.UserRole) if c0_item else (self._points[row_i] if row_i < len(self._points) else None)
            if pt and _belongs(pt) and pt.equip_id != new_id:
                pt.equip_id = new_id
                pt.is_modified = True
                count += 1
                eqid_cell = self._points_table.item(row_i, 11)
                if eqid_cell:
                    eqid_cell.setText(new_id)
                for c in range(13):
                    it = self._points_table.item(row_i, c)
                    if it:
                        it.setForeground(QColor("#89dceb"))
        for pt in self._points:
            if _belongs(pt) and pt.equip_id != new_id:
                pt.equip_id = new_id
                pt.is_modified = True
        self._is_loading_table = False

        # Ref tags (other equipment) and unmappedPointsList 'mapped_equipment_id'
        # are remapped once, on Save, from the original ids of ALL equipment —
        # see _apply_equip_id_changes.
        referencing = sum(
            1 for other in self._equips
            if other is not eq and other.action_state != "deleted" and orig_norm in equip_ref_ids(other.full_tag_set)
        )
        msg = f"Propagated id change '{old_id}' → '{new_id}' to {count} point(s)."
        if referencing:
            msg += f" {referencing} equipment Ref tag(s) pointing at it will be updated on Save."
        self.status_message.emit(msg)
        return count

    def _flag_space_list_mismatch(self, eq: EquipRecord, new_name: str) -> str:
        """
        If this equipment's fullTagSet links to a spaceList row (via
        ``spaceRef:<id>``) whose free-text ``dis`` no longer contains the
        equipment's own sequence number, highlight that row's dis cell and
        append a ValidationNotes note — never rewritten automatically,
        since spaceList names are unstructured room/zone text. Returns a
        short status string when a mismatch was flagged, else ''.
        """
        if not self._wb:
            return ""
        m = re.search(r"spaceRef:@?(\d+)", eq.full_tag_set or "")
        if not m:
            return ""
        space_id = m.group(1)

        space_sheet = next((sn for sn in self._wb.sheetnames if sn.lower() == "spacelist"), None)
        if not space_sheet:
            return ""
        ws = self._wb[space_sheet]
        rows = list(ws.iter_rows(min_row=1, max_row=1))
        if not rows:
            return ""
        headers = [c.value for c in rows[0]]
        h_map = {str(h).lower(): j + 1 for j, h in enumerate(headers) if h is not None}
        id_col = h_map.get("id")
        dis_col = h_map.get("dis")
        if not id_col or not dis_col:
            return ""
        notes_col = h_map.get("validationnotes")
        if not notes_col:
            notes_col = len(headers) + 1
            ws.cell(row=1, column=notes_col, value="ValidationNotes")

        equip_digits = TagBuilder.digit_sequence(new_name)
        if not equip_digits:
            return ""

        for r in range(2, ws.max_row + 1):
            row_id = TagBuilder.normalize_id(ws.cell(row=r, column=id_col).value)
            if row_id != space_id:
                continue
            space_dis = TagBuilder.safe_str(ws.cell(row=r, column=dis_col).value)
            if equip_digits in TagBuilder.digit_sequence(space_dis):
                return ""  # still consistent
            note = (
                f"possible stale space name — equipment '{new_name}' (spaceRef:{space_id}) "
                "number not found in this space's dis; verify manually"
            )
            existing = TagBuilder.safe_str(ws.cell(row=r, column=notes_col).value)
            ws.cell(row=r, column=notes_col, value=TagBuilder.append_note(existing, note))
            highlight_cell(ws, r, dis_col, VERIFY_FILL)
            return f"spaceList '{space_dis}' flagged for review"
        return ""

    @Slot()
    def _propagate_all_equip_renames(self) -> None:
        """Ensure all equipment names match across equips and points."""
        total = 0
        for eq in self._equips:
            if eq.is_modified:
                total += self._propagate_single_equip_rename(eq, eq.raw_row.get("dis", eq.equip_name), eq.equip_name)
        QMessageBox.information(
            self, "Propagation Complete",
            f"Successfully propagated equipment names across all points.\nUpdated points: {total}"
        )

    # ─────────────────────────────────────────────────────────────────────────
    # Equipment Deletion (with cross-sheet impact review)
    # ─────────────────────────────────────────────────────────────────────────

    @Slot(object)
    def _show_equip_context_menu(self, pos) -> None:
        row = self._equips_table.rowAt(pos.y())
        if row < 0 or row >= self._equips_table.rowCount():
            return
        c0_item = self._equips_table.item(row, 0)
        eq = c0_item.data(Qt.ItemDataRole.UserRole) if c0_item else (self._equips[row] if row < len(self._equips) else None)
        if not isinstance(eq, EquipRecord):
            return

        menu = QMenu(self)
        act_delete = menu.addAction(f"🗑️ Delete Equipment '{eq.equip_name}'…")
        menu.addSeparator()
        act_skip = menu.addAction("⏭️ Mark as Skipped")
        act_restore = menu.addAction("↩️ Restore to Active")

        action = menu.exec(self._equips_table.viewport().mapToGlobal(pos))
        if not action:
            return

        if action == act_delete:
            self._on_delete_equipment(eq)
        elif action == act_skip:
            eq.action_state = "skipped"
            eq.is_modified = True
            self._populate_equips_table()
            self._filter_equips_table()
            self._refresh_stats()
        elif action == act_restore:
            eq.action_state = "active"
            eq.is_modified = True
            self._populate_equips_table()
            self._filter_equips_table()
            self._refresh_stats()

    def _on_delete_equipment(self, eq: EquipRecord) -> None:
        """
        Deletes an equipment row, surfacing every cross-sheet impact first:
          • Points linked via equipId — offered for cascade deletion, or
            (if kept) flagged as orphaned for manual review.
          • Other equipment whose fullTagSet references this equipment's id
            via a relationship tag (e.g. 'chilledWaterPlantRef:@12') — the
            tag itself is never auto-removed/rewritten, only flagged.
        Nothing is written to the workbook until Save is clicked.
        """
        eq_id_norm = TagBuilder.normalize_id(eq.id_val)
        linked_points = [
            pt for pt in self._points
            if eq_id_norm and pt.action_state != "deleted"
            and TagBuilder.normalize_id(pt.equip_id) == eq_id_norm
        ]
        referencing_equips = [
            other for other in self._equips
            if other is not eq and other.action_state != "deleted"
            # Ref tags keep ORIGINAL ids until Save ('xRef:12' and 'xRef:@12')
            and TagBuilder.normalize_id(eq.orig_id) in equip_ref_ids(other.full_tag_set)
        ]

        box = QMessageBox(self)
        box.setWindowTitle("Delete Equipment")
        box.setIcon(QMessageBox.Icon.Warning)
        text = f"Delete equipment '{eq.equip_name}' (id {eq.id_val})?\n\n"
        text += f"• {len(linked_points)} point(s) are linked to this equipment.\n"
        if referencing_equips:
            names = ", ".join(o.equip_name for o in referencing_equips[:5])
            more = f" (+{len(referencing_equips) - 5} more)" if len(referencing_equips) > 5 else ""
            text += (
                f"• {len(referencing_equips)} other equipment reference it via a tag: {names}{more}\n"
                "  (their tags will be flagged for review, never auto-removed)\n"
            )
        text += "\nThis only takes effect in the workbook once you click Save."
        box.setText(text)

        btn_cancel = box.addButton("Cancel", QMessageBox.ButtonRole.RejectRole)
        btn_equip_only = box.addButton("Delete Equipment Only", QMessageBox.ButtonRole.ActionRole)
        btn_with_points = box.addButton(
            f"Delete Equipment + {len(linked_points)} Point(s)", QMessageBox.ButtonRole.DestructiveRole
        )
        box.setDefaultButton(btn_cancel)
        box.exec()
        clicked = box.clickedButton()
        if clicked is None or clicked is btn_cancel:
            return

        eq.action_state = "deleted"
        eq.is_modified = True

        if clicked is btn_with_points:
            for pt in linked_points:
                pt.action_state = "deleted"
                pt.is_modified = True
        else:
            # Equipment-only delete — flag the now-orphaned points instead
            # of silently leaving a dangling equipId reference behind.
            for pt in linked_points:
                pt.corrected = TagBuilder.append_note(
                    pt.corrected,
                    f"equipment '{eq.equip_name}' (id {eq.id_val}) was deleted — orphaned, needs manual re-link",
                )
                pt.status = "review"
                pt.is_modified = True

        for other in referencing_equips:
            other.corrections = TagBuilder.append_note(
                other.corrections,
                f"referenced equipment '{eq.equip_name}' (id {eq.id_val}) was deleted — verify/update this tag",
            )
            other.is_modified = True

        self._populate_points_table()
        self._filter_points_table()
        self._populate_equips_table()
        self._filter_equips_table()
        self._refresh_stats()

        msg = f"Deleted equipment '{eq.equip_name}'."
        if clicked is btn_with_points:
            msg += f" Also deleted {len(linked_points)} linked point(s)."
        elif linked_points:
            msg += f" {len(linked_points)} linked point(s) flagged as orphaned for review."
        if referencing_equips:
            msg += f" {len(referencing_equips)} referencing equipment flagged for review."
        self.status_message.emit(msg)

    # ─────────────────────────────────────────────────────────────────────────
    # Sorting (Points & Equipment)
    # ─────────────────────────────────────────────────────────────────────────

    @Slot(str)
    def _on_point_sort_combo_changed(self, text: str) -> None:
        sort_map = {
            "Default (Sheet Order)": ("default", True),
            "Equip Name (A → Z)": ("equip", True),
            "Equip Name (Z → A)": ("equip", False),
            "Point Name (A → Z)": ("point_name", True),
            "Point Name (Z → A)": ("point_name", False),
            "Status (Review First)": ("status", True),
            "Sheet (A → Z)": ("sheet", True),
            "Display Name (dis) (A → Z)": ("dis", True),
            "Display Name (dis) (Z → A)": ("dis", False),
            "ObjectType (A → Z)": ("otype", True),
            "Unit (A → Z)": ("unit", True),
            "Action (Active First)": ("action", True),
        }
        if text in sort_map:
            key, asc = sort_map[text]
            self._sort_points(key, asc)

    @Slot(int)
    def _on_points_header_clicked(self, logical_index: int) -> None:
        col_to_key = {
            1: "status",
            2: "action",
            3: "sheet",
            4: "equip",
            5: "point_name",
            6: "dis",
            7: "otype",
            8: "unit",
            9: "kind",
            10: "writable",
            11: "equip_id",
            12: "notes",
        }
        if logical_index not in col_to_key:
            return

        if self._points_sort_col == logical_index:
            self._points_sort_asc = not self._points_sort_asc
        else:
            self._points_sort_col = logical_index
            self._points_sort_asc = True

        key = col_to_key[logical_index]
        self._sort_points(key, self._points_sort_asc)
        self._points_table.horizontalHeader().setSortIndicator(
            logical_index,
            Qt.SortOrder.AscendingOrder if self._points_sort_asc else Qt.SortOrder.DescendingOrder
        )

    def _sort_points(self, sort_key: str, ascending: bool = True) -> None:
        status_rank = {"review": 0, "duplicate": 1, "unrescued": 2, "deletable": 3, "rescued": 4, "normal": 5}
        action_rank = {"active": 0, "skipped": 1, "deleted": 2}

        if sort_key == "default":
            self._points.sort(key=lambda p: (p.sheet_name, p.row_idx), reverse=not ascending)
        elif sort_key == "equip":
            self._points.sort(key=lambda p: (p.equip_name.lower(), p.point_name.lower()), reverse=not ascending)
        elif sort_key == "point_name":
            self._points.sort(key=lambda p: (p.point_name.lower(), p.equip_name.lower()), reverse=not ascending)
        elif sort_key == "status":
            self._points.sort(key=lambda p: (status_rank.get(p.status, 9), p.equip_name.lower(), p.point_name.lower()), reverse=not ascending)
        elif sort_key == "sheet":
            self._points.sort(key=lambda p: (p.sheet_name.lower(), p.equip_name.lower()), reverse=not ascending)
        elif sort_key == "dis":
            self._points.sort(key=lambda p: (p.dis.lower(), p.equip_name.lower()), reverse=not ascending)
        elif sort_key == "otype":
            self._points.sort(key=lambda p: (p.object_type.lower(), p.point_name.lower()), reverse=not ascending)
        elif sort_key == "unit":
            self._points.sort(key=lambda p: (p.unit.lower(), p.point_name.lower()), reverse=not ascending)
        elif sort_key == "kind":
            self._points.sort(key=lambda p: (p.kind.lower(), p.point_name.lower()), reverse=not ascending)
        elif sort_key == "writable":
            self._points.sort(key=lambda p: (str(p.writable).lower(), p.point_name.lower()), reverse=not ascending)
        elif sort_key == "equip_id":
            self._points.sort(key=lambda p: (p.equip_id.lower(), p.point_name.lower()), reverse=not ascending)
        elif sort_key == "action":
            self._points.sort(key=lambda p: (action_rank.get(p.action_state, 9), p.equip_name.lower()), reverse=not ascending)
        elif sort_key == "notes":
            self._points.sort(key=lambda p: (p.corrected.lower(), p.point_name.lower()), reverse=not ascending)

        self._populate_points_table()
        self._filter_points_table()

    @Slot(str)
    def _on_equip_sort_combo_changed(self, text: str) -> None:
        sort_map = {
            "Default (Sheet Order)": ("default", True),
            "Equipment Name (A → Z)": ("equip_name", True),
            "Equipment Name (Z → A)": ("equip_name", False),
            "Asset Type (A → Z)": ("asset_type", True),
            "Points Count (High → Low)": ("point_count", False),
            "Points Count (Low → High)": ("point_count", True),
            "Status (Review First)": ("status", True),
            "Sheet (A → Z)": ("sheet", True),
        }
        if text in sort_map:
            key, asc = sort_map[text]
            self._sort_equips(key, asc)

    @Slot(int)
    def _on_equips_header_clicked(self, logical_index: int) -> None:
        col_to_key = {
            0: "status",
            1: "action",
            2: "sheet",
            3: "id",
            4: "equip_name",
            5: "asset_type",
            6: "controller_id",
            7: "point_count",
            8: "corrections",
        }
        if logical_index not in col_to_key:
            return

        if self._equips_sort_col == logical_index:
            self._equips_sort_asc = not self._equips_sort_asc
        else:
            self._equips_sort_col = logical_index
            self._equips_sort_asc = True

        key = col_to_key[logical_index]
        self._sort_equips(key, self._equips_sort_asc)
        self._equips_table.horizontalHeader().setSortIndicator(
            logical_index,
            Qt.SortOrder.AscendingOrder if self._equips_sort_asc else Qt.SortOrder.DescendingOrder
        )

    def _sort_equips(self, sort_key: str, ascending: bool = True) -> None:
        status_rank = {"review": 0, "rescued": 1, "normal": 2}
        action_rank = {"active": 0, "skipped": 1, "deleted": 2}

        if sort_key == "default":
            self._equips.sort(key=lambda e: (e.sheet_name, e.row_idx), reverse=not ascending)
        elif sort_key == "equip_name":
            self._equips.sort(key=lambda e: e.equip_name.lower(), reverse=not ascending)
        elif sort_key == "asset_type":
            self._equips.sort(key=lambda e: e.asset_type.lower(), reverse=not ascending)
        elif sort_key == "point_count":
            self._equips.sort(key=lambda e: e.point_count, reverse=not ascending)
        elif sort_key == "status":
            self._equips.sort(key=lambda e: (status_rank.get(e.status, 9), e.equip_name.lower()), reverse=not ascending)
        elif sort_key == "action":
            self._equips.sort(key=lambda e: (action_rank.get(e.action_state, 9), e.equip_name.lower()), reverse=not ascending)
        elif sort_key == "sheet":
            self._equips.sort(key=lambda e: (e.sheet_name.lower(), e.equip_name.lower()), reverse=not ascending)
        elif sort_key == "id":
            self._equips.sort(key=lambda e: _numeric_sort_key(e.id_val), reverse=not ascending)
        elif sort_key == "controller_id":
            self._equips.sort(key=lambda e: e.controller_id.lower(), reverse=not ascending)
        elif sort_key == "corrections":
            self._equips.sort(key=lambda e: e.corrections.lower(), reverse=not ascending)

        self._populate_equips_table()
        self._filter_equips_table()

    # ─────────────────────────────────────────────────────────────────────────
    # Context Menu & Cross-Equipment Deletion
    # ─────────────────────────────────────────────────────────────────────────

    @Slot(object)
    def _show_point_context_menu(self, pos) -> None:
        row = self._points_table.rowAt(pos.y())
        if row < 0 or row >= self._points_table.rowCount():
            return

        c0_item = self._points_table.item(row, 0)
        pt = c0_item.data(Qt.ItemDataRole.UserRole) if c0_item else (self._points[row] if row < len(self._points) else None)
        if not pt:
            return

        menu = QMenu(self)

        act_del_cross = menu.addAction(f"🗑️ Delete '{pt.point_name}' across other equipment…")
        act_del_all = menu.addAction(f"🗑️ Delete '{pt.point_name}' across ALL equipment…")
        menu.addSeparator()

        act_mark_del = menu.addAction("🗑️ Mark Selected as Deleted")
        act_mark_skip = menu.addAction("⏭️ Mark Selected as Skipped")
        act_restore = menu.addAction("↩️ Restore Selected to Active")
        menu.addSeparator()

        act_filter_eq = menu.addAction(f"🔍 Filter by Equipment '{pt.equip_name}'")
        act_filter_pt = menu.addAction(f"🔍 Filter by Point Name '{pt.point_name}'")

        action = menu.exec(self._points_table.viewport().mapToGlobal(pos))
        if not action:
            return

        if action == act_del_cross:
            self._on_delete_same_point_across_equips(point_name=pt.point_name, current_equip=pt.equip_name)
        elif action == act_del_all:
            self._on_delete_same_point_across_equips(point_name=pt.point_name, current_equip=pt.equip_name)
        elif action == act_mark_del:
            self._set_selected_points_action("deleted")
        elif action == act_mark_skip:
            self._set_selected_points_action("skipped")
        elif action == act_restore:
            self._set_selected_points_action("active")
        elif action == act_filter_eq:
            self._point_equip_combo.setCurrentText(pt.equip_name)
        elif action == act_filter_pt:
            self._point_search.setText(pt.point_name)

    @Slot()
    def _on_delete_same_point_across_equips(
        self,
        point_name: Optional[str] = None,
        current_equip: Optional[str] = None,
    ) -> None:
        """
        Find all points with the same point name across different equipment and
        prompt the user with a confirmation dialog before deleting them.
        """
        target_pt: Optional[PointRecord] = None

        if not point_name:
            cur_row = self._points_table.currentRow()
            if 0 <= cur_row < self._points_table.rowCount():
                c0 = self._points_table.item(cur_row, 0)
                target_pt = c0.data(Qt.ItemDataRole.UserRole) if c0 else (self._points[cur_row] if cur_row < len(self._points) else None)
            else:
                sel_pts = self._get_selected_points()
                if sel_pts:
                    target_pt = sel_pts[0]

            if not target_pt:
                QMessageBox.information(
                    self, "Select a Point",
                    "Please click on a point in the table to select it first, then click 'Delete Same Point in Other Equips'."
                )
                return

            point_name = target_pt.point_name
            current_equip = target_pt.equip_name
        else:
            for p in self._points:
                if p.point_name.lower() == point_name.lower():
                    if not current_equip or p.equip_name.lower() == current_equip.lower():
                        target_pt = p
                        break
            if not current_equip and target_pt:
                current_equip = target_pt.equip_name

        pname_clean = point_name.strip()
        if not pname_clean:
            QMessageBox.warning(self, "Invalid Point Name", "The selected point does not have a valid point name.")
            return

        matching = [
            p for p in self._points
            if p.point_name.strip().lower() == pname_clean.lower() and p.action_state != "deleted"
        ]

        if not matching:
            QMessageBox.information(
                self, "No Active Matches",
                f"No active points found matching '{pname_clean}'."
            )
            return

        other_pts = [p for p in matching if p.equip_name.lower() != (current_equip or "").lower()]

        if not other_pts:
            reply = QMessageBox.question(
                self, "No Other Equipment Matches",
                f"Point '{pname_clean}' is only present on equipment '{current_equip}'.\n"
                "No occurrences were found on any other equipment.\n\n"
                f"Would you like to mark this point on '{current_equip}' as Deleted?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.Yes and target_pt:
                target_pt.action_state = "deleted"
                target_pt.is_modified = True
                self._populate_points_table()
                self._filter_points_table()
                self._refresh_stats()
                self.status_message.emit(f"Marked '{pname_clean}' on '{current_equip}' as Deleted.")
            return

        # Show confirmation dialog
        dlg = DeleteMatchingPointsDialog(pname_clean, current_equip or "", matching, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        delete_all = dlg.should_delete_all()
        to_delete = matching if delete_all else other_pts

        for pt in to_delete:
            pt.action_state = "deleted"
            pt.is_modified = True

        self._populate_points_table()
        self._filter_points_table()
        self._refresh_stats()

        affected_equips = sorted(list(set(p.equip_name for p in to_delete)))
        equip_summary = ", ".join(affected_equips[:8])
        if len(affected_equips) > 8:
            equip_summary += f" ...and {len(affected_equips) - 8} more"

        msg = (
            f"Successfully marked {len(to_delete)} point(s) named '{pname_clean}' as Deleted across "
            f"{len(affected_equips)} equipment:\n\n{equip_summary}"
        )
        QMessageBox.information(self, "Points Deleted", msg)
        self.status_message.emit(f"Deleted {len(to_delete)} matching point(s) for '{pname_clean}'.")

    # ─────────────────────────────────────────────────────────────────────────
    # Bulk Selection & Actions (Skip, Delete, Restore)
    # ─────────────────────────────────────────────────────────────────────────

    def _set_all_points_selected(self, checked: bool) -> None:
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for row_i in range(self._points_table.rowCount()):
            if not self._points_table.isRowHidden(row_i):
                item = self._points_table.item(row_i, 0)
                if item:
                    item.setCheckState(state)
                    pt = item.data(Qt.ItemDataRole.UserRole)
                    if isinstance(pt, PointRecord):
                        pt.is_selected = checked
                    elif row_i < len(self._points):
                        self._points[row_i].is_selected = checked

    def _get_selected_points(self) -> List[PointRecord]:
        selected: List[PointRecord] = []
        for row_i in range(self._points_table.rowCount()):
            if not self._points_table.isRowHidden(row_i):
                item = self._points_table.item(row_i, 0)
                if item and item.checkState() == Qt.CheckState.Checked:
                    pt = item.data(Qt.ItemDataRole.UserRole)
                    if isinstance(pt, PointRecord) and pt not in selected:
                        selected.append(pt)
                    elif row_i < len(self._points) and self._points[row_i] not in selected:
                        selected.append(self._points[row_i])
        if not selected:
            for item in self._points_table.selectedItems():
                row_i = item.row()
                if not self._points_table.isRowHidden(row_i):
                    c0_item = self._points_table.item(row_i, 0)
                    pt = c0_item.data(Qt.ItemDataRole.UserRole) if c0_item else None
                    if isinstance(pt, PointRecord) and pt not in selected:
                        selected.append(pt)
                    elif row_i < len(self._points) and self._points[row_i] not in selected:
                        selected.append(self._points[row_i])
        return selected

    def _get_selected_or_visible_point_indices(self) -> List[int]:
        selected = []
        for row_i in range(self._points_table.rowCount()):
            if not self._points_table.isRowHidden(row_i):
                item = self._points_table.item(row_i, 0)
                if item and item.checkState() == Qt.CheckState.Checked:
                    selected.append(row_i)
        if not selected:
            for item in self._points_table.selectedItems():
                if item.row() not in selected and not self._points_table.isRowHidden(item.row()):
                    selected.append(item.row())
        return selected

    def _set_selected_points_action(self, action_state: str) -> None:
        selected_pts = self._get_selected_points()
        if not selected_pts:
            QMessageBox.information(self, "No Points Selected", "Please select or check points first.")
            return

        self._is_loading_table = True
        for pt in selected_pts:
            pt.action_state = action_state
            pt.is_modified = True

        for row_i in range(self._points_table.rowCount()):
            c0_item = self._points_table.item(row_i, 0)
            pt = c0_item.data(Qt.ItemDataRole.UserRole) if c0_item else (self._points[row_i] if row_i < len(self._points) else None)
            if pt in selected_pts:
                act_cell = self._points_table.item(row_i, 2)
                if act_cell:
                    act_cell.setText(action_state.upper())
                for c in range(13):
                    it = self._points_table.item(row_i, c)
                    if it:
                        f = it.font()
                        f.setStrikeOut(action_state == "deleted")
                        f.setItalic(action_state == "skipped")
                        it.setFont(f)
                        it.setForeground(QColor("#7f849c") if action_state != "active" else QColor("#89dceb"))

        self._is_loading_table = False
        self._refresh_stats()
        self.status_message.emit(f"Set {len(selected_pts)} point(s) to '{action_state}'.")

    @Slot()
    def _delete_all_deletable_candidates(self) -> None:
        count = 0
        self._is_loading_table = True
        for pt in self._points:
            if pt.status == "deletable":
                pt.action_state = "deleted"
                pt.is_modified = True
                count += 1

        for row_i in range(self._points_table.rowCount()):
            c0_item = self._points_table.item(row_i, 0)
            pt = c0_item.data(Qt.ItemDataRole.UserRole) if c0_item else (self._points[row_i] if row_i < len(self._points) else None)
            if pt and pt.status == "deletable":
                act_cell = self._points_table.item(row_i, 2)
                if act_cell:
                    act_cell.setText("DELETED")
                for c in range(13):
                    it = self._points_table.item(row_i, c)
                    if it:
                        f = it.font()
                        f.setStrikeOut(True)
                        it.setFont(f)
                        it.setForeground(QColor("#7f849c"))

        self._is_loading_table = False
        self._refresh_stats()
        QMessageBox.information(self, "Deleted Placeholder Points", f"Marked {count} deletable candidate points as Deleted.")

    # ─────────────────────────────────────────────────────────────────────────
    # Global Find & Replace & Batch Edit
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _on_find_replace_dialog(self) -> None:
        dlg = FindReplaceDialog(self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        params = dlg.get_params()
        find_str = params["find"]
        rep_str = params["replace"]
        if not find_str:
            return

        target_field = params["target_field"]
        scope = params["scope"]
        match_case = params["match_case"]
        whole_word = params["whole_word"]

        flags = 0 if match_case else re.IGNORECASE
        pattern = re.escape(find_str)
        if whole_word:
            pattern = rf"\b{pattern}\b"

        point_count = 0
        equip_count = 0

        selected_pts = set(self._get_selected_points())

        for pt in self._points:
            if scope == "Selected Rows Only" and pt not in selected_pts:
                continue

            mod = False
            if target_field in ("Point Name / PrimaryKey", "Full Display Name (dis)"):
                new_pkey, n = re.subn(pattern, rep_str, pt.point_name, flags=flags)
                if n > 0:
                    pt.point_name = new_pkey
                    pt.dis = pt.recalculate_dis(self._device_prefix)
                    mod = True
            if target_field in ("Equipment Name", "Full Display Name (dis)"):
                new_eq, n = re.subn(pattern, rep_str, pt.equip_name, flags=flags)
                if n > 0:
                    pt.equip_name = new_eq
                    pt.dis = pt.recalculate_dis(self._device_prefix)
                    mod = True
            if target_field == "Unit":
                new_u, n = re.subn(pattern, rep_str, pt.unit, flags=flags)
                if n > 0:
                    pt.unit = new_u
                    pt.dis = pt.recalculate_dis(self._device_prefix)
                    mod = True
            if target_field == "Object Type":
                new_o, n = re.subn(pattern, rep_str, pt.object_type, flags=flags)
                if n > 0:
                    pt.object_type = new_o.upper()
                    pt.dis = pt.recalculate_dis(self._device_prefix)
                    mod = True

            if mod:
                pt.is_modified = True
                point_count += 1

        # Also replace in Equips if Equipment Name was targeted
        if target_field in ("Equipment Name", "Full Display Name (dis)"):
            for eq in self._equips:
                new_eq, n = re.subn(pattern, rep_str, eq.equip_name, flags=flags)
                if n > 0:
                    eq.equip_name = new_eq
                    eq.is_modified = True
                    equip_count += 1

        self._populate_tables()
        self._filter_points_table()
        self._filter_equips_table()
        self._refresh_stats()

        QMessageBox.information(
            self, "Find & Replace Complete",
            f"Replacement completed.\n• Modified Points: {point_count}\n• Modified Equipment: {equip_count}"
        )

    @Slot()
    def _on_batch_edit_dialog(self) -> None:
        dlg = BatchEditDialog(self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        params = dlg.get_params()
        selected_pts = self._get_selected_points()
        if not selected_pts:
            QMessageBox.information(self, "No Points Selected", "Please select points to batch edit.")
            return

        count = 0
        for pt in selected_pts:
            mod = False

            if params["object_type"] != "(Don't Change)":
                pt.object_type = params["object_type"]
                mod = True
            if params["unit"]:
                pt.unit = params["unit"]
                mod = True
            if params["prefix"]:
                pt.point_name = f"{params['prefix']}_{pt.point_name}"
                mod = True
            if params["suffix"]:
                pt.point_name = f"{pt.point_name}_{params['suffix']}"
                mod = True
            if params["equip_name"]:
                pt.equip_name = params["equip_name"]
                mod = True
            if params["action"] != "(Don't Change)":
                act_map = {"Set Active": "active", "Mark Skipped": "skipped", "Mark Deleted": "deleted"}
                pt.action_state = act_map.get(params["action"], pt.action_state)
                mod = True

            if mod:
                pt.dis = pt.recalculate_dis(self._device_prefix)
                pt.is_modified = True
                count += 1

        self._populate_points_table()
        self._filter_points_table()
        self._refresh_stats()
        QMessageBox.information(self, "Batch Edit Applied", f"Successfully updated {count} point(s).")

    # ─────────────────────────────────────────────────────────────────────────
    # Stats Calculation
    # ─────────────────────────────────────────────────────────────────────────

    def _refresh_stats(self) -> None:
        total_p = len(self._points)
        active_p = sum(1 for p in self._points if p.action_state == "active")
        review_p = sum(1 for p in self._points if p.status == "review" and p.action_state == "active")
        mod_p = sum(1 for p in self._points if p.is_modified)
        del_p = sum(1 for p in self._points if p.action_state in ("deleted", "skipped"))

        total_e = len(self._equips)
        active_e = sum(1 for e in self._equips if e.action_state == "active")
        mod_e = sum(1 for e in self._equips if e.is_modified)

        # Update point counts on equips dynamically
        equip_point_counts: Dict[str, int] = {}
        for pt in self._points:
            if pt.action_state not in ("deleted", "skipped") and pt.equip_name:
                equip_point_counts[pt.equip_name.lower()] = equip_point_counts.get(pt.equip_name.lower(), 0) + 1
        for eq in self._equips:
            eq.point_count = equip_point_counts.get(eq.equip_name.lower(), 0)

        self._lbl_stats.setText(
            f"📊 Active Points: {active_p:,} (Total: {total_p:,}) | 🟡 Needs Review: {review_p:,} | "
            f"✏️ Modified: {mod_p + mod_e:,} | 🗑️ Deleted/Skipped: {del_p:,} | "
            f"🏢 Active Equips: {active_e:,}"
        )

    # ─────────────────────────────────────────────────────────────────────────
    # Saving Changes back to Excel Workbook
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _equip_id_mapping(self) -> Tuple[Dict[str, str], Set[str], Dict[str, List[str]]]:
        """
        ``(original id -> final id for kept equipment, original ids of deleted /
        skipped equipment, {final id: [names]} used more than once)``.
        """
        mapping: Dict[str, str] = {}
        deleted: Set[str] = set()
        finals: Dict[str, List[str]] = {}
        for eq in self._equips:
            orig = TagBuilder.normalize_id(eq.orig_id)
            if not orig:
                continue
            if eq.action_state in ("deleted", "skipped"):
                deleted.add(orig)
                continue
            final = TagBuilder.normalize_id(eq.id_val) or orig
            mapping[orig] = final
            finals.setdefault(final, []).append(eq.equip_name)
        return mapping, deleted, {k: v for k, v in finals.items() if len(v) > 1}

    def _apply_equip_id_changes(self, wb: Workbook, mapping: Dict[str, str], deleted: Set[str]) -> str:
        """
        Apply equipment renumbers and deletions to everything that references
        equipment by id, from the ORIGINAL ids (so the order of the edits never
        matters): point equipId (points the user re-linked by hand are left
        as typed), Ref tags of all equipment, and unmappedPointsList
        'mapped_equipment_id'. References to deleted equipment are cleared and
        noted, never left pointing at whichever row now holds that id.
        """
        if not deleted and all(o == n for o, n in mapping.items()):
            return ""
        n_pts = n_pts_cleared = n_refs = n_um = n_um_cleared = 0

        for pt in self._points:
            orig = TagBuilder.normalize_id(pt.orig_equip_id)
            if pt.equip_id_user_set or not orig:
                continue
            if orig in mapping:
                if TagBuilder.normalize_id(pt.equip_id) != mapping[orig]:
                    pt.equip_id = mapping[orig]
                    pt.is_modified = True
                    n_pts += 1
            elif orig in deleted and pt.equip_id:
                pt.equip_id = ""
                pt.corrected = TagBuilder.append_note(
                    pt.corrected, f"equipment id {orig} was deleted — equipId cleared, re-link manually"
                )
                pt.status = "review"
                pt.is_modified = True
                n_pts_cleared += 1

        for eq in self._equips:
            if eq.action_state in ("deleted", "skipped") or not eq.full_tag_set:
                continue
            new_fts, changed, dangling = remap_equip_refs(eq.full_tag_set, mapping, deleted)
            if not changed:
                continue
            eq.full_tag_set = new_fts
            note = "equipment Ref tag ids updated after equipment renumber/delete"
            if dangling:
                note += f"; reference(s) to deleted equipment removed: {', '.join(dangling)} — re-link"
            eq.corrections = TagBuilder.append_note(eq.corrections, note)
            eq.is_modified = True
            n_refs += 1

        um_sheet = next(
            (s for s in wb.sheetnames if s.replace(" ", "").lower() in ("unmappedpointslist", "unmappedpointlist")),
            None,
        )
        if um_sheet:
            ws = wb[um_sheet]
            headers = [str(c.value or "").strip().lower() for c in next(ws.iter_rows(min_row=1, max_row=1))]
            if "mapped_equipment_id" in headers:
                col = headers.index("mapped_equipment_id") + 1
                for r in range(2, ws.max_row + 1):
                    cell = ws.cell(row=r, column=col)
                    orig = TagBuilder.normalize_id(cell.value)
                    if not orig:
                        continue
                    if orig in mapping and mapping[orig] != orig:
                        num_v, _ = to_numeric_value(mapping[orig])
                        cell.value = num_v if num_v is not None and not isinstance(num_v, str) else mapping[orig]
                        n_um += 1
                    elif orig in deleted and orig not in mapping:
                        cell.value = None
                        n_um_cleared += 1

        parts = []
        if n_pts or n_pts_cleared:
            parts.append(f"{n_pts} point equipId(s) updated, {n_pts_cleared} cleared (deleted equipment)")
        if n_refs:
            parts.append(f"Ref tags updated on {n_refs} equipment")
        if n_um or n_um_cleared:
            parts.append(f"unmappedPointsList mapped_equipment_id: {n_um} updated, {n_um_cleared} cleared")
        summary = "Id references: " + "; ".join(parts) + "." if parts else ""
        if summary:
            logger.info(summary)
        return summary

    def save_changes_to_workbook(self) -> bool:
        """
        Safely write all changes, deletions, and standardizations back into
        the target Excel workbook with full style and format preservation.
        """
        if not self._workbook_path or not self._workbook_path.exists():
            QMessageBox.warning(self, "No Workbook", "No valid output workbook path is loaded.")
            return False

        # Equipment ids must stay unique — every reference is resolved by id.
        id_mapping, deleted_ids, dup_ids = self._equip_id_mapping()
        if dup_ids:
            listing = "\n".join(f"• id {i}: {', '.join(names)}" for i, names in list(dup_ids.items())[:10])
            QMessageBox.warning(
                self, "Duplicate Equipment IDs",
                "These ids are used by more than one equipment — fix them before saving:\n\n" + listing,
            )
            return False

        # Confirm
        mod_count = sum(1 for p in self._points if p.is_modified) + sum(1 for e in self._equips if e.is_modified)
        del_count = sum(1 for p in self._points if p.action_state in ("deleted", "skipped")) + sum(1 for e in self._equips if e.action_state in ("deleted", "skipped"))

        reply = QMessageBox.question(
            self, "Confirm Save",
            f"Are you ready to apply changes to:\n{self._workbook_path.name}?\n\n"
            f"• Modified records: {mod_count:,}\n"
            f"• Excluded/Deleted records: {del_count:,}\n\n"
            "A backup (.bak) of the original workbook will be created automatically.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes
        )
        if reply != QMessageBox.StandardButton.Yes:
            return False

        # Create backup
        bak_path = self._workbook_path.with_suffix(self._workbook_path.suffix + ".bak")
        try:
            shutil.copy2(self._workbook_path, bak_path)
        except Exception as e:
            logger.warning(f"Could not create backup file: {e}")

        self.status_message.emit("Writing changes to workbook…")

        try:
            wb = load_workbook(str(self._workbook_path))

            # Equipment renumbers / deletions -> every id reference, at once
            id_summary = self._apply_equip_id_changes(wb, id_mapping, deleted_ids)

            # Group points by sheet
            points_by_sheet: Dict[str, List[PointRecord]] = {}
            for pt in self._points:
                points_by_sheet.setdefault(pt.sheet_name, []).append(pt)

            # Group equips by sheet
            equips_by_sheet: Dict[str, List[EquipRecord]] = {}
            for eq in self._equips:
                equips_by_sheet.setdefault(eq.sheet_name, []).append(eq)

            # ── 1. Write Points Sheets ────────────────────────────────────────
            for sheet_name, pts in points_by_sheet.items():
                if sheet_name not in wb.sheetnames:
                    continue
                ws: Worksheet = wb[sheet_name]
                header_row = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
                h_map = {str(h).lower(): idx + 1 for idx, h in enumerate(header_row) if h is not None}

                dis_col = h_map.get("dis")
                eq_col = h_map.get("equipname") or h_map.get("equipmentname")
                pdis_col = h_map.get("pointdisname") or h_map.get("primarykey") or h_map.get("pointname")
                otype_col = h_map.get("objecttype")
                unit_col = h_map.get("unit")
                kind_col = h_map.get("kind")
                w_col = h_map.get("writable")
                eqid_col = h_map.get("equipid")
                id_col = h_map.get("id")

                # Filter active points (excluding deleted & skipped)
                rows_to_keep: List[PointRecord] = [
                    pt for pt in pts if pt.action_state not in ("deleted", "skipped")
                ]
                rows_to_keep.sort(key=lambda x: x.row_idx)

                is_rescued_sheet = "rescue" in sheet_name.lower() or "discovery" in sheet_name.lower()

                orig_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
                if ws.max_row >= 2:
                    ws.delete_rows(2, ws.max_row - 1)

                for pt in rows_to_keep:
                    row_vals = []
                    for h in orig_headers:
                        h_l = str(h).lower()
                        norm_h = h_l.replace("_", "").replace(" ", "").strip()
                        if h_l == "dis":
                            row_vals.append(pt.dis)
                        elif h_l in ("equipname", "equipmentname"):
                            row_vals.append(pt.equip_name)
                        elif h_l in ("pointdisname", "primarykey", "pointname"):
                            row_vals.append(pt.point_name)
                        elif h_l == "objecttype":
                            row_vals.append(pt.object_type)
                        elif h_l == "unit":
                            row_vals.append(pt.unit)
                        elif h_l == "kind":
                            row_vals.append(pt.kind)
                        elif h_l == "writable":
                            num_v, _ = to_numeric_value(pt.writable)
                            row_vals.append(num_v if num_v is not None and not isinstance(num_v, str) else ("" if num_v is None else pt.writable))
                        elif h_l == "equipid":
                            num_v, _ = to_numeric_value(pt.equip_id)
                            row_vals.append(num_v if num_v is not None and not isinstance(num_v, str) else ("" if num_v is None else pt.equip_id))
                        elif h_l == "id":
                            num_v, _ = to_numeric_value(pt.id_val)
                            row_vals.append(num_v if num_v is not None and not isinstance(num_v, str) else ("" if num_v is None else pt.id_val))
                        elif norm_h in ("overridden", "overriden"):
                            raw_v = pt.raw_row.get(h, "")
                            if raw_v not in (None, ""):
                                row_vals.append(str(raw_v))
                            elif is_rescued_sheet:
                                row_vals.append("FALSE")
                            else:
                                row_vals.append("")
                        elif norm_h == "alreadymapped":
                            raw_v = pt.raw_row.get(h, "")
                            if raw_v not in (None, ""):
                                row_vals.append(str(raw_v))
                            elif is_rescued_sheet:
                                row_vals.append("FALSE")
                            else:
                                row_vals.append("")
                        elif norm_h == "curval":
                            raw_v = pt.raw_row.get(h, "")
                            if raw_v not in (None, ""):
                                row_vals.append(str(raw_v))
                            elif is_rescued_sheet:
                                kind_val = str(pt.kind or pt.raw_row.get("kind", "")).strip().lower()
                                row_vals.append("inactive" if kind_val == "bool" else "0")
                            else:
                                row_vals.append("")
                        elif norm_h in POINT_NUMERIC_COL_KEYS:
                            raw_val = pt.raw_row.get(h, "")
                            num_v, _ = to_numeric_value(raw_val)
                            row_vals.append(num_v if num_v is not None and not isinstance(num_v, str) else ("" if num_v is None else raw_val))
                        else:
                            row_vals.append(pt.raw_row.get(h, ""))
                    ws.append(row_vals)

                # Re-apply styling, formats, highlights
                for i, pt in enumerate(rows_to_keep, start=2):
                    if eqid_col:
                        ws.cell(row=i, column=eqid_col).number_format = '0'
                    if id_col:
                        ws.cell(row=i, column=id_col).number_format = '0'
                    if pt.status == "review" and dis_col:
                        highlight_cell(ws, i, dis_col, VERIFY_FILL)
                    elif pt.status == "duplicate":
                        highlight_row(ws, i, YELLOW_FILL)
                    elif pt.status == "unrescued":
                        highlight_row(ws, i, RED_FILL)
                    elif pt.status == "deletable":
                        highlight_row(ws, i, solid_fill(DELETABLE_FILL_HEX))

                format_sheet_numeric_columns(ws)
                apply_standard_sheet_formatting(ws)

            # ── 2. Write Equipment Sheets ─────────────────────────────────────
            for sheet_name, eqs in equips_by_sheet.items():
                if sheet_name not in wb.sheetnames:
                    continue
                ws = wb[sheet_name]
                header_row = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
                h_map = {str(h).lower(): idx + 1 for idx, h in enumerate(header_row) if h is not None}

                id_col = h_map.get("id")
                dis_col = h_map.get("dis") or h_map.get("equipmentname") or h_map.get("equipname")
                asset_col = h_map.get("assettype") or h_map.get("equipmenttype")
                ctrl_col = h_map.get("controllerid")
                corr_col = h_map.get("reviewnotes")

                eqs_to_keep: List[EquipRecord] = [
                    eq for eq in eqs if eq.action_state not in ("deleted", "skipped")
                ]
                eqs_to_keep.sort(key=lambda x: x.row_idx)

                orig_headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
                if ws.max_row >= 2:
                    ws.delete_rows(2, ws.max_row - 1)

                for eq in eqs_to_keep:
                    row_vals = []
                    for h in orig_headers:
                        h_l = str(h).lower()
                        if h_l in ("dis", "equipmentname", "equipname"):
                            row_vals.append(eq.equip_name)
                        elif h_l in ("assettype", "equipmenttype"):
                            row_vals.append(eq.asset_type)
                        elif h_l == "reviewnotes":
                            row_vals.append(eq.corrections)
                        elif h_l == "fulltagset":
                            row_vals.append(eq.full_tag_set)
                        elif h_l == "controllerid":
                            row_vals.append(eq.controller_id)
                        elif h_l == "id":
                            try:
                                fval = float(eq.id_val)
                                row_vals.append(int(fval) if fval.is_integer() else fval)
                            except (ValueError, TypeError):
                                row_vals.append(eq.id_val)
                        else:
                            row_vals.append(eq.raw_row.get(h, ""))
                    ws.append(row_vals)

                for i, eq in enumerate(eqs_to_keep, start=2):
                    if id_col:
                        ws.cell(row=i, column=id_col).number_format = '0'
                    if eq.status == "rescued":
                        highlight_row(ws, i, ADDED_FILL)
                    elif eq.status == "review" and dis_col:
                        highlight_cell(ws, i, dis_col, VERIFY_FILL)

                apply_standard_sheet_formatting(ws)

            # Haystack QA tag-name clean-up, then save to disk
            sanitize_workbook(wb)
            wb.save(str(self._workbook_path))

            # The workbook now holds the new ids — they are the baseline for
            # any further edits in this session.
            for eq in self._equips:
                eq.orig_id = eq.id_val
            for pt in self._points:
                pt.orig_equip_id = pt.equip_id
                pt.equip_id_user_set = False

            self.status_message.emit(
                f"Saved changes to {self._workbook_path.name}." + (f" {id_summary}" if id_summary else "")
            )
            self.changes_saved.emit(str(self._workbook_path))

            QMessageBox.information(
                self, "Save Successful",
                f"All changes successfully applied and saved to:\n\n{self._workbook_path.name}"
            )
            self.load_workbook(self._workbook_path)
            return True

        except Exception as exc:
            logger.exception("Failed to save review changes to workbook")
            QMessageBox.critical(
                self, "Save Failed",
                f"An error occurred while saving changes to the workbook:\n\n{exc}"
            )
            return False
