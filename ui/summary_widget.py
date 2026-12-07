"""
summary_widget.py — Compact statistics table shown after processing completes.

Displays the key metrics from ProcessingResult in a non-editable QTableWidget.
The widget is hidden until ``populate()`` is called with a valid result object.
"""
from __future__ import annotations

from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QGroupBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from models.processing_result import ProcessingResult


class SummaryWidget(QGroupBox):
    """
    Displays processing statistics after a successful run.
    Initially hidden; call ``populate(result)`` to make it visible.
    """

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__("Processing Summary", parent)
        self._build_ui()
        self.setVisible(False)

    # ─────────────────────────────────────────────────────────────────────────
    # UI construction
    # ─────────────────────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 12, 8, 8)

        self._table = QTableWidget(0, 2)
        self._table.setHorizontalHeaderLabels(["Metric", "Value"])
        self._table.horizontalHeader().setStretchLastSection(True)
        self._table.horizontalHeader().setMinimumSectionSize(160)
        self._table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self._table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self._table.setAlternatingRowColors(True)
        self._table.verticalHeader().setVisible(False)
        self._table.setShowGrid(True)
        self._table.setFixedHeight(260)

        layout.addWidget(self._table)

    # ─────────────────────────────────────────────────────────────────────────
    # Population
    # ─────────────────────────────────────────────────────────────────────────

    def populate(self, result: ProcessingResult) -> None:
        """Fill the table with statistics from *result* and make the widget visible."""
        data    = result.to_summary_dict()
        metrics = data["Metric"]
        values  = data["Value"]

        self._table.clearContents()
        self._table.setRowCount(len(metrics))

        bold_font = QFont("Arial", 9)
        bold_font.setBold(True)

        red_colour   = QColor("#f38ba8")
        green_colour = QColor("#a6e3a1")

        for row_idx, (metric, value) in enumerate(zip(metrics, values)):
            m_item = QTableWidgetItem(str(metric))
            v_item = QTableWidgetItem(str(value))

            m_item.setFlags(m_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            v_item.setFlags(v_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            m_item.setFont(bold_font)

            # Colour-code notable values
            if metric == "Errors Encountered" and int(value or 0) > 0:
                v_item.setForeground(red_colour)
                v_item.setFont(bold_font)
            elif metric in (
                "Points Rescued from unmappedPointList",
                "Equipment Rescued",
                "fullTagSet Corrections Applied",
                "fullTagset Column Corrections Applied",
            ) and int(value or 0) > 0:
                v_item.setForeground(green_colour)

            self._table.setItem(row_idx, 0, m_item)
            self._table.setItem(row_idx, 1, v_item)

        self._table.resizeColumnsToContents()
        self.setVisible(True)
