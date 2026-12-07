"""
rescued_points_dialog.py — Modal dialog for selecting which 'rescuedPoints'
refinement features to apply before running RescuedPointsProcessor.
"""
from __future__ import annotations

from typing import Optional

from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QGroupBox,
    QLabel,
    QVBoxLayout,
    QWidget,
)

from processors.rescued_points_processor import RescuedPointsOptions


class RescuedPointsDialog(QDialog):
    """Lets the user pick which rescuedPoints refinements to run."""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Process rescuedPoints")
        self.setMinimumWidth(440)

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Select which refinements to apply to the 'rescuedPoints' sheet:"))

        self._chk_fill_flat = QCheckBox(
            "1. Fill all cells from flat_Name_Convention (excl. fullTagset correction)"
        )
        self._chk_add_tags = QCheckBox("2. Add tags to fullTagset")

        fts_group  = QGroupBox("3. fullTagset Corrections")
        fts_layout = QVBoxLayout(fts_group)
        self._chk_spaces = QCheckBox("a. Remove extra spaces")
        self._chk_minmax = QCheckBox("b. minVal/maxVal addition")
        self._chk_enum   = QCheckBox("c. enumConversion tag corrections")
        self._chk_sensor = QCheckBox("d. sensor|sp correction")
        self._chk_extra  = QCheckBox("e. readOnly / feedbackControl / feedbackRead tags")
        for chk in (self._chk_spaces, self._chk_minmax, self._chk_enum,
                    self._chk_sensor, self._chk_extra):
            fts_layout.addWidget(chk)

        self._chk_highlight = QCheckBox("4. Highlight points which can be deleted")

        layout.addWidget(self._chk_fill_flat)
        layout.addWidget(self._chk_add_tags)
        layout.addWidget(fts_group)
        layout.addWidget(self._chk_highlight)

        for chk in (
            self._chk_fill_flat, self._chk_add_tags, self._chk_spaces,
            self._chk_minmax, self._chk_enum, self._chk_sensor,
            self._chk_extra, self._chk_highlight,
        ):
            chk.setChecked(True)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("Run")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def options(self) -> RescuedPointsOptions:
        return RescuedPointsOptions(
            fill_from_flat       = self._chk_fill_flat.isChecked(),
            add_fulltagset_tags  = self._chk_add_tags.isChecked(),
            remove_extra_spaces  = self._chk_spaces.isChecked(),
            minval_maxval        = self._chk_minmax.isChecked(),
            enum_conversion      = self._chk_enum.isChecked(),
            sensor_sp_correction = self._chk_sensor.isChecked(),
            additional_tags      = self._chk_extra.isChecked(),
            highlight_deletable  = self._chk_highlight.isChecked(),
        )
