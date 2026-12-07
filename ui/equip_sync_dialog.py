"""
equip_sync_dialog.py — Modal dialog for selecting which equipment-name/ref
sync actions to apply before running EquipSyncProcessor.
"""
from __future__ import annotations

from typing import Optional

from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QLabel,
    QVBoxLayout,
    QWidget,
)

from processors.equip_sync_processor import EquipSyncOptions


class EquipSyncDialog(QDialog):
    """Lets the user pick which equipment-name sync actions to run."""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Sync Equipment Names && Refs")
        self.setMinimumWidth(480)

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel(
            "Propagates equipment names you edited in EquipList/rescuedEquip's\n"
            "'dis' column into every point sheet (matched by the stable\n"
            "controllerId/equipId reference — never by name):"
        ))

        self._chk_dis  = QCheckBox("Update the equip-name segment of each point's 'dis'")
        self._chk_refs = QCheckBox("Backfill equipId / controllerId reference columns")
        self._chk_equip_fts = QCheckBox("Refill equipment fullTagset from Equipment Master (merge only)")
        self._chk_space = QCheckBox("Flag possibly stale spaceList names for review (never auto-rewritten)")
        self._chk_equip_num = QCheckBox(
            "Flag EquipList/rescuedEquip rows whose numbering mismatches Discovery's equipmentName"
        )
        self._chk_choices = QCheckBox(
            "Resolve [singleDuct, dualDuct]-style tag choices from Discovery data (else leave for manual pick)"
        )
        self._chk_chiller = QCheckBox(
            "Apply Chiller Plant reference (only if a Chiller Plant Manager is detected)"
        )
        self._chk_canonical = QCheckBox(
            "Rename existing EquipList/rescuedEquip rows to their canonical BB Equip Abbreviation"
        )
        self._chk_vav_ahu = QCheckBox(
            "Link VAVs to parent AHU/RTU (ahuRef, vavZone/directZone, rooftop tags)"
        )
        self._chk_airside_water = QCheckBox(
            "Add hotCoilRef/chilledCoilRef (-> water loop) to airside equipment fed by water (Waterside Mapping Guidelines)"
        )
        self._chk_hx_tags = QCheckBox(
            "Identify Heat Exchanger hot/chilled water side (Waterside Mapping Guidelines)"
        )
        self._chk_heat_cool = QCheckBox(
            "Add heating/cooling tags (dxCool, hotWaterReheat, elecHeat, coolOnly ...) from the site's points & equipment"
        )
        for chk in (self._chk_dis, self._chk_refs, self._chk_equip_fts, self._chk_space, self._chk_equip_num, self._chk_choices, self._chk_chiller, self._chk_canonical, self._chk_vav_ahu, self._chk_airside_water, self._chk_hx_tags, self._chk_heat_cool):
            chk.setChecked(True)
            layout.addWidget(chk)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("Run")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def options(self) -> EquipSyncOptions:
        return EquipSyncOptions(
            update_point_dis=self._chk_dis.isChecked(),
            backfill_refs=self._chk_refs.isChecked(),
            refill_equip_fulltagset=self._chk_equip_fts.isChecked(),
            flag_space_dis_mismatches=self._chk_space.isChecked(),
            flag_equip_number_mismatches=self._chk_equip_num.isChecked(),
            resolve_informative_tag_choices=self._chk_choices.isChecked(),
            apply_chiller_plant_reference=self._chk_chiller.isChecked(),
            resolve_canonical_equip_names=self._chk_canonical.isChecked(),
            resolve_vav_ahu_relationships=self._chk_vav_ahu.isChecked(),
            resolve_airside_water_refs=self._chk_airside_water.isChecked(),
            apply_heat_exchanger_tags=self._chk_hx_tags.isChecked(),
            apply_heating_cooling_tags=self._chk_heat_cool.isChecked(),
        )
