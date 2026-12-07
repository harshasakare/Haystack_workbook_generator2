"""
processing_config.py — Data-transfer object that carries all file paths,
feature toggles, and colour overrides into the processing pipeline.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple

from config import Colors


@dataclass
class ProcessingConfig:
    """
    Holds every parameter the processing pipeline needs.
    Created by the UI and passed to ProcessingWorker.
    """

    # ── Required input files ─────────────────────────────────────────────────
    discovery_csv:        Optional[Path] = None
    haystack_workbook:    Optional[Path] = None
    flat_name_convention: Optional[Path] = None
    master_dictionary:    Optional[Path] = None

    # ── Optional reference files ─────────────────────────────────────────────
    # "Chilled Water and Condenser Water Plant Equipment Relationships and
    # Haystack Tags.xlsx" — only consulted when a Chiller Plant Manager is
    # detected among the project's equipment; never required to run the tool.
    chiller_plant_reference: Optional[Path] = None

    # ── Output ───────────────────────────────────────────────────────────────
    output_folder: Optional[Path] = None

    # ── Feature toggles (can be disabled from the UI) ────────────────────────
    enable_duplicate_detection:   bool = True
    enable_fulltagset_correction: bool = True
    enable_fulltagset_column_correction: bool = True
    enable_point_rescue:          bool = True
    enable_equip_rescue:          bool = True
    enable_equip_fulltagset:      bool = True
    # Waterside Mapping Guidelines 'Dummy Systems': add missing point-less
    # Plant/Loop rows (HOT_WATER_PLANT, HOT_W_01, ...) to EquipList so
    # pumps/boilers/chillers/towers/loops can reference them.
    enable_waterside_dummies:     bool = True
    # Add heating/cooling tags (dxCool, hotWaterReheat, elecHeat, coolOnly ...)
    # to VAV / AHU / RTU / FCU / unit-heater fullTagSet from the site's points.
    enable_heating_cooling_tags:  bool = True
    # Discovery sources replaced by another source ("old -> new" sourceUri
    # pairs, e.g. '/equipment/generic/generic/6 -> /equipment/generic/generic/25').
    # Every object/point of the old source is dropped when the CSV is loaded;
    # Haystack rows built from it are kept and paired with the new source's
    # objects (see utils.discovery_sources). Empty = nothing replaced.
    replaced_discovery_sources: List[Tuple[str, str]] = field(default_factory=list)

    # ── Highlight colours (ARGB hex, no '#') ─────────────────────────────────
    color_duplicate: str = field(default_factory=lambda: Colors.DUPLICATE_ROW)
    color_corrected: str = field(default_factory=lambda: Colors.CORRECTED_CELL)
    color_rescued:   str = field(default_factory=lambda: Colors.RESCUED_ROW)
    color_failed:    str = field(default_factory=lambda: Colors.NOT_RESCUED_ROW)

    # ─────────────────────────────────────────────────────────────────────────

    def is_ready(self) -> bool:
        """Return True only when all four input files exist and output folder is set."""
        return all([
            self.discovery_csv and self.discovery_csv.exists(),
            self.haystack_workbook and self.haystack_workbook.exists(),
            self.flat_name_convention and self.flat_name_convention.exists(),
            self.master_dictionary and self.master_dictionary.exists(),
            self.output_folder is not None,
        ])

    def missing_files(self) -> List[str]:
        """Return human-readable labels for any missing / unset inputs."""
        missing: List[str] = []
        checks = [
            (self.discovery_csv,        "Discovery CSV"),
            (self.haystack_workbook,    "Haystack Workbook"),
            (self.flat_name_convention, "flat_Name_Convention.xlsx"),
            (self.master_dictionary,    "master_dictionary_trane_v2.xlsx"),
        ]
        for path, label in checks:
            if not (path and path.exists()):
                missing.append(label)
        if not self.output_folder:
            missing.append("Output Folder")
        return missing
