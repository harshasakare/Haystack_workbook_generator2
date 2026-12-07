"""
workbook_service.py — Responsible for all file I/O: loading input files
and saving the corrected output workbook.

Caching strategy
----------------
Each load method returns the data structure directly; caching at call-site
is the caller's responsibility.  WorkbookService does not hold long-lived
state between calls to avoid memory bloat on large files.
"""
from __future__ import annotations

import logging
import shutil
import tempfile
from pathlib import Path
from typing import List, Tuple

import pandas as pd
from openpyxl import load_workbook, Workbook

from config import ChillerPlantReference, OUTPUT_SUFFIX
from models.processing_config import ProcessingConfig
from utils.discovery_sources import drop_replaced_sources
from utils.excel_formatter import reset_sheet_view


class WorkbookService:
    """
    Centralises all file loading and saving.  One instance is created per
    processing run and discarded when the run completes.
    """

    def __init__(self, config: ProcessingConfig) -> None:
        self._config = config
        self._logger = logging.getLogger(self.__class__.__name__)

    @staticmethod
    def _safe_excel_file(path: Path | str) -> pd.ExcelFile:
        """Open an Excel file with pandas, falling back to a temp copy if locked."""
        try:
            return pd.ExcelFile(str(path))
        except (PermissionError, IOError):
            temp_path = Path(tempfile.gettempdir()) / f"temp_{Path(path).name}"
            shutil.copy2(str(path), str(temp_path))
            return pd.ExcelFile(str(temp_path))

    @staticmethod
    def _safe_load_workbook(path: Path | str, data_only: bool = True) -> Workbook:
        """Open an Excel workbook with openpyxl, falling back to a temp copy if locked."""
        try:
            return load_workbook(str(path), data_only=data_only)
        except (PermissionError, IOError):
            temp_path = Path(tempfile.gettempdir()) / f"temp_{Path(path).name}"
            shutil.copy2(str(path), str(temp_path))
            return load_workbook(str(temp_path), data_only=data_only)

    # ─────────────────────────────────────────────────────────────────────────
    # Loaders
    # ─────────────────────────────────────────────────────────────────────────

    def load_haystack_workbook(self) -> Workbook:
        """
        Open the Haystack workbook with openpyxl.
        ``keep_vba=False`` (default) keeps the file small and avoids VBA
        macro execution warnings.  ``data_only=True`` reads cell values
        rather than formulas, which is what we need for data processing.
        """
        path = self._config.haystack_workbook
        self._logger.info(f"Loading Haystack workbook: {path.name}")
        wb = self._safe_load_workbook(path, data_only=True)
        self._logger.info(
            f"  Sheets found: {wb.sheetnames}"
        )
        return wb

    def load_discovery_csv(self) -> pd.DataFrame:
        """
        Load the Discovery CSV as a pandas DataFrame.
        Tries UTF-8 first; falls back to Latin-1 for legacy exports.
        """
        path = self._config.discovery_csv
        self._logger.info(f"Loading Discovery CSV: {path.name}")
        try:
            df = pd.read_csv(str(path), encoding="utf-8", low_memory=False)
        except UnicodeDecodeError:
            self._logger.warning("UTF-8 decode failed — retrying with latin-1.")
            df = pd.read_csv(str(path), encoding="latin-1", low_memory=False)
        except (PermissionError, IOError):
            temp_path = Path(tempfile.gettempdir()) / f"temp_{Path(path).name}"
            shutil.copy2(str(path), str(temp_path))
            try:
                df = pd.read_csv(str(temp_path), encoding="utf-8", low_memory=False)
            except UnicodeDecodeError:
                df = pd.read_csv(str(temp_path), encoding="latin-1", low_memory=False)
        # Strip whitespace from string columns to prevent lookup mismatches
        str_cols = df.select_dtypes(include="object").columns
        df[str_cols] = df[str_cols].apply(lambda c: c.str.strip())
        self._logger.info(f"  Discovery CSV rows: {len(df):,}  cols: {len(df.columns)}")

        # Discovery sources replaced by another source (user setting)
        pairs = getattr(self._config, "replaced_discovery_sources", None) or []
        if pairs:
            df, notes = drop_replaced_sources(df, pairs)
            self.source_notes = notes
            for n in notes:
                self._logger.info(f"  {n}")
        return df

    def load_flat_name_convention(self) -> Tuple[pd.DataFrame, pd.DataFrame]:
        """
        Open flat_Name_Convention.xlsx and parse two sheets:
          • ``flat_Name_Convention`` — point lookup table
          • ``Equipment Master``     — equipment fullTagSet reference

        Returns
        -------
        (flat_df, equip_master_df)
            Either may be an empty DataFrame when the sheet is absent.
        """
        path = self._config.flat_name_convention
        self._logger.info(f"Loading flat_Name_Convention: {path.name}")
        xl = self._safe_excel_file(path)

        flat_df = (
            xl.parse("flat_Name_Convention")
            if "flat_Name_Convention" in xl.sheet_names
            else pd.DataFrame()
        )
        equip_df = (
            xl.parse("Equipment Master")
            if "Equipment Master" in xl.sheet_names
            else pd.DataFrame()
        )

        self._logger.info(
            f"  flat_Name_Convention rows: {len(flat_df):,}  |  "
            f"Equipment Master rows: {len(equip_df):,}"
        )
        return flat_df, equip_df

    def load_chiller_plant_reference(self) -> pd.DataFrame:
        """
        Open the OPTIONAL "Chilled Water and Condenser Water Plant Equipment
        Relationships and Haystack Tags.xlsx" reference. Returns an empty
        DataFrame when no path is configured or the file can't be read —
        this reference is never required for the pipeline to run.
        """
        path = self._config.chiller_plant_reference
        if not path or not Path(path).exists():
            return pd.DataFrame()
        self._logger.info(f"Loading Chiller Plant reference: {Path(path).name}")
        try:
            xl = self._safe_excel_file(path)
        except (PermissionError, IOError, ValueError) as exc:
            self._logger.warning(f"Could not read Chiller Plant reference: {exc}")
            return pd.DataFrame()
        sheet = ChillerPlantReference.SHEET_NAME if ChillerPlantReference.SHEET_NAME in xl.sheet_names else xl.sheet_names[0]
        df = xl.parse(sheet)
        self._logger.info(f"  Chiller Plant reference rows: {len(df):,}")
        return df

    def load_master_dictionary(self) -> List[pd.DataFrame]:
        """
        Open master_dictionary_trane_v2.xlsx and parse **all** sheets.
        Returns a list of DataFrames (one per sheet).
        """
        path = self._config.master_dictionary
        self._logger.info(f"Loading master dictionary: {path.name}")
        xl   = self._safe_excel_file(path)
        dfs  = [xl.parse(sheet) for sheet in xl.sheet_names]
        total = sum(len(d) for d in dfs)
        self._logger.info(
            f"  Sheets: {xl.sheet_names}  |  Total rows: {total:,}"
        )
        return dfs

    # ─────────────────────────────────────────────────────────────────────────
    # Saver
    # ─────────────────────────────────────────────────────────────────────────

    def save_workbook(
        self,
        wb: Workbook,
        original_path: Path,
        output_folder: Path,
    ) -> Path:
        """
        Save the corrected workbook to *output_folder* with the
        ``_CORRECTED.xlsx`` suffix appended to the original stem.

        Parameters
        ----------
        wb:
            The modified openpyxl Workbook object.
        original_path:
            Path of the source Haystack workbook (used to derive the filename).
        output_folder:
            Destination directory.  Created if it does not exist.

        Returns
        -------
        Path
            Absolute path of the saved file.
        """
        # ── Create output directory ───────────────────────────────────────────
        try:
            output_folder.mkdir(parents=True, exist_ok=True)
        except PermissionError:
            # Fall back to Desktop when the chosen folder requires elevation
            output_folder = Path.home() / "Desktop"
            output_folder.mkdir(parents=True, exist_ok=True)
            self._logger.warning(
                f"Cannot write to '{output_folder}' — insufficient permissions. "
                f"Falling back to Desktop: {output_folder}"
            )

        stem     = original_path.stem
        out_name = f"{stem}{OUTPUT_SUFFIX}"
        out_path = output_folder / out_name

        self._logger.info(f"Saving corrected workbook → {out_path}")

        # ── Reset every sheet's viewport so the file always opens at row 1,
        #    regardless of scroll position / hidden rows saved in the source ──
        for ws in wb.worksheets:
            reset_sheet_view(ws)

        # ── Save with detailed error handling ─────────────────────────────────
        try:
            wb.save(str(out_path))
        except PermissionError as exc:
            # Most likely cause: file is open in Excel, or folder needs elevation.
            if out_path.exists():
                hint = (
                    f"'{out_path.name}' is already open in Excel. "
                    "Close it and try again."
                )
            else:
                hint = (
                    f"Windows blocked writing to '{output_folder}'. "
                    "Choose a folder inside your Documents or Desktop instead."
                )
            raise PermissionError(
                f"Cannot save workbook — {hint}\n\nOriginal error: {exc}"
            ) from exc

        self._logger.info(f"  Saved successfully ({out_path.stat().st_size / 1024:.1f} KB)")
        return out_path
