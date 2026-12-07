"""
main_window.py — Top-level application window.

Layout (horizontal splitter)
─────────────────────────────────────────────────────
LEFT PANEL                    RIGHT PANEL
  ┌─ Input Files ──────────┐    ┌─ Processing Log ──────┐
  │  Discovery CSV card    │    │  ConsoleLogWidget      │
  │  Haystack WB card      │    └────────────────────────┘
  │  flat_Name_Conv. card  │    ┌─ Processing Summary ───┐
  │  master_dict card      │    │  SummaryWidget         │
  ├─ Output Folder ────────┤    └────────────────────────┘
  │  path + Browse btn     │
  ├─ Processing Options ───┤
  │  4 × checkboxes        │
  ├─ Actions ──────────────┤
  │  ▶ Start  📤 Open Out. │
  └────────────────────────┘
  ─────── Progress bar ──────────────────────────────────
"""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt, QSettings, Slot
from PySide6.QtGui import QAction
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSplitter,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from models.processing_config import ProcessingConfig
from models.processing_result import ProcessingResult
from processors.ai_equip_matcher_processor import AIEquipMatcherProcessor
from processors.equip_sync_processor import EquipSyncProcessor
from processors.rescued_points_processor import RescuedPointsProcessor
from services.ai_equip_matching_service import AIEquipMatchError
from services.processing_service import ProcessingWorker
from ui.ai_config_dialog import AIConfigDialog
from ui.console_log_widget import ConsoleLogWidget
from ui.documentation_widget import DocumentationWidget
from ui.equip_sync_dialog import EquipSyncDialog
from ui.file_upload_widget import FileUploadWidget
from ui.interactive_review_widget import InteractiveReviewWidget
from ui.rescued_points_dialog import RescuedPointsDialog
from ui.styles import DARK_THEME, LIGHT_THEME
from ui.summary_widget import SummaryWidget
from utils.discovery_sources import parse_source_replacements
from utils.logger import AppLogger


class MainWindow(QMainWindow):
    """Primary application window for the Haystack Workbook Validator."""

    def __init__(self) -> None:
        super().__init__()
        self._logger   = AppLogger.get_logger("MainWindow")
        self._worker:  Optional[ProcessingWorker] = None
        self._result:  Optional[ProcessingResult] = None
        self._dark_mode: bool = True
        self._settings = QSettings("TraneTechnologies", "HaystackValidator")

        self._setup_window()
        self._build_menu()
        self._build_central_widget()
        self._restore_settings()
        self._apply_theme()
        self._refresh_start_button()

    # ─────────────────────────────────────────────────────────────────────────
    # Window setup
    # ─────────────────────────────────────────────────────────────────────────

    def _setup_window(self) -> None:
        self.setWindowTitle("Haystack Workbook Validator  —  v1.0.0")
        self.setMinimumSize(1080, 700)
        self.resize(1300, 830)
        self.statusBar().showMessage("Ready — load files to begin.")

    # ─────────────────────────────────────────────────────────────────────────
    # Menu bar
    # ─────────────────────────────────────────────────────────────────────────

    # ─────────────────────────────────────────────────────────────────────────
    # Menu bar
    # ─────────────────────────────────────────────────────────────────────────

    def _build_menu(self) -> None:
        menu_bar = self.menuBar()

        # ── File ─────────────────────────────────────────────────────────────
        file_menu = menu_bar.addMenu("File")

        act_auto_detect = QAction("📁 Auto-Detect Inputs in Folder…", self)
        act_auto_detect.setShortcut("Ctrl+Shift+O")
        act_auto_detect.triggered.connect(self._on_auto_detect_folder)
        file_menu.addAction(act_auto_detect)

        act_open_out = QAction("Open Output Folder", self)
        act_open_out.setShortcut("Ctrl+O")
        act_open_out.triggered.connect(self._open_output_folder)
        file_menu.addAction(act_open_out)

        file_menu.addSeparator()
        act_exit = QAction("Exit", self)
        act_exit.setShortcut("Alt+F4")
        act_exit.triggered.connect(self.close)
        file_menu.addAction(act_exit)

        # ── View ─────────────────────────────────────────────────────────────
        view_menu = menu_bar.addMenu("View")
        self._theme_action = QAction("Switch to Light Theme", self)
        self._theme_action.triggered.connect(self._toggle_theme)
        view_menu.addAction(self._theme_action)

        # ── Tools ────────────────────────────────────────────────────────────
        tools_menu = menu_bar.addMenu("Tools")
        act_review = QAction("🔍 Interactive Equips & Points Reviewer…", self)
        act_review.setShortcut("Ctrl+R")
        act_review.triggered.connect(self._on_open_interactive_review)
        tools_menu.addAction(act_review)

        tools_menu.addSeparator()
        act_rp = QAction("🛠 Process rescuedPoints Dialog…", self)
        act_rp.triggered.connect(self._on_process_rescued_points)
        tools_menu.addAction(act_rp)

        act_ai_match = QAction("🤖 AI-Assist Equipment Matching…", self)
        act_ai_match.triggered.connect(self._on_ai_assist_equip_matching)
        tools_menu.addAction(act_ai_match)

        tools_menu.addSeparator()
        act_ai_settings = QAction("⚙️ AI Settings (Azure OpenAI)…", self)
        act_ai_settings.triggered.connect(self._on_open_ai_settings)
        tools_menu.addAction(act_ai_settings)

        # ── Help ─────────────────────────────────────────────────────────────
        help_menu = menu_bar.addMenu("Help")
        act_guide = QAction("📖 Complete User Guide & Architecture", self)
        act_guide.setShortcut("F1")
        act_guide.triggered.connect(lambda: self._show_doc_tab("overview"))
        help_menu.addAction(act_guide)

        act_pipeline = QAction("🔄 6-Stage Pipeline Overview", self)
        act_pipeline.triggered.connect(lambda: self._show_doc_tab("pipeline"))
        help_menu.addAction(act_pipeline)

        act_rules = QAction("🏷️ Naming & Tagging Derivation Rules", self)
        act_rules.triggered.connect(lambda: self._show_doc_tab("naming_rules"))
        help_menu.addAction(act_rules)

        help_menu.addSeparator()
        act_about = QAction("About Haystack Validator…", self)
        act_about.triggered.connect(self._show_about)
        help_menu.addAction(act_about)

    # ─────────────────────────────────────────────────────────────────────────
    # Central widget
    # ─────────────────────────────────────────────────────────────────────────

    def _build_central_widget(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)

        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(10, 8, 10, 10)
        root_layout.setSpacing(8)

        # ── Header banner ────────────────────────────────────────────────────
        root_layout.addWidget(self._build_header_banner())

        # ── Horizontal splitter: left config | right log ──────────────────────
        self._splitter = QSplitter(Qt.Orientation.Horizontal)
        self._splitter.setChildrenCollapsible(False)
        self._splitter.setHandleWidth(8)

        left_scroll = QScrollArea()
        left_scroll.setWidgetResizable(True)
        left_scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        left_scroll.setMinimumWidth(360)
        left_scroll.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff
        )
        left_scroll.setVerticalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAsNeeded
        )
        left_scroll.setWidget(self._build_left_panel())

        right_panel = self._build_right_panel()
        right_panel.setMinimumWidth(440)

        self._splitter.addWidget(left_scroll)
        self._splitter.addWidget(right_panel)
        self._splitter.setSizes([500, 800])
        self._splitter.setStretchFactor(0, 0)
        self._splitter.setStretchFactor(1, 1)

        root_layout.addWidget(self._splitter, 1)

        # ── Progress bar ──────────────────────────────────────────────────────
        prog_group = QGroupBox("Execution Progress")
        prog_layout = QVBoxLayout(prog_group)
        prog_layout.setContentsMargins(8, 8, 8, 8)

        self._progress = QProgressBar()
        self._progress.setRange(0, 100)
        self._progress.setValue(0)
        self._progress.setTextVisible(True)
        self._progress.setFormat("%p%  —  %v / %m")
        self._progress.setFixedHeight(24)

        prog_layout.addWidget(self._progress)
        root_layout.addWidget(prog_group)

    def _build_header_banner(self) -> QWidget:
        banner = QFrame()
        banner.setObjectName("headerBanner")
        banner.setStyleSheet("""
            QFrame#headerBanner {
                background-color: #181825;
                border: 1px solid #313244;
                border-radius: 8px;
                padding: 6px 12px;
            }
        """)
        layout = QHBoxLayout(banner)
        layout.setContentsMargins(8, 4, 8, 4)
        layout.setSpacing(12)

        info_layout = QVBoxLayout()
        info_layout.setSpacing(2)

        title = QLabel("🏢 Haystack Workbook Validator")
        title.setObjectName("bannerTitle")

        subtitle = QLabel("Automated BMS Discovery alignment, unmapped point/equipment rescue & Project Haystack tag standardization")
        subtitle.setObjectName("bannerSubtitle")

        info_layout.addWidget(title)
        info_layout.addWidget(subtitle)

        layout.addLayout(info_layout, 1)

        # Quick action buttons in header
        btn_autofill = QPushButton("📁 Auto-Detect in Folder…")
        btn_autofill.setObjectName("headerBtn")
        btn_autofill.setToolTip("Select a project folder to automatically load all matching CSV and Excel files.")
        btn_autofill.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_autofill.clicked.connect(self._on_auto_detect_folder)

        btn_guide = QPushButton("📖 User Guide")
        btn_guide.setObjectName("headerBtn")
        btn_guide.setToolTip("Open the complete architecture and user documentation.")
        btn_guide.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_guide.clicked.connect(lambda: self._show_doc_tab("overview"))

        btn_ai_cfg = QPushButton("⚙️ AI Settings")
        btn_ai_cfg.setObjectName("headerBtn")
        btn_ai_cfg.setToolTip("Configure Azure OpenAI connection for AI-assist equipment matching.")
        btn_ai_cfg.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_ai_cfg.clicked.connect(self._on_open_ai_settings)

        layout.addWidget(btn_autofill)
        layout.addWidget(btn_guide)
        layout.addWidget(btn_ai_cfg)

        return banner

    # ─────────────────────────────────────────────────────────────────────────
    # Left panel (configuration)
    # ─────────────────────────────────────────────────────────────────────────

    def _build_left_panel(self) -> QWidget:
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(4, 4, 12, 4)
        layout.setSpacing(8)

        # ── Input files ───────────────────────────────────────────────────────
        upload_group = QGroupBox("Required Input Files")
        upload_layout = QVBoxLayout(upload_group)
        upload_layout.setSpacing(8)
        upload_layout.setContentsMargins(8, 14, 8, 8)

        self._upload_csv = FileUploadWidget(
            "Discovery CSV",
            "CSV Files (*.csv);;All Files (*.*)",
            description="Point properties, equipment GUIDs & offerings",
        )
        self._upload_wb = FileUploadWidget(
            "Haystack Workbook",
            "Excel Files (*.xlsx *.xls);;All Files (*.*)",
            description="Target workbook (pointList, equipList, unmappedPointsList)",
        )
        self._upload_flat = FileUploadWidget(
            "flat_Name_Convention.xlsx",
            "Excel Files (*.xlsx);;All Files (*.*)",
            description="Point tag definitions & Equipment Master abbreviations",
        )
        self._upload_master = FileUploadWidget(
            "master_dictionary_trane_v2.xlsx",
            "Excel Files (*.xlsx);;All Files (*.*)",
            description="TIS display names to mapped names & point types",
        )

        for w in (
            self._upload_csv,
            self._upload_wb,
            self._upload_flat,
            self._upload_master,
        ):
            upload_layout.addWidget(w)
            w.file_selected.connect(self._refresh_start_button)

        layout.addWidget(upload_group)

        # ── Optional reference files ────────────────────────────────────────────
        optional_group = QGroupBox("Optional Reference Files (click to expand)")
        optional_group.setCheckable(True)
        optional_group.setChecked(False)   # collapsed by default to save space
        optional_layout = QVBoxLayout(optional_group)
        optional_layout.setSpacing(8)
        optional_layout.setContentsMargins(8, 14, 8, 8)

        self._upload_chiller_plant = FileUploadWidget(
            "Chiller Plant Reference (optional)",
            "Excel Files (*.xlsx);;All Files (*.*)",
            description=(
                "Only used when a Chiller Plant Manager is detected; "
                "processing works fine without it."
            ),
        )
        self._upload_chiller_plant.setToolTip(
            "'Chilled Water and Condenser Water Plant Equipment Relationships "
            "and Haystack Tags.xlsx'"
        )
        optional_layout.addWidget(self._upload_chiller_plant)
        # Collapse/expand: hide the contents when unchecked
        self._upload_chiller_plant.setVisible(False)
        optional_group.toggled.connect(self._upload_chiller_plant.setVisible)
        layout.addWidget(optional_group)

        # ── Output folder ─────────────────────────────────────────────────────
        out_group = QGroupBox("Output Destination")
        out_layout = QHBoxLayout(out_group)
        out_layout.setContentsMargins(8, 8, 8, 8)

        self._out_edit = QLineEdit()
        self._out_edit.setReadOnly(True)
        self._out_edit.setPlaceholderText("Select an output folder…")
        self._out_edit.textChanged.connect(self._refresh_start_button)

        self._out_browse_btn = QPushButton("Browse…")
        self._out_browse_btn.setFixedWidth(88)
        self._out_browse_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._out_browse_btn.clicked.connect(self._on_output_browse)

        out_layout.addWidget(self._out_edit)
        out_layout.addWidget(self._out_browse_btn)
        layout.addWidget(out_group)

        # ── Processing options ────────────────────────────────────────────────
        opts_group = QGroupBox("Validation & Rescue Options")
        opts_layout = QVBoxLayout(opts_group)

        self._chk_dup = QCheckBox("Detect duplicate points")
        self._chk_dup.setToolTip("Flags rows in pointList with duplicate 'dis' or first-column identifiers with RED highlighting.")

        self._chk_fts = QCheckBox("Correct missing fullTagSet values")
        self._chk_fts.setToolTip("Looks up missing point tags in flat_Name_Convention based on prefix, equipName, and point name.")

        self._chk_fts_col = QCheckBox("fullTagset column corrections")
        self._chk_fts_col.setToolTip(
            "Applies battery of tag standardizations: forces minVal/maxVal placeholders,\n"
            "adds enumConversion from Discovery CSV possibleState, enforces readOnly/\n"
            "feedbackControl/feedbackRead tags, and strips duplicate/whitespace tags."
        )

        self._chk_rescue = QCheckBox("Rescue unmapped points (build rescuedPoints)")
        self._chk_rescue.setToolTip(
            "Extracts orphaned points from unmappedPointsList, matches against master\n"
            "dictionary or Discovery CSV, builds canonical dis naming, and derives\n"
            "kind, objectType, unit, writable, pointAddress, and siteRef columns."
        )

        self._chk_equip = QCheckBox("Rescue missing equipment (build rescuedEquip)")
        self._chk_equip.setToolTip(
            "Identifies equipment in Discovery CSV missing from equipList, establishes\n"
            "controllerId GUID joins, generates canonical names via BB Equip Abbreviation,\n"
            "assigns fresh sequential IDs, and backfills equipId into rescuedPoints."
        )

        self._chk_waterside = QCheckBox("Add dummy waterside Plant/Loop systems")
        self._chk_waterside.setToolTip(
            "Waterside Mapping Guidelines 'Dummy Systems': adds any missing\n"
            "HOT_WATER_PLANT / CHILLED_WATER_PLANT / COOL_WATER_PLANT and primary\n"
            "(…_W_01), secondary (…_W_SEC_01) and tertiary (…_W_TER_01) loop rows to\n"
            "EquipList (no points), then links pumps/boilers/chillers/towers/loops\n"
            "to them via plant and loop Ref tags. New rows are highlighted green."
        )

        for chk in (self._chk_dup, self._chk_fts, self._chk_fts_col, self._chk_rescue, self._chk_equip, self._chk_waterside):
            chk.setChecked(True)
            opts_layout.addWidget(chk)

        # Discovery source replacement (site-specific, optional)
        src_label = QLabel("Replace Discovery source (old -> new sourceUri, optional):")
        self._src_replace_edit = QLineEdit()
        self._src_replace_edit.setPlaceholderText(
            "e.g. /equipment/generic/generic/6 -> /equipment/generic/generic/25   (several: separate with ;)"
        )
        self._src_replace_edit.setToolTip(
            "When the BMS exports the same equipment twice (old and new controllers),\n"
            "name the old Discovery sourceUri and the one that replaces it.\n"
            "All objects and points of the old source are ignored; the Haystack\n"
            "equipment rows built from them keep their id and name and are paired\n"
            "with the new source's objects and points. Old points are removed and\n"
            "listed in the 'removedPoints' sheet. Leave empty for normal sites."
        )
        opts_layout.addWidget(src_label)
        opts_layout.addWidget(self._src_replace_edit)

        # 'fullTagset column correction' depends on 'Correct missing fullTagSet values'
        self._chk_fts.toggled.connect(self._on_fts_toggled)

        layout.addWidget(opts_group)

        # ── Action buttons ────────────────────────────────────────────────────
        btn_layout = QHBoxLayout()
        btn_layout.setSpacing(8)

        self._start_btn = QPushButton("▶  Start Processing")
        self._start_btn.setObjectName("startBtn")
        self._start_btn.setDisabled(True)
        self._start_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._start_btn.setToolTip(
            "All four input files and an output folder must be selected first."
        )
        self._start_btn.clicked.connect(self._on_start)

        self._export_btn = QPushButton("📂  Open Output")
        self._export_btn.setObjectName("exportBtn")
        self._export_btn.setDisabled(True)
        self._export_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._export_btn.setToolTip("Open the corrected workbook in Excel.")
        self._export_btn.clicked.connect(self._on_open_output)

        btn_layout.addWidget(self._start_btn, 1)
        btn_layout.addWidget(self._export_btn, 1)
        layout.addLayout(btn_layout)

        # ── Interactive Review & Edit Action ──────────────────────────────────
        self._review_btn = QPushButton("🔍  Interactive Review & Edit…")
        self._review_btn.setObjectName("reviewBtn")
        self._review_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._review_btn.setToolTip(
            "Interactive UI Workspace to:\n"
            "• Review equipment & points flagged for manual review\n"
            "• Change names with auto-propagation across all sheets\n"
            "• Global Find & Replace across multiple points & equips\n"
            "• Skip or delete points/equipment"
        )
        self._review_btn.clicked.connect(self._on_open_interactive_review)
        layout.addWidget(self._review_btn)

        # ── Sub-tool: rescuedPoints sheet refinement ────────────────────────────
        self._process_rescued_btn = QPushButton("🛠  Process rescuedPoints Dialog…")
        self._process_rescued_btn.setObjectName("processRescuedBtn")
        self._process_rescued_btn.setDisabled(True)
        self._process_rescued_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._process_rescued_btn.setToolTip(
            "Sub-tool — refines the 'rescuedPoints' sheet in the output workbook.\n"
            "Features:\n"
            "1. Fill all cells from flat_Name_Convention\n"
            "2. Add tags to fullTagset\n"
            "3. fullTagset corrections (spaces, minVal/maxVal, enumConversion, sensor|sp, feedback/readOnly tags)\n"
            "4. Highlight points that can be deleted"
        )
        self._process_rescued_btn.clicked.connect(self._on_process_rescued_points)
        layout.addWidget(self._process_rescued_btn)

        # ── Sub-tool: AI-assisted equipment matching (optional, review-only) ────
        self._ai_match_btn = QPushButton("🤖  AI-Assist Equipment Matching…")
        self._ai_match_btn.setObjectName("aiMatchBtn")
        self._ai_match_btn.setDisabled(True)
        self._ai_match_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._ai_match_btn.setToolTip(
            "Sub-tool — for rescuedEquip rows the deterministic matcher couldn't\n"
            "resolve (flagged in 'ReviewNotes'), asks Azure OpenAI for candidate\n"
            "BB Equip Abbreviations. Suggestions are strictly appended to 'ReviewNotes'\n"
            "for manual review only — equipment is never renamed automatically."
        )
        self._ai_match_btn.clicked.connect(self._on_ai_assist_equip_matching)
        layout.addWidget(self._ai_match_btn)

        # ── Sub-tool: sync user-identified equipment names + refs ───────────────
        self._equip_sync_btn = QPushButton("🔗  Sync Equipment Names & Refs…")
        self._equip_sync_btn.setObjectName("equipSyncBtn")
        self._equip_sync_btn.setDisabled(True)
        self._equip_sync_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._equip_sync_btn.setToolTip(
            "Sub-tool — for use AFTER manually renaming/identifying equipment\n"
            "directly in EquipList/rescuedEquip's 'dis' column (e.g. in Excel)\n"
            "and re-uploading the edited file. Propagates the current equipment\n"
            "name (matched by the stable controllerId/equipId reference, never by\n"
            "name) into every point sheet's 'dis' and backfills equipId/controllerId."
        )
        self._equip_sync_btn.clicked.connect(self._on_sync_equip_names)
        layout.addWidget(self._equip_sync_btn)

        layout.addStretch()
        return panel

    # ─────────────────────────────────────────────────────────────────────────
    # Right panel (tabbed: log / summary / documentation / reference)
    # ─────────────────────────────────────────────────────────────────────────

    def _build_right_panel(self) -> QWidget:
        self._tabs = QTabWidget()

        # ── Tab 1: Live Processing Console & Metrics ─────────────────────────
        console_tab = QWidget()
        c_layout = QVBoxLayout(console_tab)
        c_layout.setContentsMargins(4, 4, 4, 4)
        c_layout.setSpacing(8)

        log_group = QGroupBox("Live Processing Console")
        log_layout = QVBoxLayout(log_group)
        log_layout.setContentsMargins(6, 8, 6, 6)

        self._console = ConsoleLogWidget()
        log_layout.addWidget(self._console)
        c_layout.addWidget(log_group, 2)

        self._summary = SummaryWidget()
        c_layout.addWidget(self._summary, 0)

        self._tabs.addTab(console_tab, "🖥️ Processing Console & Summary")

        # ── Tab 2: Interactive Equips & Points Reviewer ───────────────────────
        self._review_widget = InteractiveReviewWidget(self)
        self._review_widget.status_message.connect(self.statusBar().showMessage)
        self._tabs.addTab(self._review_widget, "🔍 Interactive Review & Edit")

        # ── Tab 3: User Guide & Architecture Documentation ───────────────────
        self._doc_widget = DocumentationWidget()
        self._tabs.addTab(self._doc_widget, "📖 Documentation & Architecture")

        return self._tabs

    def _show_doc_tab(self, section_key: str = "overview") -> None:
        """Switch to documentation tab and display specified section."""
        self._tabs.setCurrentIndex(2)
        self._doc_widget.show_section(section_key)

    # ─────────────────────────────────────────────────────────────────────────
    # Auto-detect files in directory
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _on_auto_detect_folder(self) -> None:
        """Scan a folder to auto-populate all 4 input files and output folder."""
        folder = QFileDialog.getExistingDirectory(
            self, "Select Project Folder with Source Files", self._out_edit.text() or ""
        )
        if not folder:
            return

        p_folder = Path(folder)
        found_files: Dict[str, Path] = {}

        # Search recursively up to 2 levels
        all_files = list(p_folder.glob("*.*")) + list(p_folder.glob("*/*.*"))

        for f in all_files:
            if not f.is_file():
                continue
            name_lower = f.name.lower()

            # 1. Discovery CSV
            if f.suffix.lower() == ".csv" and "discovery" not in found_files:
                found_files["csv"] = f
            # 2. flat_Name_Convention
            elif "flat_name" in name_lower or "flatname" in name_lower:
                found_files["flat"] = f
            # 3. master_dictionary
            elif "master_dict" in name_lower or "master_trane" in name_lower:
                found_files["master"] = f
            # 4. Haystack Workbook (other xlsx)
            elif f.suffix.lower() in (".xlsx", ".xls") and "wb" not in found_files:
                if (
                    "flat" not in name_lower
                    and "master" not in name_lower
                    and "chill" not in name_lower
                    and "condenser" not in name_lower
                ):
                    found_files["wb"] = f
            # 5. Chiller Plant reference (optional)
            elif "chill" in name_lower and ("plant" in name_lower or "condenser" in name_lower):
                found_files["chiller"] = f

        loaded_count = 0
        if "csv" in found_files:
            self._upload_csv.set_path(str(found_files["csv"]))
            loaded_count += 1
        if "wb" in found_files:
            self._upload_wb.set_path(str(found_files["wb"]))
            loaded_count += 1
        if "flat" in found_files:
            self._upload_flat.set_path(str(found_files["flat"]))
            loaded_count += 1
        if "master" in found_files:
            self._upload_master.set_path(str(found_files["master"]))
            loaded_count += 1
        if "chiller" in found_files:
            self._upload_chiller_plant.set_path(str(found_files["chiller"]))

        self._out_edit.setText(str(p_folder))
        self._refresh_start_button()

        self._console.append_message(
            f"Auto-detect in '{p_folder.name}': found {loaded_count}/4 input file(s). Output set to same folder."
        )
        self.statusBar().showMessage(
            f"Auto-detected {loaded_count}/4 input file(s) in {p_folder.name}."
        )

    @Slot()
    def _on_start(self) -> None:
        """Validate config and launch the background ProcessingWorker."""
        config = self._build_config()

        if not config.is_ready():
            missing = config.missing_files()
            QMessageBox.warning(
                self,
                "Missing Inputs",
                "Please provide all required inputs before processing:\n\n• "
                + "\n• ".join(missing),
            )
            return

        # Reset UI state
        self._start_btn.setDisabled(True)
        self._export_btn.setDisabled(True)
        self._progress.setValue(0)
        self._progress.setFormat("%p%  —  %v / %m")
        self._summary.setVisible(False)
        self._console.clear()
        self.statusBar().showMessage("Processing…  please wait.")

        # Create and start worker
        self._worker = ProcessingWorker(config, parent=self)
        self._worker.progress.connect(self._on_progress)
        self._worker.log_message.connect(
            self._console.append_message,
            Qt.ConnectionType.QueuedConnection,
        )
        self._worker.finished.connect(self._on_finished)
        self._worker.error.connect(self._on_worker_error)
        self._worker.start()

        self._console.append_message("Processing started…")

    @Slot(int)
    def _on_progress(self, pct: int) -> None:
        self._progress.setValue(pct)

    @Slot(object)
    def _on_finished(self, result: ProcessingResult) -> None:
        self._result = result
        self._start_btn.setEnabled(True)

        if result.success:
            self._progress.setValue(100)
            self._export_btn.setEnabled(True)
            self._process_rescued_btn.setEnabled(True)
            self._ai_match_btn.setEnabled(True)
            self._equip_sync_btn.setEnabled(True)
            self._summary.populate(result)
            self.statusBar().showMessage(
                f"Done  —  output saved to: {result.output_path}"
            )
            # Load into interactive reviewer automatically
            if result.output_path and Path(result.output_path).exists():
                self._review_widget.load_workbook(Path(result.output_path))

            QMessageBox.information(
                self,
                "Processing Complete",
                f"Corrected workbook saved successfully.\n\nPath:\n{result.output_path}\n\n"
                "You can now review equipment and points in the '🔍 Interactive Review & Edit' tab.",
            )
        else:
            self._progress.setValue(0)
            self.statusBar().showMessage(
                "Processing encountered errors — see log for details."
            )

    @Slot(str)
    def _on_worker_error(self, msg: str) -> None:
        self._start_btn.setEnabled(True)
        self._progress.setValue(0)
        QMessageBox.critical(
            self,
            "Processing Error",
            f"A fatal error stopped processing:\n\n{msg}\n\n"
            "Please check the log panel for details.",
        )
        self.statusBar().showMessage("Processing failed.")

    @Slot(bool)
    def _on_fts_toggled(self, checked: bool) -> None:
        """'fullTagset column correction' requires 'Correct missing fullTagSet values'."""
        self._chk_fts_col.setEnabled(checked)
        if not checked:
            self._chk_fts_col.setChecked(False)

    # ─────────────────────────────────────────────────────────────────────────
    # Config builder
    # ─────────────────────────────────────────────────────────────────────────

    def _build_config(self) -> ProcessingConfig:
        def _path(w: FileUploadWidget) -> Optional[Path]:
            return w.current_path()

        out_text = self._out_edit.text().strip()

        return ProcessingConfig(
            discovery_csv              = _path(self._upload_csv),
            haystack_workbook          = _path(self._upload_wb),
            flat_name_convention       = _path(self._upload_flat),
            master_dictionary          = _path(self._upload_master),
            chiller_plant_reference    = _path(self._upload_chiller_plant),
            output_folder              = Path(out_text) if out_text else None,
            enable_duplicate_detection  = self._chk_dup.isChecked(),
            enable_fulltagset_correction = self._chk_fts.isChecked(),
            enable_fulltagset_column_correction = self._chk_fts_col.isChecked(),
            enable_point_rescue          = self._chk_rescue.isChecked(),
            enable_equip_rescue          = self._chk_equip.isChecked(),
            enable_waterside_dummies     = self._chk_waterside.isChecked(),
            replaced_discovery_sources   = parse_source_replacements(self._src_replace_edit.text()),
        )

    # ─────────────────────────────────────────────────────────────────────────
    # Start-button gating
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _refresh_start_button(self) -> None:
        """Enable Start only when all four files + output folder are provided."""
        ready = all([
            self._upload_csv.is_set(),
            self._upload_wb.is_set(),
            self._upload_flat.is_set(),
            self._upload_master.is_set(),
            bool(self._out_edit.text().strip()),
        ])
        self._start_btn.setEnabled(ready)
        if ready:
            self._start_btn.setToolTip("Click to start processing.")
        else:
            self._start_btn.setToolTip(
                "All four input files and an output folder must be selected."
            )

    # ─────────────────────────────────────────────────────────────────────────
    # Output folder
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _on_output_browse(self) -> None:
        folder = QFileDialog.getExistingDirectory(
            self, "Select Output Folder", self._out_edit.text() or ""
        )
        if folder:
            self._out_edit.setText(folder)

    @Slot()
    def _on_open_output(self) -> None:
        """Open the corrected workbook in the default application (Excel)."""
        if not (self._result and self._result.output_path):
            return
        path = Path(self._result.output_path)
        if not path.exists():
            QMessageBox.warning(
                self, "File Not Found",
                f"Output file not found:\n{path}"
            )
            return
        if sys.platform == "win32":
            os.startfile(str(path))
        else:
            subprocess.run(["xdg-open", str(path)], check=False)

    def _open_output_folder(self) -> None:
        folder = self._out_edit.text().strip()
        if folder and Path(folder).is_dir():
            if sys.platform == "win32":
                os.startfile(folder)
            else:
                subprocess.run(["xdg-open", folder], check=False)

    # ─────────────────────────────────────────────────────────────────────────
    # Interactive Review & Edit Action
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _on_open_interactive_review(self) -> None:
        """Switch to Interactive Review tab; load output workbook if available."""
        self._tabs.setCurrentIndex(1)
        if self._result and self._result.output_path and Path(self._result.output_path).exists():
            if not self._review_widget._workbook_path:
                self._review_widget.load_workbook(Path(self._result.output_path))
        elif self._upload_wb.is_set():
            wb_path = self._upload_wb.current_path()
            if wb_path and wb_path.exists() and not self._review_widget._workbook_path:
                self._review_widget.load_workbook(wb_path)

    # ─────────────────────────────────────────────────────────────────────────
    # Sub-tool: Process rescuedPoints
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _on_process_rescued_points(self) -> None:
        """
        Entry point for the 'Process rescuedPoints' sub-tool.  Shows a
        selection dialog, runs the chosen refinements against the already
        generated output workbook, then offers a button to open the result.
        """
        if not (self._result and self._result.output_path):
            QMessageBox.warning(
                self, "No Output Workbook",
                "Run the main processing first — there is no output workbook yet.",
            )
            return

        dialog = RescuedPointsDialog(self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        options   = dialog.options()
        flat_path = self._upload_flat.current_path()
        disc_path = self._upload_csv.current_path()

        self._console.append_message("Process rescuedPoints — running selected refinements…")
        try:
            processor = RescuedPointsProcessor(
                workbook_path=Path(self._result.output_path),
                flat_name_convention_path=flat_path,
                options=options,
                discovery_csv_path=disc_path,
            )
            success = processor.process()
        except Exception as exc:
            QMessageBox.critical(
                self, "Process rescuedPoints Failed",
                f"An error occurred while processing rescuedPoints:\n\n{exc}",
            )
            self._console.append_message(f"Process rescuedPoints failed: {exc}")
            return

        for msg in processor.messages:
            self._console.append_message(msg)

        if success:
            self._console.append_message("Process rescuedPoints — completed.")
            msg_box = QMessageBox(self)
            msg_box.setWindowTitle("Process rescuedPoints")
            msg_box.setIcon(QMessageBox.Icon.Information)
            msg_box.setText("rescuedPoints refinements applied successfully.")
            msg_box.setInformativeText(f"Output file:\n{self._result.output_path}")
            open_btn = msg_box.addButton("Open File", QMessageBox.ButtonRole.ActionRole)
            msg_box.addButton("Close", QMessageBox.ButtonRole.RejectRole)
            msg_box.exec()
            if msg_box.clickedButton() == open_btn:
                self._on_open_output()
        else:
            QMessageBox.warning(
                self, "Process rescuedPoints",
                "Completed with errors — see the log panel for details.",
            )

    # ─────────────────────────────────────────────────────────────────────────
    # Sub-tool: Sync Equipment Names & Refs
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _on_sync_equip_names(self) -> None:
        """
        Entry point for the 'Sync Equipment Names & Refs' sub-tool. For use
        after the user has manually renamed/identified equipment directly in
        EquipList/rescuedEquip's 'dis' column (e.g. re-uploaded after editing
        in Excel) — propagates those names into every point sheet.
        """
        if not (self._result and self._result.output_path):
            QMessageBox.warning(
                self, "No Output Workbook",
                "Run the main processing first — there is no output workbook yet.",
            )
            return

        dialog = EquipSyncDialog(self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        options = dialog.options()
        flat_path = self._upload_flat.current_path()
        disc_path = self._upload_csv.current_path()
        chiller_path = self._upload_chiller_plant.current_path()

        self._console.append_message("Sync Equipment Names & Refs — running…")
        try:
            processor = EquipSyncProcessor(
                workbook_path=Path(self._result.output_path),
                flat_name_convention_path=flat_path,
                discovery_csv_path=disc_path,
                chiller_plant_reference_path=chiller_path,
            )
            success = processor.process(options)
        except Exception as exc:
            QMessageBox.critical(
                self, "Sync Equipment Names & Refs Failed",
                f"An error occurred while syncing equipment names:\n\n{exc}",
            )
            self._console.append_message(f"Sync Equipment Names & Refs failed: {exc}")
            return

        for msg in processor.messages:
            self._console.append_message(msg)

        if success:
            self._console.append_message("Sync Equipment Names & Refs — completed.")
            msg_box = QMessageBox(self)
            msg_box.setWindowTitle("Sync Equipment Names & Refs")
            msg_box.setIcon(QMessageBox.Icon.Information)
            msg_box.setText("Equipment names/references synced successfully.")
            msg_box.setInformativeText(f"Output file:\n{self._result.output_path}")
            open_btn = msg_box.addButton("Open File", QMessageBox.ButtonRole.ActionRole)
            msg_box.addButton("Close", QMessageBox.ButtonRole.RejectRole)
            msg_box.exec()
            if msg_box.clickedButton() == open_btn:
                self._on_open_output()
        else:
            QMessageBox.warning(
                self, "Sync Equipment Names & Refs",
                "Completed with errors — see the log panel for details.",
            )

    # ─────────────────────────────────────────────────────────────────────────
    # Sub-tool: AI-assist equipment matching
    # ─────────────────────────────────────────────────────────────────────────

    @Slot()
    def _on_open_ai_settings(self) -> None:
        AIConfigDialog(self._settings, self).exec()

    @Slot()
    def _on_ai_assist_equip_matching(self) -> None:
        """
        Entry point for the 'AI-assist equipment matching' sub-tool. Sends
        rescuedEquip rows the deterministic matcher couldn't resolve to
        Azure OpenAI and appends any suggestion to 'ReviewNotes' for manual
        review — equipment names are never renamed automatically.
        """
        if not (self._result and self._result.output_path):
            QMessageBox.warning(
                self, "No Output Workbook",
                "Run the main processing first — there is no output workbook yet.",
            )
            return

        ai_config = AIConfigDialog.load_config(self._settings)
        if not ai_config.is_complete():
            QMessageBox.warning(
                self, "AI Not Configured",
                "Set up Azure OpenAI first via the AI → AI Settings menu.",
            )
            return

        flat_path = self._upload_flat.current_path()
        memory_config = AIConfigDialog.load_memory_config(self._settings)
        self._console.append_message("AI-assist equipment matching — contacting Azure OpenAI…")
        try:
            processor = AIEquipMatcherProcessor(
                workbook_path=Path(self._result.output_path),
                flat_name_convention_path=flat_path,
                ai_config=ai_config,
                memory_config=memory_config,
            )
            success = processor.process()
        except AIEquipMatchError as exc:
            QMessageBox.critical(self, "AI-assist Failed", str(exc))
            self._console.append_message(f"AI-assist equipment matching failed: {exc}")
            return
        except Exception as exc:
            QMessageBox.critical(
                self, "AI-assist Failed",
                f"An error occurred while contacting Azure OpenAI:\n\n{exc}",
            )
            self._console.append_message(f"AI-assist equipment matching failed: {exc}")
            return

        for msg in processor.messages:
            self._console.append_message(msg)

        if success:
            QMessageBox.information(
                self, "AI-assist Equipment Matching",
                "Done — check the 'ReviewNotes' column in rescuedEquip.\n"
                "Suggestions are for review only; nothing was renamed automatically.",
            )
        else:
            QMessageBox.warning(
                self, "AI-assist Equipment Matching",
                "Completed with errors — see the log panel for details.",
            )

    # ─────────────────────────────────────────────────────────────────────────
    # Theme
    # ─────────────────────────────────────────────────────────────────────────

    def _toggle_theme(self) -> None:
        self._dark_mode = not self._dark_mode
        self._apply_theme()

    def _apply_theme(self) -> None:
        app = QApplication.instance()
        if app:
            app.setStyleSheet(DARK_THEME if self._dark_mode else LIGHT_THEME)
        lbl = "Switch to Light Theme" if self._dark_mode else "Switch to Dark Theme"
        self._theme_action.setText(lbl)
        self._settings.setValue("dark_mode", int(self._dark_mode))

    # ─────────────────────────────────────────────────────────────────────────
    # Settings persistence
    # ─────────────────────────────────────────────────────────────────────────

    def _restore_settings(self) -> None:
        self._dark_mode = bool(int(self._settings.value("dark_mode", 1)))
        last_out = self._settings.value("last_output", "")
        if last_out and Path(last_out).is_dir():
            self._out_edit.setText(last_out)

    def closeEvent(self, event) -> None:       # type: ignore[override]
        self._settings.setValue("last_output", self._out_edit.text())
        if self._worker and self._worker.isRunning():
            self._worker.quit()
            self._worker.wait(3000)
        super().closeEvent(event)

    # ─────────────────────────────────────────────────────────────────────────
    # About dialog
    # ─────────────────────────────────────────────────────────────────────────

    def _show_about(self) -> None:
        QMessageBox.about(
            self,
            "About Haystack Workbook Validator",
            "<b>Haystack Workbook Validator  v1.0.0</b><br><br>"
            "Validates and corrects Project Haystack workbooks using<br>"
            "Discovery CSV data and reference master files.<br><br>"
            "<b>Features</b><br>"
            "• Duplicate point detection<br>"
            "• Automatic fullTagSet correction<br>"
            "• Unmapped point rescue<br>"
            "• Missing equipment rescue<br>"
            "• Equipment fullTagSet generation<br>"
            "• Colour-coded Excel output<br><br>"
            "© 2024 Trane Technologies",
        )
