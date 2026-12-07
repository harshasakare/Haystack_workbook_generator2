"""
styles.py — Qt stylesheet strings for the dark and light application themes.

Apply via: QApplication.instance().setStyleSheet(DARK_THEME)
"""

DARK_THEME: str = """
/* ── Base ── */
QMainWindow, QDialog, QWidget {
    background-color: #1e1e2e;
    color: #cdd6f4;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
    font-size: 10pt;
}

/* ── Group boxes ── */
QGroupBox {
    border: 1px solid #45475a;
    border-radius: 8px;
    margin-top: 12px;
    padding-top: 14px;
    font-weight: bold;
    color: #89b4fa;
}
QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    padding: 0 8px;
    color: #89b4fa;
    font-size: 10pt;
}

/* ── Tab Widget ── */
QTabWidget::pane {
    border: 1px solid #45475a;
    border-radius: 8px;
    background-color: #181825;
    padding: 4px;
}
QTabBar::tab {
    background-color: #313244;
    color: #a6adc8;
    border: 1px solid #45475a;
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    padding: 8px 16px;
    margin-right: 4px;
    font-weight: bold;
}
QTabBar::tab:selected {
    background-color: #181825;
    color: #89b4fa;
    border-color: #89b4fa;
    border-bottom: 2px solid #89b4fa;
}
QTabBar::tab:hover:!selected {
    background-color: #45475a;
    color: #cdd6f4;
}

/* ── Buttons ── */
QPushButton {
    background-color: #313244;
    color: #cdd6f4;
    border: 1px solid #45475a;
    border-radius: 6px;
    padding: 5px 14px;
    font-weight: bold;
}
QPushButton:hover  { background-color: #45475a; border-color: #89b4fa; }
QPushButton:pressed { background-color: #89b4fa; color: #1e1e2e; }
QPushButton:disabled { background-color: #282838; color: #585b70; border-color: #313244; }

QPushButton#startBtn {
    background-color: #a6e3a1;
    color: #1e1e2e;
    font-size: 11pt;
    padding: 8px 28px;
    border: none;
    border-radius: 8px;
}
QPushButton#startBtn:hover   { background-color: #94e2d5; }
QPushButton#startBtn:pressed { background-color: #6fcf97; }
QPushButton#startBtn:disabled { background-color: #313244; color: #585b70; border: 1px solid #45475a; }

QPushButton#exportBtn {
    background-color: #89b4fa;
    color: #1e1e2e;
    font-size: 11pt;
    padding: 8px 28px;
    border: none;
    border-radius: 8px;
}
QPushButton#exportBtn:hover   { background-color: #b4befe; }
QPushButton#exportBtn:pressed { background-color: #7287fd; }
QPushButton#exportBtn:disabled { background-color: #313244; color: #585b70; border: 1px solid #45475a; }

QPushButton#reviewBtn {
    background-color: #f9e2af;
    color: #1e1e2e;
    font-size: 10.5pt;
    padding: 7px 20px;
    border: none;
    border-radius: 6px;
    font-weight: bold;
}
QPushButton#reviewBtn:hover   { background-color: #f9e2af; filter: brightness(1.1); }
QPushButton#reviewBtn:pressed { background-color: #fab387; }
QPushButton#reviewBtn:disabled { background-color: #313244; color: #585b70; border: 1px solid #45475a; }

QPushButton#headerBtn {
    background-color: #313244;
    color: #89b4fa;
    border: 1px solid #89b4fa;
    border-radius: 6px;
    padding: 4px 10px;
    font-size: 9pt;
}
QPushButton#headerBtn:hover { background-color: #89b4fa; color: #1e1e2e; }

/* ── Text areas & Inputs ── */
QTextEdit, QTextBrowser {
    background-color: #11111b;
    color: #cdd6f4;
    border: 1px solid #45475a;
    border-radius: 6px;
    font-family: Consolas, "Courier New", monospace;
    font-size: 9pt;
    selection-background-color: #313244;
}

QLineEdit {
    background-color: #313244;
    color: #cdd6f4;
    border: 1px solid #45475a;
    border-radius: 5px;
    padding: 5px 8px;
}
QLineEdit:focus { border-color: #89b4fa; }

QComboBox {
    background-color: #313244;
    color: #cdd6f4;
    border: 1px solid #45475a;
    border-radius: 5px;
    padding: 4px 10px;
}
QComboBox:hover { border-color: #89b4fa; }
QComboBox::drop-down { border: none; width: 20px; }
QComboBox QAbstractItemView {
    background-color: #1e1e2e;
    color: #cdd6f4;
    selection-background-color: #313244;
    selection-color: #89b4fa;
    border: 1px solid #45475a;
}

/* ── Progress bar ── */
QProgressBar {
    background-color: #313244;
    border: 1px solid #45475a;
    border-radius: 7px;
    text-align: center;
    color: #cdd6f4;
    height: 22px;
    font-weight: bold;
}
QProgressBar::chunk {
    background-color: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 #89b4fa, stop:1 #a6e3a1);
    border-radius: 6px;
}

/* ── Labels ── */
QLabel               { color: #cdd6f4; }
QLabel#sectionLabel  { font-size: 10pt; font-weight: bold; color: #89b4fa; }
QLabel#fileLabel     { color: #a6e3a1; font-size: 9pt; }
QLabel#statusLabel   { color: #fab387; font-size: 9pt; }
QLabel#bannerTitle   { font-size: 14pt; font-weight: bold; color: #89b4fa; }
QLabel#bannerSubtitle { font-size: 9pt; color: #a6adc8; }

/* ── Checkboxes ── */
QCheckBox { color: #cdd6f4; spacing: 8px; }
QCheckBox::indicator {
    width: 16px; height: 16px;
    border: 1px solid #45475a;
    border-radius: 3px;
    background: #313244;
}
QCheckBox::indicator:checked  { background-color: #89b4fa; }
QCheckBox::indicator:hover    { border-color: #89b4fa; }

/* ── Scroll bars ── */
QScrollBar:vertical {
    background: #1e1e2e; width: 8px; border-radius: 4px;
}
QScrollBar::handle:vertical {
    background: #45475a; border-radius: 4px; min-height: 20px;
}
QScrollBar::handle:vertical:hover { background: #585b70; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }

/* ── Tree & Tables ── */
QTreeWidget {
    background-color: #181825;
    color: #cdd6f4;
    border: 1px solid #45475a;
    border-radius: 6px;
    padding: 4px;
}
QTreeWidget::item {
    padding: 6px 8px;
    border-radius: 4px;
}
QTreeWidget::item:selected {
    background-color: #313244;
    color: #89b4fa;
    font-weight: bold;
}
QTreeWidget::item:hover:!selected {
    background-color: #24253a;
}

QTableWidget {
    background-color: #11111b;
    color: #cdd6f4;
    gridline-color: #313244;
    border: 1px solid #45475a;
    border-radius: 6px;
    alternate-background-color: #181825;
}
QTableWidget::item:selected { background-color: #313244; color: #89b4fa; }
QHeaderView::section {
    background-color: #313244;
    color: #89b4fa;
    border: 1px solid #45475a;
    padding: 5px;
    font-weight: bold;
}

/* ── Splitter ── */
QSplitter::handle {
    background-color: #313244;
}
QSplitter::handle:horizontal {
    background-color: #45475a;
    width: 6px;
    margin: 2px 1px;
    border-radius: 3px;
}
QSplitter::handle:horizontal:hover {
    background-color: #89b4fa;
}

/* ── Menu bar ── */
QMenuBar {
    background-color: #181825;
    color: #cdd6f4;
    border-bottom: 1px solid #313244;
}
QMenuBar::item:selected { background-color: #313244; }
QMenu {
    background-color: #1e1e2e;
    color: #cdd6f4;
    border: 1px solid #45475a;
}
QMenu::item:selected { background-color: #313244; }

/* ── Tooltip ── */
QToolTip {
    background-color: #313244; color: #cdd6f4;
    border: 1px solid #89b4fa; border-radius: 4px;
    padding: 5px 8px;
    font-size: 9pt;
}

/* ── Status bar ── */
QStatusBar { background-color: #181825; color: #a6adc8; border-top: 1px solid #313244; }
"""

LIGHT_THEME: str = """
QMainWindow, QDialog, QWidget {
    background-color: #f5f7fa;
    color: #2d3436;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
    font-size: 10pt;
}
QGroupBox {
    border: 1px solid #c0ccd8;
    border-radius: 8px;
    margin-top: 12px;
    padding-top: 14px;
    font-weight: bold;
    color: #1565c0;
}
QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    padding: 0 8px;
    color: #1565c0;
}
QTabWidget::pane {
    border: 1px solid #c0ccd8;
    border-radius: 8px;
    background-color: #ffffff;
    padding: 4px;
}
QTabBar::tab {
    background-color: #e3eaf4;
    color: #546e7a;
    border: 1px solid #b0bec5;
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    padding: 8px 16px;
    margin-right: 4px;
    font-weight: bold;
}
QTabBar::tab:selected {
    background-color: #ffffff;
    color: #1565c0;
    border-color: #1565c0;
    border-bottom: 2px solid #1565c0;
}
QTabBar::tab:hover:!selected {
    background-color: #d1dbe8;
}
QPushButton {
    background-color: #e3eaf4;
    color: #2d3436;
    border: 1px solid #b0bec5;
    border-radius: 6px;
    padding: 5px 14px;
    font-weight: bold;
}
QPushButton:hover  { background-color: #bbdefb; border-color: #1565c0; }
QPushButton:pressed { background-color: #1565c0; color: #ffffff; }
QPushButton:disabled { background-color: #eceff1; color: #90a4ae; border-color: #cfd8dc; }

QPushButton#startBtn {
    background-color: #4caf50; color: #ffffff;
    font-size: 11pt; padding: 8px 28px; border: none; border-radius: 8px;
}
QPushButton#startBtn:hover   { background-color: #388e3c; }
QPushButton#startBtn:disabled { background-color: #eceff1; color: #90a4ae; border: 1px solid #cfd8dc; }

QPushButton#exportBtn {
    background-color: #1565c0; color: #ffffff;
    font-size: 11pt; padding: 8px 28px; border: none; border-radius: 8px;
}
QPushButton#exportBtn:hover   { background-color: #0d47a1; }
QPushButton#exportBtn:disabled { background-color: #eceff1; color: #90a4ae; border: 1px solid #cfd8dc; }

QPushButton#headerBtn {
    background-color: #e3eaf4;
    color: #1565c0;
    border: 1px solid #1565c0;
    border-radius: 6px;
    padding: 4px 10px;
    font-size: 9pt;
}
QPushButton#headerBtn:hover { background-color: #1565c0; color: #ffffff; }

QTextEdit, QTextBrowser {
    background-color: #ffffff; color: #2d3436;
    border: 1px solid #b0bec5; border-radius: 6px;
    font-family: Consolas, "Courier New", monospace; font-size: 9pt;
}
QLineEdit {
    background-color: #ffffff; color: #2d3436;
    border: 1px solid #b0bec5; border-radius: 5px; padding: 5px 8px;
}
QLineEdit:focus { border-color: #1565c0; }
QComboBox {
    background-color: #ffffff;
    color: #2d3436;
    border: 1px solid #b0bec5;
    border-radius: 5px;
    padding: 4px 10px;
}
QComboBox:hover { border-color: #1565c0; }
QProgressBar {
    background-color: #e3eaf4; border: 1px solid #b0bec5;
    border-radius: 7px; text-align: center; color: #2d3436;
    height: 22px; font-weight: bold;
}
QProgressBar::chunk {
    background-color: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 #1565c0, stop:1 #4caf50);
    border-radius: 6px;
}
QLabel { color: #2d3436; }
QLabel#sectionLabel { color: #1565c0; font-weight: bold; }
QLabel#fileLabel    { color: #2e7d32; font-size: 9pt; }
QLabel#bannerTitle   { font-size: 14pt; font-weight: bold; color: #1565c0; }
QLabel#bannerSubtitle { font-size: 9pt; color: #546e7a; }
QCheckBox { color: #2d3436; spacing: 8px; }
QCheckBox::indicator { width: 16px; height: 16px; border: 1px solid #b0bec5; border-radius: 3px; background: #fff; }
QCheckBox::indicator:checked { background-color: #1565c0; }
QScrollBar:vertical { background: #f5f7fa; width: 8px; border-radius: 4px; }
QScrollBar::handle:vertical { background: #b0bec5; border-radius: 4px; min-height: 20px; }
QTreeWidget {
    background-color: #ffffff;
    color: #2d3436;
    border: 1px solid #b0bec5;
    border-radius: 6px;
    padding: 4px;
}
QTreeWidget::item {
    padding: 6px 8px;
    border-radius: 4px;
}
QTreeWidget::item:selected {
    background-color: #e3f2fd;
    color: #1565c0;
    font-weight: bold;
}
QTreeWidget::item:hover:!selected {
    background-color: #f0f4f8;
}
QTableWidget { background-color: #ffffff; color: #2d3436; gridline-color: #e0e0e0; border: 1px solid #b0bec5; border-radius: 6px; }
QTableWidget::item:selected { background-color: #bbdefb; color: #1565c0; }
QHeaderView::section { background-color: #e3f2fd; color: #1565c0; border: 1px solid #b0bec5; padding: 5px; font-weight: bold; }
/* ── Splitter ── */
QSplitter::handle {
    background-color: #cfd8dc;
}
QSplitter::handle:horizontal {
    background-color: #b0bec5;
    width: 6px;
    margin: 2px 1px;
    border-radius: 3px;
}
QSplitter::handle:horizontal:hover {
    background-color: #1565c0;
}
QMenuBar { background-color: #e3eaf4; color: #2d3436; border-bottom: 1px solid #b0bec5; }
QMenuBar::item:selected { background-color: #bbdefb; }
QMenu { background-color: #ffffff; color: #2d3436; border: 1px solid #b0bec5; }
QMenu::item:selected { background-color: #e3f2fd; }
QToolTip { background-color: #ffffff; color: #2d3436; border: 1px solid #1565c0; border-radius: 4px; padding: 5px 8px; font-size: 9pt; }
QStatusBar { background-color: #e3eaf4; color: #546e7a; border-top: 1px solid #b0bec5; }
"""
