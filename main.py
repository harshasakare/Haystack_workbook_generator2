"""
main.py — Application entry point.

Run with:
    python main.py

Or after building with PyInstaller:
    HaystackValidator.exe
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

# ── Ensure the project root is always on sys.path ────────────────────────────
ROOT_DIR = Path(__file__).resolve().parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

# ── Qt high-DPI flags (must be set BEFORE QApplication is created) ────────────
os.environ.setdefault("QT_ENABLE_HIGHDPI_SCALING", "1")
os.environ.setdefault("QT_AUTO_SCREEN_SCALE_FACTOR", "1")

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import QApplication

from ui.main_window import MainWindow
from utils.logger import AppLogger


def main() -> None:
    """Create the QApplication, apply global settings, and show the main window."""
    app = QApplication(sys.argv)
    app.setApplicationName("Haystack Workbook Validator")
    app.setApplicationDisplayName("Haystack Workbook Validator")
    app.setApplicationVersion("1.0.0")
    app.setOrganizationName("Trane Technologies")
    app.setOrganizationDomain("tranetechnologies.com")
    app.setAttribute(Qt.ApplicationAttribute.AA_UseHighDpiPixmaps, True)

    # Default application font
    font = QFont("Arial", 10)
    app.setFont(font)

    # Initialise logging before the window is created so that any
    # startup messages are captured in the log file.
    logger = AppLogger.get_logger("main")
    logger.info("Haystack Workbook Validator v1.0.0 — starting up")

    window = MainWindow()
    window.show()

    exit_code = app.exec()
    logger.info(f"Application exiting (code {exit_code})")
    sys.exit(exit_code)


if __name__ == "__main__":
    main()