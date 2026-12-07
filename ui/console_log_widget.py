"""
console_log_widget.py — Scrolling, colour-coded log panel with live filtering,
severity statistics, and export capabilities.
"""
from __future__ import annotations

from datetime import datetime
from typing import List, Optional, Tuple

from PySide6.QtCore import Qt, Slot
from PySide6.QtGui import QColor, QTextCharFormat, QTextCursor, QGuiApplication
from PySide6.QtWidgets import (
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)


class ConsoleLogWidget(QWidget):
    """
    Read-only, auto-scrolling log panel with live search, level filtering,
    and line statistics.
    """

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._entries: List[Tuple[str, str, QColor]] = []  # (timestamped_line, raw_msg, colour)
        self._warn_count: int = 0
        self._err_count: int = 0
        self._build_ui()

    # ─────────────────────────────────────────────────────────────────────────
    # UI construction
    # ─────────────────────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        # ── Toolbar ──────────────────────────────────────────────────────────
        toolbar = QHBoxLayout()
        toolbar.setSpacing(6)

        self._filter_edit = QLineEdit()
        self._filter_edit.setPlaceholderText("🔍 Filter logs…")
        self._filter_edit.setClearButtonEnabled(True)
        self._filter_edit.textChanged.connect(self._apply_filter)

        self._level_combo = QComboBox()
        self._level_combo.addItems(["All Levels", "Info only", "Warnings", "Errors"])
        self._level_combo.currentIndexChanged.connect(self._apply_filter)

        self._stats_lbl = QLabel("0 lines")
        self._stats_lbl.setStyleSheet("color: #a6adc8; font-size: 8.5pt;")

        self._copy_btn = QPushButton("Copy")
        self._copy_btn.setFixedWidth(60)
        self._copy_btn.setToolTip("Copy log contents to clipboard")
        self._copy_btn.clicked.connect(self._on_copy)

        self._clear_btn = QPushButton("Clear")
        self._clear_btn.setFixedWidth(60)
        self._clear_btn.setToolTip("Clear the log panel")
        self._clear_btn.clicked.connect(self.clear)

        self._save_btn = QPushButton("Save Log")
        self._save_btn.setFixedWidth(75)
        self._save_btn.setToolTip("Save log to a text file")
        self._save_btn.clicked.connect(self._on_save)

        toolbar.addWidget(self._filter_edit, 1)
        toolbar.addWidget(self._level_combo)
        toolbar.addWidget(self._stats_lbl)
        toolbar.addWidget(self._copy_btn)
        toolbar.addWidget(self._clear_btn)
        toolbar.addWidget(self._save_btn)

        # ── Text area ─────────────────────────────────────────────────────────
        self._text = QTextEdit()
        self._text.setReadOnly(True)
        self._text.setLineWrapMode(QTextEdit.LineWrapMode.NoWrap)
        self._text.setMinimumHeight(180)

        layout.addLayout(toolbar)
        layout.addWidget(self._text)

    # ─────────────────────────────────────────────────────────────────────────
    # Public API
    # ─────────────────────────────────────────────────────────────────────────

    @Slot(str)
    def append_message(self, msg: str) -> None:
        """
        Append *msg* to the log with an HH:MM:SS timestamp prefix.
        Called from the Qt main thread.
        """
        ts   = datetime.now().strftime("%H:%M:%S")
        line = f"[{ts}]  {msg}"
        color = self._colour_for(msg)

        if "warn" in msg.lower():
            self._warn_count += 1
        elif any(k in msg.lower() for k in ("error", "failed", "exception", "critical")):
            self._err_count += 1

        self._entries.append((line, msg, color))
        self._update_stats_label()

        if self._matches_filter(line, msg):
            cursor = self._text.textCursor()
            cursor.movePosition(QTextCursor.MoveOperation.End)
            fmt = QTextCharFormat()
            fmt.setForeground(color)
            cursor.setCharFormat(fmt)
            cursor.insertText(line + "\n")
            self._text.ensureCursorVisible()

    def clear(self) -> None:
        """Clear all log text and reset counters."""
        self._text.clear()
        self._entries.clear()
        self._warn_count = 0
        self._err_count = 0
        self._update_stats_label()

    def full_text(self) -> str:
        """Return all log text as a plain string."""
        return "\n".join(e[0] for e in self._entries)

    # ─────────────────────────────────────────────────────────────────────────
    # Filtering & Stats
    # ─────────────────────────────────────────────────────────────────────────

    def _matches_filter(self, line: str, raw_msg: str) -> bool:
        search_text = self._filter_edit.text().strip().lower()
        if search_text and (search_text not in line.lower() and search_text not in raw_msg.lower()):
            return False

        lvl_idx = self._level_combo.currentIndex()
        lower = raw_msg.lower()
        is_err  = any(k in lower for k in ("error", "failed", "exception", "critical"))
        is_warn = any(k in lower for k in ("warning", "warn"))

        if lvl_idx == 1 and (is_err or is_warn):  # Info only
            return False
        if lvl_idx == 2 and not is_warn:          # Warnings only
            return False
        if lvl_idx == 3 and not is_err:           # Errors only
            return False

        return True

    def _apply_filter(self) -> None:
        self._text.clear()
        cursor = self._text.textCursor()
        for line, raw_msg, color in self._entries:
            if self._matches_filter(line, raw_msg):
                fmt = QTextCharFormat()
                fmt.setForeground(color)
                cursor.setCharFormat(fmt)
                cursor.insertText(line + "\n")
        self._text.ensureCursorVisible()

    def _update_stats_label(self) -> None:
        total = len(self._entries)
        txt = f"{total} lines"
        if self._warn_count or self._err_count:
            txt += f"  (⚠️ {self._warn_count}  ❌ {self._err_count})"
        self._stats_lbl.setText(txt)

    def _on_copy(self) -> None:
        clipboard = QGuiApplication.clipboard()
        if clipboard:
            clipboard.setText(self._text.toPlainText())

    def _on_save(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self, "Save Log", "haystack_validator_log.txt", "Text Files (*.txt);;All Files (*.*)"
        )
        if path:
            with open(path, "w", encoding="utf-8") as f:
                f.write(self.full_text())

    # ─────────────────────────────────────────────────────────────────────────
    # Colour logic
    # ─────────────────────────────────────────────────────────────────────────

    @staticmethod
    def _colour_for(msg: str) -> QColor:
        lower = msg.lower()
        if any(k in lower for k in ("error", "failed", "exception", "critical")):
            return QColor("#f38ba8")   # red
        if any(k in lower for k in ("warning", "warn")):
            return QColor("#fab387")   # orange
        if any(k in lower for k in ("complete", "saved", "success", "done", "ready")):
            return QColor("#a6e3a1")   # green
        return QColor("#89b4fa")       # default blue
        return QColor("#89b4fa")       # blue-grey default

    # ─────────────────────────────────────────────────────────────────────────
    # Save
    # ─────────────────────────────────────────────────────────────────────────

    def _on_save(self) -> None:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Save Log File",
            f"haystack_log_{stamp}.txt",
            "Text Files (*.txt);;All Files (*.*)",
        )
        if path:
            try:
                with open(path, "w", encoding="utf-8") as fh:
                    fh.write(self._text.toPlainText())
            except OSError as exc:
                from PySide6.QtWidgets import QMessageBox
                QMessageBox.warning(
                    self, "Save Failed", f"Could not save log:\n{exc}"
                )
