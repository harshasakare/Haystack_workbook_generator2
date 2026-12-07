"""
file_upload_widget.py — A drag-and-drop capable file selection card.

Each card is bound to one file type (CSV or XLSX).  The user can either
click "Browse…" to open a file dialog or drag a file from Explorer directly
onto the card.  When a file is accepted, the ``file_selected`` signal is
emitted with the absolute path string (empty string when cleared).
"""
from __future__ import annotations

from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import (
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)


class FileUploadWidget(QWidget):
    """
    Card-style widget for selecting a single file via drag-and-drop
    or a "Browse…" button with file metadata display and visual feedback.

    Parameters
    ----------
    label:
        Human-readable name shown above the drop zone (e.g. "Discovery CSV").
    file_filter:
        Qt file-dialog filter string (e.g. "CSV Files (*.csv);;All Files (*.*)").
    description:
        Optional secondary description explaining what this file provides.
    """

    file_selected = Signal(str)   # emits absolute path, or "" when cleared

    def __init__(
        self,
        label: str,
        file_filter: str = "All Files (*.*)",
        description: str = "",
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self._label       = label
        self._filter      = file_filter
        self._description = description
        self._current:    Optional[Path] = None

        self.setAcceptDrops(True)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        self._build_ui()

    # ─────────────────────────────────────────────────────────────────────────
    # UI construction
    # ─────────────────────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(3)

        # Header with title & optional description
        title = QLabel(self._label)
        title.setObjectName("sectionLabel")
        outer.addWidget(title)

        if self._description:
            # Description goes on its own wrapped line so it never squeezes
            # the title or forces the panel wider than the viewport.
            desc_lbl = QLabel(self._description)
            desc_lbl.setWordWrap(True)
            desc_lbl.setStyleSheet("color: #a6adc8; font-size: 8.5pt; font-style: italic;")
            desc_lbl.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
            outer.addWidget(desc_lbl)

        # Drop-zone frame
        self._drop_frame = QWidget()
        self._drop_frame.setObjectName("dropFrame")
        self._drop_frame.setMinimumHeight(44)
        self._update_drop_frame_style(active=False)

        frame_layout = QHBoxLayout(self._drop_frame)
        frame_layout.setContentsMargins(10, 6, 10, 6)
        frame_layout.setSpacing(8)

        self._file_lbl = QLabel("Drop file here  or  click Browse")
        self._file_lbl.setObjectName("fileLabel")
        self._file_lbl.setAlignment(
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
        )
        self._file_lbl.setWordWrap(True)
        # Ignored horizontal policy: label takes leftover space and wraps,
        # never forcing the panel wider.
        self._file_lbl.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self._file_lbl.setMinimumWidth(80)

        self._browse_btn = QPushButton("Browse…")
        self._browse_btn.setFixedWidth(88)
        self._browse_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._browse_btn.setToolTip(f"Select {self._label}")
        self._browse_btn.clicked.connect(self._on_browse)

        self._clear_btn = QPushButton("✕")
        self._clear_btn.setFixedWidth(30)
        self._clear_btn.setFixedHeight(28)
        self._clear_btn.setToolTip("Clear selection")
        self._clear_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._clear_btn.setVisible(False)
        self._clear_btn.clicked.connect(self._on_clear)

        frame_layout.addWidget(self._file_lbl, 1)
        frame_layout.addWidget(self._browse_btn)
        frame_layout.addWidget(self._clear_btn)

        outer.addWidget(self._drop_frame)

    def _update_drop_frame_style(self, active: bool) -> None:
        border_color = "#a6e3a1" if active else "#45475a"
        self._drop_frame.setStyleSheet(f"""
            QWidget#dropFrame {{
                border: 2px dashed {border_color};
                border-radius: 8px;
                background: transparent;
            }}
        """)

    # ─────────────────────────────────────────────────────────────────────────
    # Public API
    # ─────────────────────────────────────────────────────────────────────────

    def current_path(self) -> Optional[Path]:
        """Return the currently selected Path, or None."""
        return self._current

    def is_set(self) -> bool:
        """Return True when a valid file has been selected."""
        return self._current is not None and self._current.exists()

    def set_path(self, path_str: str) -> None:
        """Programmatically set the file path (used by drag-and-drop and browse)."""
        p = Path(path_str)
        if p.is_file():
            self._current = p
            size_bytes = p.stat().st_size
            if size_bytes >= 1024 * 1024:
                size_str = f"{size_bytes / (1024 * 1024):.1f} MB"
            elif size_bytes >= 1024:
                size_str = f"{size_bytes / 1024:.1f} KB"
            else:
                size_str = f"{size_bytes} bytes"
            self._file_lbl.setText(f"<b>{p.name}</b> <span style='color:#a6e3a1;'>({size_str})</span>")
            self._file_lbl.setToolTip(f"Path: {p}\nSize: {size_str}")
            self._clear_btn.setVisible(True)
            self._update_drop_frame_style(active=True)
            self.file_selected.emit(str(p))

    # ─────────────────────────────────────────────────────────────────────────
    # Drag-and-drop
    # ─────────────────────────────────────────────────────────────────────────

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            local = event.mimeData().urls()[0].toLocalFile()
            if self._is_acceptable(local):
                event.acceptProposedAction()
                return
        event.ignore()

    def dragLeaveEvent(self, event) -> None:       # type: ignore[override]
        if not self._current:
            self._update_drop_frame_style(active=False)

    def dropEvent(self, event: QDropEvent) -> None:
        urls = event.mimeData().urls()
        if urls:
            self.set_path(urls[0].toLocalFile())

    def _is_acceptable(self, path: str) -> bool:
        """Check whether the dragged file extension matches the expected type."""
        p = path.lower()
        if "xlsx" in self._filter.lower() or "xls" in self._filter.lower():
            return p.endswith((".xlsx", ".xls"))
        if "csv" in self._filter.lower():
            return p.endswith(".csv")
        return True

    # ─────────────────────────────────────────────────────────────────────────
    # Browse / clear
    # ─────────────────────────────────────────────────────────────────────────

    def _on_browse(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, f"Select {self._label}", "", self._filter
        )
        if path:
            self.set_path(path)

    def _on_clear(self) -> None:
        self._current = None
        self._file_lbl.setText("Drop file here  or  click Browse")
        self._file_lbl.setToolTip("")
        self._clear_btn.setVisible(False)
        self._update_drop_frame_style(active=False)
        self.file_selected.emit("")
