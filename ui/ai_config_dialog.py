"""
ai_config_dialog.py — Modal dialog for entering Azure OpenAI connection
details used by the optional 'AI-assist equipment matching' sub-tool.

Values are persisted via QSettings (same org/app scope as MainWindow) —
never written to a repo file — so they survive across app restarts on the
same machine only.
"""
from __future__ import annotations

from typing import Optional

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QLabel,
    QLineEdit,
    QVBoxLayout,
    QWidget,
)

from services.ai_equip_matching_service import AzureOpenAIConfig
from services.mcp_memory_service import MCPMemoryConfig

_SETTINGS_GROUP = "AzureOpenAI"
_MCP_SETTINGS_GROUP = "MCPMemory"


class AIConfigDialog(QDialog):
    """Lets the user enter/update Azure OpenAI connection details."""

    def __init__(self, settings: QSettings, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._settings = settings
        self.setWindowTitle("AI Settings — Azure OpenAI")
        self.setMinimumWidth(440)

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel(
            "Used only by 'AI-assist equipment matching' — suggestions are "
            "always written for manual review, never auto-applied."
        ))

        form = QFormLayout()
        self._endpoint = QLineEdit()
        self._endpoint.setPlaceholderText("https://<resource>.openai.azure.com")
        self._api_key = QLineEdit()
        self._api_key.setEchoMode(QLineEdit.EchoMode.Password)
        self._deployment = QLineEdit()
        self._deployment.setPlaceholderText("e.g. gpt-4o-mini")
        self._api_version = QLineEdit()

        form.addRow("Endpoint:", self._endpoint)
        form.addRow("API Key:", self._api_key)
        form.addRow("Deployment name:", self._deployment)
        form.addRow("API version:", self._api_version)
        layout.addLayout(form)

        layout.addWidget(QLabel(
            "\nPersistent memory (optional) — remembers equipment matches you've\n"
            "already confirmed (by renaming equipment to a suggested code), so\n"
            "future runs skip asking AI about the same equipment again. Requires\n"
            "the 'mcp' Python package and Node.js/npx installed to run the\n"
            "MCP memory server (@modelcontextprotocol/server-memory)."
        ))
        self._memory_enabled = QCheckBox("Enable persistent memory (MCP)")
        layout.addWidget(self._memory_enabled)
        memory_form = QFormLayout()
        self._memory_file_path = QLineEdit()
        self._memory_file_path.setPlaceholderText("Optional — blank uses the server's default location")
        memory_form.addRow("Memory file path:", self._memory_file_path)
        layout.addLayout(memory_form)

        self._load()

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self._on_save)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _load(self) -> None:
        self._settings.beginGroup(_SETTINGS_GROUP)
        self._endpoint.setText(self._settings.value("endpoint", "", str))
        self._api_key.setText(self._settings.value("api_key", "", str))
        self._deployment.setText(self._settings.value("deployment", "", str))
        self._api_version.setText(
            self._settings.value("api_version", "2024-08-01-preview", str)
        )
        self._settings.endGroup()

        self._settings.beginGroup(_MCP_SETTINGS_GROUP)
        self._memory_enabled.setChecked(bool(int(self._settings.value("enabled", 0, int))))
        self._memory_file_path.setText(self._settings.value("memory_file_path", "", str))
        self._settings.endGroup()

    def _on_save(self) -> None:
        self._settings.beginGroup(_SETTINGS_GROUP)
        self._settings.setValue("endpoint", self._endpoint.text().strip())
        self._settings.setValue("api_key", self._api_key.text().strip())
        self._settings.setValue("deployment", self._deployment.text().strip())
        self._settings.setValue("api_version", self._api_version.text().strip())
        self._settings.endGroup()

        self._settings.beginGroup(_MCP_SETTINGS_GROUP)
        self._settings.setValue("enabled", int(self._memory_enabled.isChecked()))
        self._settings.setValue("memory_file_path", self._memory_file_path.text().strip())
        self._settings.endGroup()
        self.accept()

    @staticmethod
    def load_config(settings: QSettings) -> AzureOpenAIConfig:
        """Read the persisted config without opening the dialog."""
        settings.beginGroup(_SETTINGS_GROUP)
        config = AzureOpenAIConfig(
            endpoint=settings.value("endpoint", "", str),
            api_key=settings.value("api_key", "", str),
            deployment=settings.value("deployment", "", str),
            api_version=settings.value("api_version", "2024-08-01-preview", str),
        )
        settings.endGroup()
        return config

    @staticmethod
    def load_memory_config(settings: QSettings) -> MCPMemoryConfig:
        """Read the persisted MCP memory config without opening the dialog."""
        settings.beginGroup(_MCP_SETTINGS_GROUP)
        config = MCPMemoryConfig(
            enabled=bool(int(settings.value("enabled", 0, int))),
            memory_file_path=settings.value("memory_file_path", "", str),
        )
        settings.endGroup()
        return config
