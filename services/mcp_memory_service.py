"""
mcp_memory_service.py — Optional, opt-in MCP (Model Context Protocol) client
that persists confirmed equipment-name -> BB Equip Abbreviation matches in an
MCP "memory" knowledge-graph server, so 'AI-assist equipment matching' never
has to re-ask about equipment it has already resolved on a previous run.

Design constraints (mirrors ai_equip_matching_service.py):
  * Only ever populated from a HUMAN-confirmed match (see
    AIEquipMatcherProcessor's confirmation detection) — never seeded from a
    raw, unreviewed AI suggestion, keeping the "never auto-trust AI" rule
    intact across runs.
  * The ``mcp`` package (and, for the default server, Node.js/npx to launch
    ``@modelcontextprotocol/server-memory``) is imported/launched lazily so
    the rest of the app works with neither installed.
  * Any connection/tool failure raises ``MCPMemoryError``, which callers
    treat as "memory unavailable this run" — never a fatal error.
"""
from __future__ import annotations

import logging
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

logger = logging.getLogger("MCPMemoryService")

_ENTITY_TYPE = "equip_match"
_KEY_PREFIX = "equip_match::"


@dataclass
class MCPMemoryConfig:
    """Launch details for the MCP memory server."""
    enabled: bool = False
    command: str = "npx"
    args: List[str] = field(default_factory=lambda: ["-y", "@modelcontextprotocol/server-memory"])
    memory_file_path: str = ""  # optional — blank uses the server's own default location

    def is_usable(self) -> bool:
        return self.enabled and bool(self.command)


class MCPMemoryError(RuntimeError):
    """Raised for MCP configuration/connection/tool-call failures — always caught by the caller."""


def _key_for(equipment_type: str, equipment_name: str) -> str:
    """
    Normalized memory-entity key. ``equipment_type`` is the generalizable
    signal (mirrors TagBuilder.match_equip_abbreviation's own type-first
    preference) and is used whenever present; the raw name is only used as
    a fallback when type is blank.
    """
    basis = (equipment_type or equipment_name or "").strip().lower()
    basis = "".join(ch for ch in basis if ch.isalnum())
    return f"{_KEY_PREFIX}{basis}"


class EquipMatchMemory:
    """Looks up / remembers confirmed equipment -> BB Equip Abbreviation matches
    via an MCP memory (knowledge-graph) server, reached over stdio."""

    def __init__(self, config: MCPMemoryConfig) -> None:
        if not config.is_usable():
            raise MCPMemoryError("MCP memory is not enabled (AI Settings).")
        self._config = config

    def _server_params(self):
        try:
            from mcp import StdioServerParameters
        except ImportError as exc:
            raise MCPMemoryError(
                "The 'mcp' package is not installed. Run: pip install mcp"
            ) from exc
        env = {"MEMORY_FILE_PATH": self._config.memory_file_path} if self._config.memory_file_path else None
        return StdioServerParameters(command=self._config.command, args=list(self._config.args), env=env)

    def lookup_many(self, items: List[Dict[str, str]]) -> Dict[int, str]:
        """
        *items* — ``[{"index": 0, "name": "...", "equipment_type": "..."}, ...]``
        Returns ``{index: abbreviation}`` only for items with a previously
        remembered confirmed match; everything else is simply omitted.
        """
        if not items:
            return {}
        try:
            import anyio
        except ImportError as exc:
            raise MCPMemoryError("The 'mcp' package is not installed. Run: pip install mcp") from exc
        try:
            return anyio.run(self._lookup_many_async, items)
        except MCPMemoryError:
            raise
        except Exception as exc:  # noqa: BLE001 — surfaced to caller's console log
            raise MCPMemoryError(f"MCP memory lookup failed: {exc}") from exc

    def remember_many(self, matches: List[Tuple[str, str, str]]) -> None:
        """*matches* — ``[(equipment_name, equipment_type, abbreviation), ...]``."""
        if not matches:
            return
        try:
            import anyio
        except ImportError as exc:
            raise MCPMemoryError("The 'mcp' package is not installed. Run: pip install mcp") from exc
        try:
            anyio.run(self._remember_many_async, matches)
        except MCPMemoryError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise MCPMemoryError(f"MCP memory write failed: {exc}") from exc

    async def _lookup_many_async(self, items: List[Dict[str, str]]) -> Dict[int, str]:
        from mcp import Client

        out: Dict[int, str] = {}
        async with Client(self._server_params()) as client:
            for item in items:
                key = _key_for(item.get("equipment_type", ""), item.get("name", ""))
                result = await client.call_tool("search_nodes", {"query": key})
                if result.is_error or not result.structured_content:
                    continue
                for entity in result.structured_content.get("entities", []):
                    if entity.get("name") != key:
                        continue
                    for obs in entity.get("observations", []):
                        if obs.startswith("abbreviation="):
                            out[item["index"]] = obs.split("=", 1)[1]
                            break
        return out

    async def _remember_many_async(self, matches: List[Tuple[str, str, str]]) -> None:
        from mcp import Client

        async with Client(self._server_params()) as client:
            for name, equipment_type, abbreviation in matches:
                key = _key_for(equipment_type, name)
                await client.call_tool("create_entities", {
                    "entities": [{"name": key, "entityType": _ENTITY_TYPE, "observations": []}]
                })
                # Replace any previously-remembered abbreviation for this key
                # rather than accumulating conflicting observations over time.
                search = await client.call_tool("search_nodes", {"query": key})
                stale: List[str] = []
                if not search.is_error and search.structured_content:
                    for entity in search.structured_content.get("entities", []):
                        if entity.get("name") == key:
                            stale = [o for o in entity.get("observations", []) if o.startswith("abbreviation=")]
                if stale:
                    await client.call_tool("delete_observations", {
                        "deletions": [{"entityName": key, "observations": stale}]
                    })
                await client.call_tool("add_observations", {
                    "observations": [{"entityName": key, "contents": [f"abbreviation={abbreviation}"]}]
                })
