"""
ai_equip_matching_service.py — Optional, opt-in Azure OpenAI-backed helper
that suggests a BB Equip Abbreviation for equipment the deterministic
matcher (TagBuilder.match_equip_abbreviation) couldn't resolve.

Design constraints (by design, not incidental):
  * Suggestions are NEVER auto-applied to workbook data — callers must write
    them to a review column (e.g. rescuedEquip's 'ReviewNotes') only.
  * The model is only ever offered the closed list of real BB Equip
    Abbreviations and must pick from it (or say none apply) — any reply
    outside that list is discarded rather than trusted, to avoid
    hallucinated/non-standard equipment codes.
  * The ``openai`` package is imported lazily so the rest of the app works
    with no AI-related dependency installed.
"""
from __future__ import annotations

import json
import logging
from dataclasses import dataclass
from typing import Dict, List, Optional

logger = logging.getLogger("AIEquipMatchingService")


@dataclass
class AzureOpenAIConfig:
    """Connection details for an Azure OpenAI deployment."""
    endpoint:   str = ""
    api_key:    str = ""
    deployment: str = ""
    api_version: str = "2024-08-01-preview"

    def is_complete(self) -> bool:
        return bool(self.endpoint and self.api_key and self.deployment)


class AIEquipMatchError(RuntimeError):
    """Raised for configuration or API failures — always caught by the caller."""


class AIEquipMatcher:
    """Batches ambiguous equipment names through Azure OpenAI for a suggested match."""

    def __init__(self, config: AzureOpenAIConfig) -> None:
        if not config.is_complete():
            raise AIEquipMatchError(
                "Azure OpenAI is not configured — set endpoint, API key and "
                "deployment name first (AI Settings)."
            )
        self._config = config

    def _client(self):
        try:
            from openai import AzureOpenAI
        except ImportError as exc:
            raise AIEquipMatchError(
                "The 'openai' package is not installed. Run: pip install openai"
            ) from exc
        return AzureOpenAI(
            azure_endpoint=self._config.endpoint,
            api_key=self._config.api_key,
            api_version=self._config.api_version,
        )

    def suggest_matches(
        self,
        items: List[Dict[str, str]],
        valid_abbreviations: List[str],
        batch_size: int = 40,
    ) -> Dict[int, str]:
        """
        *items* — ``[{"index": 0, "name": "...", "equipment_type": "..."}, ...]``
        Returns ``{index: abbreviation}`` only for items where the model
        picked one of *valid_abbreviations* exactly; unmatched/invalid
        replies are omitted rather than guessed.
        """
        if not items or not valid_abbreviations:
            return {}

        client = self._client()
        results: Dict[int, str] = {}
        valid_set = {a.strip() for a in valid_abbreviations}

        for start in range(0, len(items), batch_size):
            batch = items[start:start + batch_size]
            try:
                results.update(self._call_batch(client, batch, valid_abbreviations, valid_set))
            except Exception as exc:  # noqa: BLE001 — surfaced to caller's console log
                logger.warning(f"AI batch [{start}:{start+batch_size}] failed: {exc}")
        return results

    def _call_batch(
        self, client, batch: List[Dict[str, str]], valid_abbreviations: List[str], valid_set: set
    ) -> Dict[int, str]:
        prompt = (
            "You are assisting a Haystack/BBAI building-automation naming tool. "
            "For each piece of equipment below, pick the single best-matching "
            "canonical equipment code from ALLOWED_CODES. If none genuinely "
            "apply, use null. Never invent a code outside ALLOWED_CODES.\n\n"
            f"ALLOWED_CODES = {json.dumps(valid_abbreviations)}\n\n"
            f"EQUIPMENT = {json.dumps(batch)}\n\n"
            'Respond with strict JSON: {"matches": [{"index": <int>, "code": <string-or-null>}, ...]}'
        )
        response = client.chat.completions.create(
            model=self._config.deployment,
            messages=[{"role": "user", "content": prompt}],
            response_format={"type": "json_object"},
            temperature=0,
        )
        raw = response.choices[0].message.content
        data = json.loads(raw)
        out: Dict[int, str] = {}
        for entry in data.get("matches", []):
            idx = entry.get("index")
            code = entry.get("code")
            if isinstance(idx, int) and isinstance(code, str) and code.strip() in valid_set:
                out[idx] = code.strip()
        return out
