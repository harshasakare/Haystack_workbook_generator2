"""
tag_sanitizer.py — Final clean-up pass over every ``fullTagset`` cell in a
workbook, run right before the workbook is saved.

Processors only rewrite the rows they correct, so tag-name errors that
arrive in the input workbook or the reference files (e.g. a 'SiteRef' tag
on Equipment Master rows, a 'setpooint' typo in point tags) would otherwise
reach the output untouched. The Haystack QA tool rejects the whole workbook
on the first such name ("Tag named 'SiteRef' not found!").

Fixes applied to each tag (rules live in ``config.HaystackTagRules``):
  1. Known misspellings are corrected        ('setpooint' -> 'setpoint').
  2. Known camelCase names get their casing  ('SiteRef'   -> 'siteRef').
  3. A leading capital is lowered            ('Sensor'    -> 'sensor');
     Haystack tag names always start with a lowercase letter.
  4. Bare column-backed refs are removed     ('siteRef' with no value —
     the site is already in the siteRef column).
  5. Duplicates created by 1–3 are removed.

  6. A combined 'sensor|sp' tag becomes 'sp' or 'sensor', decided from the
     row's dis / objectType / writable / addressType with the same rules as
     the PointList step (``TagBuilder.resolve_sensor_sp``).

Other tags that are not plain ``name`` / ``name:value`` tokens (quoted
enumConversion JSON, '[a, b]' choice groups) are left as-is; any other
'a|b' alternative is logged as a warning for manual review.

Fully blank data rows on these sheets are also deleted — the QA tool reads
them as records with no id/dis/siteRef.
"""
from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from config import HaystackTagRules
from utils.excel_formatter import CHANGED_FILL, LIGHT_GREEN_FILL, highlight_cell
from utils.tag_builder import TagBuilder

_logger = logging.getLogger("TagSanitizer")

# Optional leading quote (CSV-quoted tag), identifier name, optional ':value'.
_TOKEN_RE = re.compile(r'^(?P<q>"?)(?P<name>[A-Za-z][A-Za-z0-9_]*)(?P<rest>:.*)?$', re.DOTALL)

_MISSPELLINGS: Dict[str, str] = {k.lower(): v for k, v in HaystackTagRules.MISSPELLINGS.items()}
_CANONICAL: Dict[str, str] = {n.lower(): n for n in HaystackTagRules.CANONICAL_NAMES}
_COLUMN_BACKED: set = {n.lower() for n in HaystackTagRules.COLUMN_BACKED_REFS}


@dataclass
class SanitizeReport:
    cells_fixed: int = 0
    blank_rows_removed: int = 0
    # 'old -> new' (or 'old removed') -> occurrence count, for the log
    changes: Dict[str, int] = field(default_factory=dict)

    def add(self, other: "SanitizeReport") -> None:
        self.cells_fixed += other.cells_fixed
        self.blank_rows_removed += other.blank_rows_removed
        for k, n in other.changes.items():
            self.changes[k] = self.changes.get(k, 0) + n


def _fix_name(name: str) -> str:
    key = name.lower()
    if key in _MISSPELLINGS:
        return _MISSPELLINGS[key]
    if key in _CANONICAL:
        return _CANONICAL[key]
    # 'SiteRef' -> 'siteRef'; all-caps names ('CO2') are left alone since
    # lowering only the first letter would produce a different wrong name.
    if name[0].isupper() and any(ch.islower() for ch in name):
        return name[0].lower() + name[1:]
    return name


_SENSOR_SP_FORMS = {"sensor|sp", "sensor/sp", "sensor | sp", "sp|sensor", "sp/sensor"}
# Any other 'a|b' / 'a/b' alternative left in a tag name (never valid Haystack).
_ALTERNATIVE_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_]*\s*[|/]\s*[A-Za-z][A-Za-z0-9_|/ ]*$")


def sanitize_tag_string(
    raw: str,
    dis: str = "",
    object_type: str = "",
    writable: object = "",
    address_type: str = "",
) -> Tuple[str, List[str]]:
    """
    Return ``(fixed_tag_string, change_descriptions)``. The string is
    returned unchanged (same object) when nothing needed fixing.

    *dis*/*object_type*/*writable*/*address_type* are the row's own values,
    used to decide a combined 'sensor|sp' tag (same rules as the PointList
    step, ``TagBuilder.resolve_sensor_sp``).
    """
    if not raw or not isinstance(raw, str) or raw.startswith("="):
        return raw, []

    changes: List[str] = []
    tokens = TagBuilder.split_tags(raw)

    # 'sensor|sp' -> 'sp' or 'sensor' from the row's dis/objectType/writable.
    if any(t.strip().lower() in _SENSOR_SP_FORMS for t in tokens):
        tokens, _ = TagBuilder.resolve_sensor_sp(
            tokens, dis=dis or "", object_type=object_type or "",
            writable=writable if writable is not None else "", point_name=address_type or "",
        )
        # The resolver leaves exactly one of the two (and drops the other).
        picked = "sp" if "sp" in {t.strip().lower() for t in tokens} else "sensor"
        changes.append(f"'sensor|sp' -> '{picked}'")

    out: List[str] = []
    for tok in tokens:
        m = _TOKEN_RE.match(tok)
        if not m:
            if _ALTERNATIVE_RE.match(tok.strip()):
                # e.g. 'cmd|sp' — no safe rule to pick one; QA will reject it.
                _logger.warning(f"  Unresolved alternative tag '{tok.strip()}' — pick one manually.")
            out.append(tok)
            continue
        name, rest = m.group("name"), m.group("rest") or ""
        new_name = _fix_name(name)
        if new_name.lower() in _COLUMN_BACKED and not rest[1:].strip():
            changes.append(f"'{name}' removed")
            continue
        if new_name != name:
            changes.append(f"'{name}' -> '{new_name}'")
            tok = f"{m.group('q')}{new_name}{rest}"
        out.append(tok)

    if not changes:
        return raw, []
    deduped = TagBuilder.dedupe_tags(out)
    return ",".join(deduped), changes


def _header_map(ws: Worksheet) -> Dict[str, int]:
    """Lower-cased header -> 1-based column index."""
    hdr = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None) or ()
    return {str(h).strip().lower(): j for j, h in enumerate(hdr, start=1) if h is not None}


def _remove_blank_rows(ws: Worksheet) -> int:
    """Delete data rows whose every cell is empty; returns rows removed."""
    blank: List[int] = []
    for row in ws.iter_rows(min_row=2):
        if all(c.value is None or (isinstance(c.value, str) and not c.value.strip()) for c in row):
            blank.append(row[0].row)
    # Delete bottom-up in contiguous runs so row numbers stay valid.
    removed = 0
    while blank:
        end = blank.pop()
        start = end
        while blank and blank[-1] == start - 1:
            start = blank.pop()
        ws.delete_rows(start, end - start + 1)
        removed += end - start + 1
    return removed


def sanitize_worksheet(ws: Worksheet, highlight: bool = True) -> SanitizeReport:
    report = SanitizeReport()
    headers = _header_map(ws)
    fts_idx = headers.get("fulltagset")
    if not fts_idx:
        return report
    note_idx: Optional[int] = next(
        (headers[n.lower()] for n in HaystackTagRules.NOTE_COLS if n.lower() in headers), None
    )

    ctx_idx = {
        key: next((headers[a] for a in alts if a in headers), None)
        for key, alts in {
            "dis": ("dis",),
            "object_type": ("objecttype",),
            "writable": ("writable",),
            "address_type": ("addresstype", "address_type", "address type"),
        }.items()
    }

    def _ctx(r: int, key: str):
        j = ctx_idx[key]
        v = ws.cell(row=r, column=j).value if j else ""
        return "" if v is None else v

    for r in range(2, ws.max_row + 1):
        cell = ws.cell(row=r, column=fts_idx)
        fixed, changes = sanitize_tag_string(
            cell.value,
            dis=str(_ctx(r, "dis")),
            object_type=str(_ctx(r, "object_type")),
            writable=_ctx(r, "writable"),
            address_type=str(_ctx(r, "address_type")),
        )
        if not changes:
            continue
        cell.value = fixed
        report.cells_fixed += 1
        for c in changes:
            report.changes[c] = report.changes.get(c, 0) + 1
        if highlight:
            highlight_cell(ws, r, fts_idx, CHANGED_FILL)
        if note_idx:
            note_cell = ws.cell(row=r, column=note_idx)
            note_cell.value = TagBuilder.append_note(
                note_cell.value, "tag names fixed for Haystack QA: " + ", ".join(changes)
            )

    report.blank_rows_removed = _remove_blank_rows(ws)
    return report


def sanitize_workbook(wb: Workbook, highlight: bool = True) -> SanitizeReport:
    """Run :func:`sanitize_worksheet` on every sheet that has a fullTagset column."""
    total = SanitizeReport()
    for ws in wb.worksheets:
        rep = sanitize_worksheet(ws, highlight=highlight)
        if rep.cells_fixed or rep.blank_rows_removed:
            _logger.info(
                f"  Tag sanitizer [{ws.title}]: {rep.cells_fixed} fullTagset cell(s) fixed, "
                f"{rep.blank_rows_removed} blank row(s) removed."
            )
        total.add(rep)
    for change, n in sorted(total.changes.items()):
        _logger.info(f"    {change}: {n}")
    return total
