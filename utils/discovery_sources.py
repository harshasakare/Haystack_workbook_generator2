"""
discovery_sources.py — replace one Discovery source by another.

A BMS can export the same equipment twice under different Discovery
``sourceUri`` values, e.g. an old boiler plant under
'/equipment/generic/generic/6' and its UC600-5 replacement under
'/equipment/generic/generic/25'. The user names the pair once
("old -> new"); every object and point of the OLD source is dropped when the
CSV is loaded. The rest of the pipeline then behaves as for an export where
the old objects are gone: each Haystack equipment row built from an old
object is kept (same id and name) and paired with the new object of the
same BB code and number (NewEquipNamer.link_replacement_objects), and the
old objects' points are removed (copies in the 'removedPoints' sheet).
"""
from __future__ import annotations

import re
from typing import Dict, List, Tuple

import pandas as pd

_SPLIT_RE = re.compile(r"\s*(?:->|=>|→)\s*")


def _norm(uri) -> str:
    if uri is None or (isinstance(uri, float) and uri != uri):  # None / NaN
        return ""
    return str(uri).strip().rstrip("/").lower()


def parse_source_replacements(text: str) -> List[Tuple[str, str]]:
    """
    'old -> new; old2 -> new2' (also one pair per line) -> [(old, new), ...].
    A bare 'old' (no arrow) means drop it with no named replacement.
    """
    pairs: List[Tuple[str, str]] = []
    for part in re.split(r"[;\n]+", text or ""):
        part = part.strip()
        if not part:
            continue
        bits = _SPLIT_RE.split(part, maxsplit=1)
        old = bits[0].strip()
        new = bits[1].strip() if len(bits) > 1 else ""
        if old:
            pairs.append((old, new))
    return pairs


def drop_replaced_sources(
    df: pd.DataFrame, pairs: List[Tuple[str, str]]
) -> Tuple[pd.DataFrame, List[str]]:
    """
    Drop every Discovery row whose ``sourceUri`` is an OLD source of *pairs*
    (exact match, so '/generic/6' never drops '/generic/60'). Returns the
    filtered frame and readable summary lines (also warns when a named source
    has no rows at all — likely a typo).
    """
    if df is None or df.empty or not pairs:
        return df, []
    cols = {c.lower(): c for c in df.columns}
    src_c = cols.get("sourceuri")
    if not src_c:
        return df, ["Discovery CSV has no 'sourceUri' column — source replacement skipped."]
    id_c, name_c = cols.get("equipmentid"), cols.get("equipmentname")
    src = df[src_c].map(_norm)
    notes: List[str] = []
    drop = pd.Series(False, index=df.index)
    for old, new in pairs:
        m_old = src == _norm(old)
        if not m_old.any():
            notes.append(f"Source '{old}' not found in the Discovery CSV — nothing dropped (check the URI).")
            continue
        n_new = int((src == _norm(new)).sum()) if new else 0
        if new and not n_new:
            notes.append(f"Replacement source '{new}' not found in the Discovery CSV (check the URI).")
        objs: Dict[str, str] = {}
        if id_c:
            names = df.loc[m_old, name_c].tolist() if name_c else [""] * int(m_old.sum())
            for eid, name in zip(df.loc[m_old, id_c].tolist(), names):
                objs.setdefault(str(eid).strip().lower(), "" if name is None else str(name).strip())
        notes.append(
            f"Discovery source '{old}' replaced"
            + (f" by '{new}'" if new else "")
            + f": {len(objs)} object(s), {int(m_old.sum())} point(s) dropped"
            + (f" ({', '.join(sorted(objs.values())[:10])}{'…' if len(objs) > 10 else ''})" if objs else "")
        )
        drop |= m_old
    return df.loc[~drop].reset_index(drop=True), notes
