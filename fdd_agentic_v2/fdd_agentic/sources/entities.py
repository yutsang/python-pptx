"""Whose table a cell sits in: this report's entity, or another company's (2026-12-22).

Only the report's own entity is evidence. Reading, searching and pinning all ask here; how a title is known, and what company it names, is in
workbook/titles.py.

Whose name is the report's own is asked of the workbook too. A person may type the project's name, or half of a name written in two languages.
A name no title uses cannot tell two tables apart, so the entity is then the one the accounts were read from."""
from __future__ import annotations

from typing import Any, Dict, List, Optional, Set, Tuple

from ..workbook.titles import SheetTitles, names_of, read_titles, same_entity


def _chosen(source: Any) -> str:
    """The entity as the workbook was read for it: the workbook's own name for what the person chose (sources/session.py), else what they chose."""
    read_as = getattr(source, "read_as", None)
    return str(read_as if read_as is not None else getattr(source, "entity_name", "") or "").strip()


def _titles(source: Any) -> Dict[str, SheetTitles]:
    """The titled tables of the workbook, read once per reading of it."""
    stamp = (str(getattr(source, "source_version", "")), id(getattr(source, "digest", None)), _chosen(source))
    kept = getattr(source, "_titled_tables", None)
    if kept and kept[0] == stamp:
        return kept[1]
    sheets = read_titles(getattr(source, "digest", None))
    source._titled_tables, source._own_entities = (stamp, sheets), None
    return sheets


def own_entities(source: Any) -> Set[str]:
    """The names the workbook's titles use for the entity of this report. The one the person chose, when a title uses it; when none does, or none
    was chosen, the names over the tables the accounts were read from. Empty when those carry none: no table is then told apart."""
    sheets = _titles(source)
    if source._own_entities is not None:
        return source._own_entities
    own = {name for name in names_of(sheets) if same_entity(name, _chosen(source))}
    if not own:
        from ..workbook import INTERNAL_ROW_KEY
        for key, df in (getattr(source, "dfs", None) or {}).items():
            sheet = sheets.get(str(df.attrs.get("source_sheet_name") or key))
            if sheet is not None and INTERNAL_ROW_KEY in df.columns:
                own.add(sheet.name_over(df[INTERNAL_ROW_KEY].tolist(), [c.get("col_idx") for c in (df.attrs.get("normalized_columns") or []) if isinstance(c, dict)]))
    source._own_entities = own - {""}
    return source._own_entities


def other_entity(source: Any, sheet: str, first: int, last: Optional[int] = None, left: Optional[int] = None, right: Optional[int] = None) -> Tuple[str, List[int]]:
    """The other entity whose table the filled cells of a range run into, and the rows (0-based) they do it on; ('', []) when all are the
    report's own. A range is asked cell by cell: one that begins in this entity's table and ends in a sister company's, below it or beside it,
    read as this entity's when only its first row was asked (the review of 054aca1)."""
    own = own_entities(source)
    entry = _titles(source).get(sheet)
    if not own or entry is None or all(t.name in own for titles in entry.titles.values() for t in titles):
        return "", []
    height, width = (int(n) for n in entry.entry.get("shape") or (0, 0))
    last = min(first if last is None else last, height - 1)
    left, right = left or 0, width - 1 if right is None else min(right, width - 1)
    name, rows = "", []
    for row in range(first, last + 1):
        theirs = next((n for c in range(left, right + 1) if (n := entry.name_at(row, c)) and n not in own), "")
        if theirs:
            name = name or theirs
            rows.append(row)
    return name, rows
