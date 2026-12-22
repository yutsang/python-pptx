"""One rule for hidden sheets wherever a Financials sheet is chosen or read.

A hidden tab is a working copy, an old version or a scratch sheet. It is never the sheet every
account is reconciled against, and nothing read from it is offered as evidence. The rule lives
here so each place that picks or reads a Financials sheet applies the same one:

  * picking by name (the agent session, the CLI's auto-detection, the CLI's roll-up matching,
    the resolver's reference sheet) keeps only VISIBLE sheets, and keeps nothing when the
    workbook's sheet states cannot be read -- "all of them" is not a fallback
  * naming a sheet explicitly (--sheet, --financials-sheet, a roll-up choice) is refused if the
    sheet is hidden, or if it cannot be shown not to be
  * the one function that reads the Financials sheet (statements.extract_balance_sheet_and_
    income_statement) applies the refusal itself, so a caller that forgot cannot bypass it

Visible sheets behave exactly as before: they are picked in the same order by the same rules.
"""
from __future__ import annotations

import os
import re
from typing import Dict, Iterable, List, Optional, Tuple

_CACHE: Dict[Tuple[str, float, int], Optional[Dict[str, str]]] = {}


class HiddenSheetError(RuntimeError):
    """A hidden sheet was named, or visibility could not be read for a named sheet."""


def sheet_states(path: str) -> Optional[Dict[str, str]]:
    """{sheet name: 'visible' | 'hidden' | 'veryHidden'}, or None when the workbook's own state cannot be read."""
    try:
        stat = os.stat(path)
    except (OSError, TypeError):
        return None
    key = (str(path), stat.st_mtime, stat.st_size)
    if key in _CACHE:
        return _CACHE[key]
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            states: Optional[Dict[str, str]] = {ws.title: str(getattr(ws, "sheet_state", "visible") or "visible") for ws in wb.worksheets}
        finally:
            wb.close()
    except Exception:
        states = None
    _CACHE[key] = states
    return states


def visible_sheet_names(path: str) -> Optional[List[str]]:
    states = sheet_states(path)
    return None if states is None else [name for name, state in states.items() if state == "visible"]


def filter_visible(path: str, names: Iterable[str]) -> List[str]:
    """`names` without the hidden ones, order kept. Nothing at all when visibility cannot be read."""
    visible = visible_sheet_names(path)
    if visible is None:
        return []
    allowed = set(visible)
    return [n for n in names if n in allowed]


def hidden_among(path: str, names: Iterable[str]) -> List[str]:
    states = sheet_states(path) or {}
    return [n for n in names if states.get(n, "visible") != "visible"]


def refuse_hidden(path: str, sheet: Optional[str], what: str = "Financials") -> None:
    """Raise HiddenSheetError if `sheet` is hidden, or its visibility cannot be told. A path that is not
    a file name (an in-memory buffer) is outside what can be checked and is let through."""
    if not sheet or not isinstance(path, (str, os.PathLike)):
        return
    states = sheet_states(os.fspath(path))
    if states is None:
        raise HiddenSheetError(f"the {what} sheet '{sheet}' was named, but the workbook's sheet visibility could not be read, "
                               "so it cannot be shown not to be hidden")
    if sheet in states and states[sheet] != "visible":
        raise HiddenSheetError(f"the {what} sheet '{sheet}' is {states[sheet]}; hidden sheets are not used as evidence")


def find_visible_financials_sheet(path: str) -> Optional[str]:
    """The VISIBLE sheet named Financials (exact first, then one that contains it), or None."""
    pool = visible_sheet_names(path)
    if pool is None:
        return None
    exact = [n for n in pool if n.strip().lower() == "financials"]
    if exact:
        return exact[0]
    loose = [n for n in pool if re.search("financials", n, re.IGNORECASE)]
    return loose[0] if loose else None


# ---------------------------------------------------------------------------------------------------------------------------
# FDD Agent 2.0 (2026-12-22): hidden rows and columns of a visible sheet
# ---------------------------------------------------------------------------------------------------------------------------
# A review of 054aca1 found that a row or a column the sheet hides was read by read_cells, found by search_workbook, pinned as evidence and
# (a text cell right of the figures) handed over as a note of the account. The rule for a hidden sheet said why that is wrong: what a reader
# of the workbook is not shown is not what the report cites. The addresses stay Excel's: nothing is removed from a frame, the cells are
# left out where the agent reads. Python's own reading of an account's figures is as it was (the Financials decide those).
_ROW_TAG = re.compile(rb"<(?:\w+:)?row\b[^>]*>")
_COL_TAG = re.compile(rb"<(?:\w+:)?col\b[^>]*>")
_ATTR_HIDDEN = re.compile(rb"""\bhidden\s*=\s*["'](?:1|true)["']""")
_ATTR_R = re.compile(rb"""\br\s*=\s*["'](\d+)["']""")
_ATTR_MIN = re.compile(rb"""\bmin\s*=\s*["'](\d+)["']""")
_ATTR_MAX = re.compile(rb"""\bmax\s*=\s*["'](\d+)["']""")
_HIDDEN_CACHE: Dict[Tuple[str, float, int], Optional[Dict[str, Tuple[frozenset, Tuple[Tuple[int, int], ...]]]]] = {}


def hidden_cells(path: str) -> Optional[Dict[str, Tuple[frozenset, Tuple[Tuple[int, int], ...]]]]:
    """{sheet: (rows hidden, column ranges hidden)}, 0-based, read from each sheet's XML (<row hidden="1">, <col min max hidden="1">): openpyxl
    does not give either in read-only mode. None when the file is not a workbook this can read (the old binary format, a buffer)."""
    try:
        stat = os.stat(path)
    except (OSError, TypeError, ValueError):
        return None
    key = (str(path), stat.st_mtime, stat.st_size)
    if key in _HIDDEN_CACHE:
        return _HIDDEN_CACHE[key]
    out: Optional[Dict[str, Tuple[frozenset, Tuple[Tuple[int, int], ...]]]]
    try:
        import zipfile
        import xml.etree.ElementTree as ET
        main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
        out = {}
        with zipfile.ZipFile(path) as z:
            book = ET.fromstring(z.read("xl/workbook.xml"))
            targets = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
            for sheet in book.iter(main + "sheet"):
                target = targets.get(sheet.get(rel + "id")) or ""
                if not target or "worksheets/" not in target:
                    continue                                                 # a chart sheet has no cells
                member = target.lstrip("/") if target.startswith("/") else "xl/" + target
                # Only the opening tags of rows and columns are looked at, in the bytes: parsing every cell of a sheet for two attributes took
                # 4.5 s on a 4 million cell workbook that pandas reads in 15 s (measured 2026-12-22); this takes a fraction of a second.
                data = z.read(member)
                rows, cols, at = set(), [], 0
                for tag in _ROW_TAG.finditer(data):
                    numbered = _ATTR_R.search(tag.group(0))
                    at = int(numbered.group(1)) if numbered else at + 1      # a row without r= is the one after the row before it
                    if _ATTR_HIDDEN.search(tag.group(0)):
                        rows.add(at - 1)
                for tag in _COL_TAG.finditer(data):
                    low, high = _ATTR_MIN.search(tag.group(0)), _ATTR_MAX.search(tag.group(0))
                    if low and high and _ATTR_HIDDEN.search(tag.group(0)):
                        cols.append((int(low.group(1)) - 1, int(high.group(1)) - 1))
                out[str(sheet.get("name"))] = (frozenset(rows), tuple(cols))
    except Exception:                                                        # noqa: BLE001
        out = None
    _HIDDEN_CACHE[key] = out
    return out


def mark_hidden(frames: Dict[str, object], path: str) -> None:
    """Each frame is told which of its rows and columns the sheet hides (attrs hidden_rows, hidden_cols: sorted 0-based positions inside the
    frame). The one place this is done is where the frames are loaded, so every reader has the same answer."""
    hidden = hidden_cells(path) or {}
    for name, frame in (frames or {}).items():
        rows, ranges = hidden.get(str(name), (frozenset(), ()))
        height, width = getattr(frame, "shape", (0, 0))
        cols = sorted({c for low, high in ranges for c in range(low, min(high, width - 1) + 1)})
        try:
            frame.attrs["hidden_rows"] = sorted(r for r in rows if r < height)
            frame.attrs["hidden_cols"] = cols
        except Exception:                                                    # noqa: BLE001
            pass


def hidden_of(frame: object) -> Tuple[frozenset, frozenset]:
    """(rows, columns) of a frame that its sheet hides; empty for a frame nothing was said about."""
    attrs = getattr(frame, "attrs", None) or {}
    return frozenset(attrs.get("hidden_rows") or ()), frozenset(attrs.get("hidden_cols") or ())
