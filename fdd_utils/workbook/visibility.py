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
from typing import Any, Dict, FrozenSet, Iterable, List, NamedTuple, Optional, Tuple

from .. import own_packages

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
#
# The second review (of 6ee13de) found the same hidden text coming back another way: as the title of a sheet, as the label beside a visible
# figure, as an account's note. Each of those readers took the whole frame. So what a frame leaves out now travels with it as one mark
# (LeftOut), and there is one way to ask for the frame a reader of the workbook sees (shown). workbook/scope.py adds to the same mark the
# cells of another company, and hands every reader its frames.

class HiddenMarksError(RuntimeError):
    """Which rows and columns the sheets hide could not be read: the workbook is not read at all, since what it hides would pass for shown."""


class LeftOut(NamedTuple):
    """What of a sheet is not this report's to show, 0-based: the rows and columns the sheet hides, and the cells of another company
    ((row, first column, last column, whose), '' for several companies' together or for a name that is itself hidden)."""
    rows: FrozenSet[int] = frozenset()
    cols: FrozenSet[int] = frozenset()
    theirs: Tuple[Tuple[int, int, int, str], ...] = ()

    def __deepcopy__(self, _memo: Any) -> "LeftOut":                         # pandas copies a frame's attrs with every row it hands out
        return self


_NOTHING = LeftOut()
_HIDDEN_CACHE: Dict[Tuple[str, float, int], Dict[str, Tuple[FrozenSet[int], Tuple[Tuple[int, int], ...]]]] = {}


def _is_true(value: Optional[str]) -> bool:
    return str(value or "").strip().lower() in ("1", "true")


def _no_size(value: Optional[str]) -> bool:
    try:
        return value is not None and float(value) == 0
    except ValueError:
        return False


def _marks(stream: Any) -> Tuple[FrozenSet[int], Tuple[Tuple[int, int], ...]]:
    """(rows, column ranges) a sheet's XML says are not drawn: hidden, or of no height or width. Read as XML, tag by tag, so neither the prefix
    of the namespace nor the way an attribute is quoted matters (a regular expression over the tags missed a prefix with a hyphen in it).

    `sheetFormatPr zeroHeight` is looked at and changes nothing here: it says that the rows the file does not write are hidden, and those hold
    no cell. A row it does write is drawn unless it says hidden itself (LibreOffice, 2026-12-22)."""
    from lxml import etree
    rows, cols, at = set(), [], 0
    for _event, tag in etree.iterparse(stream, events=("end",), tag=("{*}row", "{*}col"), resolve_entities=False, no_network=True, huge_tree=True):
        if etree.QName(tag).localname == "row":
            number = tag.get("r")
            at = int(number) if number else at + 1                           # a row without r= is the one after the row before it
            if _is_true(tag.get("hidden")) or _no_size(tag.get("ht")):
                rows.add(at - 1)
        elif _is_true(tag.get("hidden")) or _no_size(tag.get("width")):
            cols.append((int(tag.get("min")) - 1, int(tag.get("max")) - 1))
        tag.clear()
        while tag.getprevious() is not None:                                 # a sheet of a million rows is not kept in memory for two attributes
            del tag.getparent()[0]
    return frozenset(rows), tuple(cols)


def hidden_cells(path: str) -> Dict[str, Tuple[FrozenSet[int], Tuple[Tuple[int, int], ...]]]:
    """{sheet: (rows hidden, column ranges hidden)}, 0-based, read from each sheet's XML: openpyxl does not give either in read-only mode.
    Raises HiddenMarksError when it cannot be read."""
    try:
        stat = os.stat(path)
        key = (str(path), stat.st_mtime, stat.st_size)
        if key in _HIDDEN_CACHE:
            return _HIDDEN_CACHE[key]
        import posixpath
        import zipfile
        from lxml import etree
        parser = etree.XMLParser(resolve_entities=False, no_network=True)
        out: Dict[str, Tuple[FrozenSet[int], Tuple[Tuple[int, int], ...]]] = {}
        with zipfile.ZipFile(path) as z:
            held = set(z.namelist())
            targets = {r.get("Id"): r for r in etree.fromstring(z.read("xl/_rels/workbook.xml.rels"), parser)}
            for sheet in etree.fromstring(z.read("xl/workbook.xml"), parser).iter("{*}sheet"):
                relation = targets.get(next((v for k, v in sheet.attrib.items() if k.endswith("}id")), None))
                if relation is None or "chartsheet" in str(relation.get("Type")):
                    continue                                                 # a chart sheet has no cells
                target = str(relation.get("Target"))
                member = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
                if member in held:                                           # a sheet named and not in the file is not loaded either
                    with z.open(member) as stream:
                        out[str(sheet.get("name"))] = _marks(stream)
    except ImportError as exc:                                               # the machine's fault: saving the workbook again would change nothing
        raise HiddenMarksError(own_packages.fault() or str(exc)) from exc
    except Exception as exc:                                                 # noqa: BLE001 -- whatever stopped it, "hides nothing" is not the answer
        raise HiddenMarksError(f"which rows and columns this workbook hides could not be read ({type(exc).__name__}: {str(exc)[:120]}). "
                               "Open it in Excel and save it again as .xlsx") from exc
    _HIDDEN_CACHE[key] = out
    return out


def mark_hidden(frames: Dict[str, Any], path: str) -> None:
    """Each frame is told which of its rows and columns the sheet hides (attrs left_out). The one place this is done is where the frames are
    loaded, so every reader has the same answer."""
    hidden = hidden_cells(path)
    for name, frame in (frames or {}).items():
        if str(name) not in hidden:
            raise HiddenMarksError(f"which rows and columns the sheet '{name}' hides could not be read")
        rows, ranges = hidden[str(name)]
        frame.attrs["left_out"] = LeftOut(rows, frozenset(c for low, high in ranges for c in range(low, high + 1)))    # beyond the values too: a formula can stand there


def left_out(frame: Any) -> LeftOut:
    """What a frame says it leaves out; nothing for a frame nothing was said about."""
    return (getattr(frame, "attrs", None) or {}).get("left_out") or _NOTHING


def hidden_of(frame: Any) -> Tuple[FrozenSet[int], FrozenSet[int]]:
    """(rows, columns) of a frame that its sheet hides."""
    marks = left_out(frame)
    return marks.rows, marks.cols


def emptied(frame: Any, rows: Iterable[int] = (), cols: Iterable[int] = (), spans: Iterable[Tuple[int, int, int, str]] = ()) -> Any:
    """A copy of `frame` with these rows, columns and stretches of a row (row, first column, last column, ...) emptied. The shape stays, and with it
    every address."""
    import pandas as pd
    values = frame.to_numpy(dtype=object, copy=True)
    values[sorted(r for r in rows if r < values.shape[0]), :] = None
    values[:, sorted(c for c in cols if c < values.shape[1])] = None
    for row, first, last, *_ in spans:
        values[row, first:last + 1] = None
    copy = pd.DataFrame(values, index=frame.index, columns=frame.columns, dtype=object)
    copy.attrs.update(frame.attrs)
    return copy


_SHOWN: Dict[int, Tuple[Any, Any]] = {}


def shown(frame: Any) -> Any:
    """`frame` as a reader of the workbook sees it: the cells of its hidden rows and columns emptied. The frame itself when it hides nothing."""
    rows, cols = hidden_of(frame)
    if not rows and not cols:
        return frame
    kept = _SHOWN.get(id(frame))
    if kept is not None and kept[0] is frame:
        return kept[1]
    copy = emptied(frame, rows, cols)
    if len(_SHOWN) > 64:
        _SHOWN.clear()
    _SHOWN[id(frame)] = (frame, copy)                                        # the frame is held, so its id is not given to another one
    return copy
