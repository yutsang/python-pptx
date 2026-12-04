"""The agent's own hands on the workbook (PLAN_agent_state.md §2.2): map, grep, stages, read, and bind / unbind.

Until now the agent saw the workbook only through what Python had already read: search_notes over text cells (no numbers, one sheet at a time not
possible), read_source_block with ten columns at most (on a real book the adjusted figures sat in columns T to W and the agent read the unadjusted
ones on the left without knowing there was more), and a contract's digest. These are the raw moves a person makes with the file open:

    map      every visible sheet: what kind, its title, its size, how many blocks of figures, who reads it
    grep     a word, or a NUMBER, across the workbook or one sheet. A number is tried as written x1, x1,000 and x10,000 (a sheet in yuan, 千元, 万元)
             within the precision it was written to; every hit carries its cell, the labels of its row and column, its block, and the stage and
             period of its column, so the agent can tell an adjusted balance from the same figure in the audited column
    stages   one sheet's columns: which stage and which period each is, block by block (the production reading: the stage row forward-filled
             as schedules reads it, the date row as the profile finds it)
    read     a range in A1, or the rows round one row; no ten-column limit, a limit in cells instead, and the read says what it left out
    bind     a range of a sheet to a Financials line, as its headline (where the balance is read) or as a support (a breakdown, an ageing, a
             movement, terms); Python reads the range and decides the header, the label column, the period columns, the stage and the unit
    unbind   take back a binding the agent made

The model never types a number that becomes evidence: it points at a place, Python reads the cells. Hidden sheets are never read.
"""
from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Sequence, Tuple

MAX_READ_CELLS = 600
MAX_GREP_HITS = 20
NUMBER_SCALES = (1.0, 1000.0, 10000.0)          # a cell in yuan, in 千元, in 万元
UNITS = {"yuan": 1.0, "元": 1.0, "thousand": 1000.0, "千元": 1000.0, "wan": 10000.0, "万元": 10000.0, "万": 10000.0}
MIN_NUMBER = 100.0                              # yuan: a smaller figure matches too many cells to say where anything is
PREFERRED_STAGE = "Indicative adjusted"         # schedules.PREFERRED_STAGE; the headline's stage when the tab has it (PLAN §2.3)


def _err(code: str, message: str, data: Optional[Dict[str, Any]] = None) -> Exception:
    from .tools import ToolError
    return ToolError(code, message, data)


# -- the workbook as Python already loaded it ------------------------------------------------------------------------

def frames(source: Any) -> Dict[str, Any]:
    """The raw frames production loaded (pd.read_excel(header=None), cached by path); {} when the file cannot be read."""
    from ..workbook.inspector import load_workbook_frames
    try:
        return load_workbook_frames(str(getattr(source, "workbook_path", "") or ""))
    except Exception:                                                        # noqa: BLE001 -- no file: the tools say there is nothing to read
        return {}


def visible(source: Any) -> Dict[str, Any]:
    from ..workbook.digest import visible_sheets
    return visible_sheets(getattr(source, "digest", None))


def financial_sheets(source: Any) -> set:
    """The Financials sheets: where a line is of course found, and so not where its support is."""
    names = {name for name, s in visible(source).items() if s.get("status") == "financials" or s.get("kind") == "financial_summary"}
    own = str(getattr(source, "financials_sheet", "") or "")
    return names | ({own} if own else set())


def letter(col: int) -> str:
    from ..workbook.supporting import column_letter
    return column_letter(int(col))


def a1(row: int, col: int) -> str:
    return f"{letter(col)}{int(row) + 1}"


def parse_a1(text: str) -> Optional[Tuple[int, int, int, int]]:
    """'B5:F20' or 'B5' -> (first row, last row, first col, last col), 0-based and inclusive; None when it is not a range."""
    m = re.fullmatch(r"\s*([A-Za-z]{1,3})(\d{1,6})\s*(?::\s*([A-Za-z]{1,3})(\d{1,6}))?\s*", str(text or ""))
    if not m:
        return None

    def col(s: str) -> int:
        n = 0
        for ch in s.upper():
            n = n * 26 + (ord(ch) - 64)
        return n - 1
    r0, c0 = int(m.group(2)) - 1, col(m.group(1))
    r1, c1 = (int(m.group(4)) - 1, col(m.group(3))) if m.group(3) else (r0, c0)
    if r0 < 0 or r1 < 0:
        return None
    return min(r0, r1), max(r0, r1), min(c0, c1), max(c0, c1)


def range_text(region: Tuple[int, int, int, int]) -> str:
    r0, r1, c0, c1 = region
    return f"{a1(r0, c0)}:{a1(r1, c1)}"


def _sheet_or_fail(source: Any, sheet: str) -> Any:
    sheets = visible(source)
    if sheet not in sheets:
        hidden = set((getattr(source, "digest", None) or {}).get("hidden_sheets") or [])
        if sheet in hidden:
            raise _err("HIDDEN_SHEET", f"'{sheet}' is a hidden sheet: nothing on it is evidence, and it is not read")
        raise _err("UNKNOWN_SHEET", f"no visible sheet '{sheet}'", {"sheets": sorted(sheets)[:60]})
    frame = frames(source).get(sheet)
    if frame is None:
        raise _err("UNREADABLE", f"the sheet '{sheet}' could not be read from the file")
    return frame


def _cell(value: Any) -> Any:
    """A cell as the agent is shown it: a number rounded to four places, a text cut at 60 characters, nothing for a blank."""
    from ..financial_common import cell_text, coerce_numeric
    text = cell_text(value)
    if not text:
        return None
    number = coerce_numeric(value)
    if number is not None and not re.fullmatch(r"\d{4}", text.strip()):
        return round(float(number), 4)
    return text[:60]


# -- map ---------------------------------------------------------------------------------------------------------------

def book_map(source: Any) -> Dict[str, Any]:
    from .state import book_map as rows
    out = rows(source)
    hidden = list((getattr(source, "digest", None) or {}).get("hidden_sheets") or [])
    return {"sheets": out, "hidden_sheets_not_read": len(hidden), "financials": sorted(financial_sheets(source))}


# -- stages ------------------------------------------------------------------------------------------------------------

def stage_columns(source: Any, sheet: str) -> Dict[str, Any]:
    """One sheet's columns, block by block: the stage of each (the stage row forward-filled, as schedules reads it) and the period (the date row the
    profile finds next to the stage row). Only columns with both are listed."""
    from ..workbook.inspector import _date_row_index
    from ..workbook.schedules import _forward_fill_stage_row, _stage_row_indices, parse_date
    frame = _sheet_or_fail(source, sheet)
    blocks: List[Dict[str, Any]] = []
    for stage_row in _stage_row_indices(frame):
        date_row = _date_row_index(frame, stage_row)
        if date_row is None:
            continue
        stage_map = _forward_fill_stage_row(frame.iloc[stage_row])
        cols = []
        for c in range(frame.shape[1]):
            stage = stage_map.get(c)
            parsed = parse_date(frame.iat[date_row, c])
            if stage and parsed:
                cols.append({"col": c, "letter": letter(c), "stage": stage, "period": parsed.strftime("%Y-%m-%d")})
        if cols:
            blocks.append({"stage_row": stage_row, "date_row": date_row, "header": f"rows {stage_row + 1}-{date_row + 1}", "columns": cols,
                           "stages": sorted({c["stage"] for c in cols}),
                           "preferred": [c["letter"] for c in cols if c["stage"] == PREFERRED_STAGE]})
    return {"sheet": sheet, "blocks": blocks, "has_preferred": any(b["preferred"] for b in blocks)}


def _stage_lookup(source: Any, sheet: str, cache: Dict[str, Any]) -> Any:
    if sheet not in cache:
        try:
            cache[sheet] = stage_columns(source, sheet)["blocks"]
        except Exception:                                                    # noqa: BLE001 -- a sheet with no stage rows has no stages
            cache[sheet] = []
    blocks = cache[sheet]

    def at(row: int, col: int) -> Tuple[Optional[str], Optional[str]]:
        above = [b for b in blocks if b["date_row"] < row]
        if not above:
            return None, None
        block = max(above, key=lambda b: b["date_row"])
        hit = next((c for c in block["columns"] if c["col"] == col), None)
        return (hit["stage"], hit["period"]) if hit else (None, None)
    return at


# -- grep --------------------------------------------------------------------------------------------------------------

def _decimals(written: Any) -> int:
    text = str(written).replace(",", "").strip()
    return len(text.split(".", 1)[1]) if "." in text else 0


def _target(number: Any, unit: str) -> Tuple[float, float]:
    """(the number in yuan, the precision it was written to, in yuan)."""
    try:
        value = float(str(number).replace(",", "").strip())
    except (TypeError, ValueError):
        raise _err("BAD_ARGS", f"'{number}' is not a number")
    factor = UNITS.get(str(unit or "yuan").strip().lower(), UNITS.get(str(unit or "").strip(), None))
    if factor is None:
        raise _err("BAD_ARGS", f"unit must be one of {sorted(UNITS)}")
    precision = 0.5 * (10 ** -_decimals(number)) * factor
    return value * factor, precision


def grep(source: Any, query: str = "", number: Any = None, unit: str = "yuan", sheet: str = "", max_hits: int = MAX_GREP_HITS,
         include_financials: bool = False) -> Dict[str, Any]:
    """Cells that hold the words of `query` (every word, any case) or the `number`. Visible sheets only, the Financials sheets left out unless asked
    for or named. A number hit says how the cell is scaled against the number (x1, x1,000, x10,000) and the stage and period of its column; hits in
    the preferred stage come first."""
    from ..workbook.digest import visible_sheets
    if not query and number in (None, ""):
        raise _err("BAD_ARGS", "give a query (words) or a number")
    sheets = visible_sheets(getattr(source, "digest", None))
    if sheet:
        _sheet_or_fail(source, sheet)
        sheets = {sheet: sheets[sheet]}
    skip = set() if (include_financials or sheet) else financial_sheets(source)
    max_hits = max(1, min(int(max_hits or MAX_GREP_HITS), 60))
    stages: Dict[str, Any] = {}
    hits: List[Dict[str, Any]] = []
    searched = 0
    if number not in (None, ""):
        target, precision = _target(number, unit)
        if abs(target) < MIN_NUMBER:
            raise _err("BAD_ARGS", f"{number} {unit} is too small to say where it is (under {MIN_NUMBER:g} yuan)")
        for name, s in sheets.items():
            if name in skip:
                continue
            searched += 1
            cells = s.get("cells") or {}
            at = None
            for r, c, v, b in zip(cells.get("r") or [], cells.get("c") or [], cells.get("v") or [], cells.get("block") or []):
                if not v:
                    continue
                for scale in NUMBER_SCALES:
                    tol = max(precision, 0.5 * scale if scale > 1 else 0.51, abs(target) * 0.0005)
                    if abs(abs(v) * scale - abs(target)) <= tol:
                        at = at or _stage_lookup(source, name, stages)
                        stage, period = at(r, c)
                        hits.append({"kind": "number", "sheet": name, "cell": a1(r, c), "row": r, "col": c, "value": v, "scale": scale,
                                     "sign": "same" if (v > 0) == (target > 0) else "opposite", "block": b,
                                     "row_label": str((s.get("row_labels") or {}).get(str(r)) or "")[:50],
                                     "col_label": str((s.get("col_labels") or {}).get(str(c)) or "")[:40], "stage": stage, "period": period})
                        break
        hits.sort(key=lambda h: (h["stage"] != PREFERRED_STAGE, abs(abs(h["value"]) * h["scale"] - abs(target))))
    else:
        words = [w.casefold() for w in re.split(r"[\s,;，；、]+", str(query)) if w]
        for name, s in sheets.items():
            if name in skip:
                continue
            searched += 1
            for t in s.get("texts") or []:
                text = str(t[2])
                low = text.casefold()
                if all(w in low for w in words):
                    hits.append({"kind": "text", "sheet": name, "cell": a1(t[0], t[1]), "row": t[0], "col": t[1], "text": text[:160], "block": t[3],
                                 "role": t[4] if len(t) > 4 else "", "row_label": str((s.get("row_labels") or {}).get(str(t[0])) or "")[:50]})
    total = len(hits)
    return {"hits": hits[:max_hits], "total": total, "sheets_searched": searched, "left_out": sorted(skip & set(sheets)),
            "truncated": max(0, total - max_hits)}


# -- read --------------------------------------------------------------------------------------------------------------

def read_range(source: Any, sheet: str, cells: str = "", row: int = 0, around: int = 8, block: Optional[int] = None,
               max_cells: int = MAX_READ_CELLS) -> Dict[str, Any]:
    """The cells of a range (A1), of a block of the digest, or round a row (1-based, `around` rows each side, every filled column). No column limit;
    a limit in cells, and the read says what it cut."""
    frame = _sheet_or_fail(source, sheet)
    height, width = frame.shape
    if cells:
        region = parse_a1(cells)
        if region is None:
            raise _err("BAD_ARGS", f"'{cells}' is not an A1 range")
    elif block is not None:
        spans = (visible(source).get(sheet) or {}).get("blocks") or []
        found = next((b for b in spans if int(b.get("id", -1)) == int(block)), None)
        if found is None:
            raise _err("BAD_ARGS", f"no block {block} on '{sheet}'")
        region = (found["rows"][0], found["rows"][1], found["cols"][0], found["cols"][1])
    elif row:
        r = int(row) - 1
        region = (max(0, r - int(around)), min(height - 1, r + int(around)), 0, width - 1)
    else:
        raise _err("BAD_ARGS", "give a range, a block or a row")
    r0, r1, c0, c1 = region
    r1, c1 = min(r1, height - 1), min(c1, width - 1)
    if r0 > r1 or c0 > c1:
        raise _err("EMPTY_RANGE", f"{cells or region} is outside the sheet ({height} rows, {width} columns)")
    # trim to the columns that hold something, then cut by cells
    filled = [c for c in range(c0, c1 + 1) if any(_cell(frame.iat[r, c]) is not None for r in range(r0, r1 + 1))]
    if not filled:
        return {"sheet": sheet, "range": range_text((r0, r1, c0, c1)), "rows": [], "note": "every cell of the range is empty"}
    c0, c1 = filled[0], filled[-1]
    max_cells = max(20, min(int(max_cells or MAX_READ_CELLS), 2000))
    per_row = c1 - c0 + 1
    last = min(r1, r0 + max(1, max_cells // per_row) - 1)
    rows = []
    for r in range(r0, last + 1):
        got = {a1(r, c): v for c in range(c0, c1 + 1) if (v := _cell(frame.iat[r, c])) is not None}
        if got:
            rows.append({"row": r + 1, "cells": got})
    cut = f"rows {last + 2}-{r1 + 1} not read (cell limit {max_cells})" if last < r1 else ""
    return {"sheet": sheet, "range": range_text((r0, last, c0, c1)), "asked": range_text((r0, r1, region[2], region[3])), "rows": rows,
            "columns": f"{letter(c0)}-{letter(c1)} ({per_row})", "cut": cut}

