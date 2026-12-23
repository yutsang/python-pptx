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

from .entities import other_entity, own_names

MAX_READ_CELLS = 600
MAX_GREP_HITS = 20
TEXT_CUT = 240                                  # characters of a text cell the agent is shown (60 before FDD Agent 2.0: a remark was cut mid-sentence)
NUMBER_SCALES = (1.0, 1000.0, 10000.0)          # a cell in yuan, in 千元, in 万元
UNITS = {"yuan": 1.0, "元": 1.0, "thousand": 1000.0, "千元": 1000.0, "wan": 10000.0, "万元": 10000.0, "万": 10000.0}
MIN_NUMBER = 100.0                              # yuan: a smaller figure matches too many cells to say where anything is
PREFERRED_STAGE = "Indicative adjusted"         # schedules.PREFERRED_STAGE; the headline's stage when the tab has it (PLAN §2.3)


def _err(code: str, message: str, data: Optional[Dict[str, Any]] = None) -> Exception:
    from ..errors import ToolError
    return ToolError(code, message, data)


# -- the workbook as Python already loaded it ------------------------------------------------------------------------

def frames(source: Any) -> Dict[str, Any]:
    """The frames of the report's own company (workbook/scope.py), the ones its accounts were read from; {} when the file cannot be read."""
    from ..workbook.scope import own_frames
    try:
        return own_frames(str(getattr(source, "workbook_path", "") or ""), own_names(source))[0]
    except Exception:                                                        # noqa: BLE001 -- no file: the tools say there is nothing to read
        return {}


def statements(source: Any) -> Any:
    """The frame of the Financials sheet the report follows, of this workbook or of another file; None when there is none or it cannot be read."""
    from ..workbook.scope import statements as read
    try:
        return read(str(getattr(source, "workbook_path", "") or ""), own_names(source), getattr(source, "financials_sheet", None), getattr(source, "financials_from", None))
    except Exception:                                                        # noqa: BLE001
        return None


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
    from ..workbook.visibility import shown
    return shown(frame)


# -- what a reader of the workbook is shown (FDD Agent 2.0, 2026-12-22) ------------------------------------------------------------
# The review of 054aca1: a hidden row and a hidden column of a visible sheet were read, found and pinned. Every reader the agent's tools use
# comes through _sheet_or_fail, which gives the frame without them and without another company's cells (workbook/scope.py says what is left out;
# the shape and so every address stay as they are).

def hidden(source: Any, sheet: str) -> Tuple[frozenset, frozenset]:
    """(rows, columns), 0-based, that a visible sheet hides."""
    from ..workbook.visibility import hidden_of
    return hidden_of(frames(source).get(sheet))


def out_of_scope(source: Any, sheet: str, region: Tuple[int, int, int, int]) -> Optional[Tuple[str, str]]:
    """(code, why) when a range takes in a cell that is not this report's to cite, else None. Asked when a range is pinned and again each time a
    pin is checked: a pin made before the workbook changed stayed good after its table had been retitled for another company (2026-12-22)."""
    r0, r1, c0, c1 = region
    other, rows = other_entity(source, sheet, r0, r1, c0, c1)
    if other:
        return "OTHER_ENTITY", f"row{'s' if len(rows) > 1 else ''} {_spans(rows)} {'are' if len(rows) > 1 else 'is'} {_of(other)}, not of the company this report is on"
    left_out = hidden_in(frames(source).get(sheet), region)
    if left_out:
        return "HIDDEN_CELLS", f"{left_out} of it {'are' if ' and ' in left_out or 's ' in left_out else 'is'} hidden on the sheet: what a reader of the workbook is not shown is not evidence"
    return None


def _left_out_at(source: Any, sheet: str, row: int, col: int) -> bool:
    """Whether a cell is left out by where it is, for one that holds a formula and may have no value: on a hidden row or column, or another
    company's. The second was told by the filled cells at its left until the third review: a formula alone under a sister's table has none."""
    from ..workbook.scope import is_another_companys
    rows, cols = hidden(source, sheet)
    return row in rows or col in cols or is_another_companys(str(source.workbook_path), own_names(source), sheet, row, col)


def _of(other: str) -> str:
    from .entities import SEVERAL
    return f"of {other}" if other == SEVERAL else f"of '{other}'"


def hidden_in(frame: Any, region: Tuple[int, int, int, int], written: Any = ()) -> str:
    """Which hidden rows and columns of a sheet's frame a range takes in that hold something (a value, or a formula of `written`), in words ('row 25',
    'column Q'); '' when none does."""
    from ..workbook.visibility import hidden_of
    rows, cols = hidden_of(frame)
    if not rows and not cols:
        return ""
    r0, r1, c0, c1 = region
    r1, c1 = min(r1, max([frame.shape[0] - 1] + [r for r, _c in written])), min(c1, max([frame.shape[1] - 1] + [c for _r, c in written]))

    def filled(r: int, c: int) -> bool:
        from ..financial_common import cell_text
        return (r, c) in written or (r < frame.shape[0] and c < frame.shape[1] and bool(cell_text(frame.iat[r, c])))
    in_rows = [r for r in sorted(rows) if r0 <= r <= r1 and any(filled(r, c) for c in range(c0, c1 + 1))]
    in_cols = [c for c in sorted(cols) if c0 <= c <= c1 and any(filled(r, c) for r in range(r0, r1 + 1))]
    parts = ([("rows " if len(in_rows) > 1 else "row ") + ", ".join(str(r + 1) for r in in_rows[:12]) + (" ..." if len(in_rows) > 12 else "")] if in_rows else []) \
        + ([("columns " if len(in_cols) > 1 else "column ") + ", ".join(letter(c) for c in in_cols[:12]) + (" ..." if len(in_cols) > 12 else "")] if in_cols else [])
    return " and ".join(parts)


def _cell(value: Any) -> Any:
    """A cell as the agent is shown it: a number rounded to four places, a text cut at 60 characters, nothing for a blank."""
    from ..financial_common import cell_text, coerce_numeric
    text = cell_text(value)
    if not text:
        return None
    import numbers
    if isinstance(value, numbers.Real) and not isinstance(value, bool):
        # FDD Agent 2.0: a cell that holds a number is a number whatever its digits. The four-digit guard below is for a year typed as text; applied to
        # numeric cells it showed 2950 (thousand yuan) as the text "2950" beside its neighbours shown as numbers.
        return round(float(value), 4)
    number = coerce_numeric(value)
    if number is not None and not re.fullmatch(r"\d{4}", text.strip()):
        return round(float(number), 4)
    return text[:TEXT_CUT]


# -- map ---------------------------------------------------------------------------------------------------------------

def book_map(source: Any) -> Dict[str, Any]:
    from .state import book_map as rows
    out = rows(source)
    for row in out:
        why = left_out_text(source, row["sheet"])
        if why:
            row["left_out"] = why
    hidden = list((getattr(source, "digest", None) or {}).get("hidden_sheets") or [])
    return {"sheets": out, "hidden_sheets_not_read": len(hidden), "financials": sorted(financial_sheets(source))}


def left_out_of(frame: Any) -> Tuple[str, str]:
    """What of a sheet's frame no tool reads, in words: (the tables of other companies, the rows and columns the sheet hides), '' for none."""
    from ..workbook.visibility import left_out
    marks = left_out(frame)
    rows_of: Dict[str, set] = {}
    for row, _a, _b, whose in marks.theirs:
        rows_of.setdefault(whose, set()).add(row)
    from .entities import SEVERAL
    hides = ""
    if marks.rows or marks.cols:
        height, width = frame.shape
        hides = hidden_in(frame, (0, height - 1, 0, width - 1))
    return "; ".join(f"rows {_spans(rows)} of {whose or SEVERAL}" for whose, rows in sorted(rows_of.items())), hides


def left_out_text(source: Any, sheet: str) -> str:
    """The same in one text; '' when all of the sheet is read."""
    theirs, hides = left_out_of(frames(source).get(sheet))
    return "; ".join(part for part in (theirs, f"{hides} hidden on the sheet" if hides else "") if part)


def hidden_words(frame: Any) -> set:
    """The texts, as titles.key_of writes them, that stand only where a sheet hides them."""
    from ..workbook.titles import key_of
    from ..workbook.visibility import hidden_of, shown
    if not any(hidden_of(frame)):
        return set()

    def texts(of: Any) -> set:
        return {key_of(v) for v in of.to_numpy().ravel().tolist() if isinstance(v, str)}
    return texts(frame) - texts(shown(frame))


# -- stages ------------------------------------------------------------------------------------------------------------

def stage_columns(source: Any, sheet: str) -> Dict[str, Any]:
    """One sheet's columns, block by block: the stage of each (the stage row forward-filled, as schedules reads it) and the period (the date row the
    profile finds next to the stage row). Only columns with both are listed, and of those the ones the sheet shows; the stage over one of them can
    stand in a hidden column beside it, so the header rows are read whole (2026-12-22)."""
    from ..workbook.inspector import _date_row_index
    from ..workbook.schedules import _forward_fill_stage_row, _stage_row_indices, parse_date
    from ..workbook.visibility import hidden_of
    _sheet_or_fail(source, sheet)                                            # says why there is nothing to read, when there is not
    frame = frames(source)[sheet]
    shown_cols = [c for c in range(frame.shape[1]) if c not in hidden_of(frame)[1]]
    blocks: List[Dict[str, Any]] = []
    for stage_row in _stage_row_indices(frame):
        date_row = _date_row_index(frame, stage_row)
        if date_row is None:
            continue
        stage_map = _forward_fill_stage_row(frame.iloc[stage_row])
        cols = []
        for c in shown_cols:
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


#: how many cells an `exact` number search reports (the agent's own searches stay at 60): the caller counts rows, and an amount that sits in a row of nine columns is nine cells
EXACT_MAX_HITS = 400


def grep(source: Any, query: str = "", number: Any = None, unit: str = "yuan", sheet: str = "", max_hits: int = MAX_GREP_HITS,
         include_financials: bool = False, exact: bool = False) -> Dict[str, Any]:
    """Cells that hold the words of `query` (every word, any case) or the `number`. Visible sheets only, the Financials sheets left out unless asked
    for or named. A number hit says how the cell is scaled against the number (x1, x1,000, x10,000) and the stage and period of its column; hits in
    the preferred stage come first. `exact` (nav_qoe.amount_leads, 2026-12-17): a cell is the number when the cell scaled equals it to the yuan (or 0.05%), not when it is within half a unit of
    the cell's scale, which is how a figure rounded in a table is found and which makes a 万元 cell of 3 any amount from 25,000 to 35,000 yuan."""
    from ..workbook.digest import visible_sheets
    if not query and number in (None, ""):
        raise _err("BAD_ARGS", "give a query (words) or a number")
    sheets = visible_sheets(getattr(source, "digest", None))
    if sheet:
        _sheet_or_fail(source, sheet)
        sheets = {sheet: sheets[sheet]}
    skip = set() if (include_financials or sheet) else financial_sheets(source)
    max_hits = max(1, min(int(max_hits or MAX_GREP_HITS), EXACT_MAX_HITS if exact else 60))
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
                    tol = max(1.0, abs(target) * 0.0005) if exact else max(precision, 0.5 * scale if scale > 1 else 0.51, abs(target) * 0.0005)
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


def row_figures(source: Any, sheet: str, row: int, scale: float = 1.0, stage: Optional[str] = None) -> List[Dict[str, Any]]:
    """The figures of one row of a sheet (the row a `grep(number=)` hit is on), each with the stage and the period of its column and its value in yuan (the cell times `scale`, the hit's):
    the row read across, for a figure found by its amount in another tab (nav_qoe.file_traces, 2026-12-17). Only the columns of `stage` when it is given (a tab written in an unaudited and an
    adjusted stage has the same period twice), one figure for a period, in the column order. Python reads; nothing here picks a figure for a sentence."""
    from ..workbook.digest import visible_sheets
    s = visible_sheets(getattr(source, "digest", None)).get(sheet)
    if not s:
        return []
    cells = s.get("cells") or {}
    at = _stage_lookup(source, sheet, {})
    found: List[Dict[str, Any]] = []
    for r, c, v, b in zip(cells.get("r") or [], cells.get("c") or [], cells.get("v") or [], cells.get("block") or []):
        if r != row or v is None or isinstance(v, bool):
            continue
        cell_stage, period = at(r, c)
        if not period or (stage is not None and cell_stage != stage):
            continue
        found.append({"cell": a1(r, c), "row": r, "col": c, "value": float(v) * float(scale or 1.0), "stage": cell_stage, "period": period,
                      "col_label": str((s.get("col_labels") or {}).get(str(c)) or "")[:40]})
    found.sort(key=lambda x: x["col"])
    seen: set = set()
    return [x for x in found if not (x["period"] in seen or seen.add(x["period"]))]


# -- read --------------------------------------------------------------------------------------------------------------

def _spans(numbers: Sequence[int]) -> str:
    """[6, 7, 8, 11] -> '7-9, 12' (1-based)."""
    out: List[str] = []
    start = prev = None
    for n in sorted(numbers):
        if prev is not None and n == prev + 1:
            prev = n
            continue
        if start is not None:
            out.append(f"{start + 1}-{prev + 1}" if prev != start else f"{start + 1}")
        start = prev = n
    if start is not None:
        out.append(f"{start + 1}-{prev + 1}" if prev != start else f"{start + 1}")
    return ", ".join(out)


_FORMULAS: Dict[Tuple[str, Any, str], Dict[Tuple[int, int], str]] = {}


def formulas(source: Any, sheet: str) -> Dict[Tuple[int, int], str]:
    """{(row, column): '=...'} for every cell of a sheet that holds a formula, 0-based, read once per file and sheet; {} when the file gives none.
    The values the agent reads are the ones the workbook stored (what Excel last calculated); this is the other half, what the cell is made of."""
    from ..workbook.inspector import file_stamp
    path = str(getattr(source, "workbook_path", "") or "")
    key = (path, file_stamp(path), sheet)
    if key in _FORMULAS:
        return _FORMULAS[key]
    found: Dict[Tuple[int, int], str] = {}
    try:
        from openpyxl import load_workbook
        book = load_workbook(path, read_only=True, data_only=False)
        try:
            book[sheet].reset_dimensions()                                   # the size a file states can be short of what it holds
            for r, cells in enumerate(book[sheet].iter_rows(values_only=True)):
                for c, value in enumerate(cells):
                    value = getattr(value, "text", value)                    # an array formula comes as an object that holds its text
                    if isinstance(value, str) and value.startswith("=") and len(value) > 1:
                        found[(r, c)] = value
        finally:
            book.close()
    except Exception:                                                        # noqa: BLE001 -- no file, or not a format with formulas: nothing to show
        found = {}
    if len(_FORMULAS) > 64:
        _FORMULAS.clear()
    _FORMULAS[key] = found
    return found


def read_range(source: Any, sheet: str, cells: str = "", row: int = 0, around: int = 8, block: Optional[int] = None,
               max_cells: int = MAX_READ_CELLS, with_formulas: bool = False) -> Dict[str, Any]:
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
    # 2026-12-22, the second scope review: the range was cut to the cells that have a value before its formulas were read, so one below or right of the
    # last value, with a formula and no value stored for it, was "outside the sheet". The sheet reaches as far as either does.
    outside = r0 >= height or c0 >= width
    written = {at: f for at, f in formulas(source, sheet).items() if r0 <= at[0] <= r1 and c0 <= at[1] <= c1} if with_formulas or outside else {}
    made_of = {at: f for at, f in written.items() if not _left_out_at(source, sheet, *at)}
    if outside and not with_formulas and made_of:
        raise _err("EMPTY_RANGE", f"no cell of {cells or region} has a value: {len(made_of)} of them hold a formula the file stored no value for. Read them with formulas: true")
    r1, c1 = min(r1, max([height - 1] + [r for r, _c in written])), min(c1, max([width - 1] + [c for _r, c in written]))
    if r0 > r1 or c0 > c1:
        raise _err("EMPTY_RANGE", f"{cells or region} is outside the sheet ({height} rows, {width} columns)")

    def value(r: int, c: int) -> Any:
        return _cell(frame.iat[r, c]) if r < height and c < width else None
    # trim to the columns that hold something, then cut by cells
    left_out = hidden_in(frames(source).get(sheet), (r0, r1, c0, c1), written)
    entity, theirs = other_entity(source, sheet, r0, r1, c0, c1)
    says = {**({"hidden": f"{left_out} of this range: hidden on the sheet, so not read and not evidence"} if left_out else {}),
            **({"other_entity": f"rows {_spans(theirs)} of this range hold cells {_of(entity)}: not read, and no evidence for this report"} if entity else {})}
    filled = [c for c in range(c0, c1 + 1) if any(value(r, c) is not None or (r, c) in made_of for r in range(r0, r1 + 1))]
    if not filled:
        return {"sheet": sheet, "range": range_text((r0, r1, c0, c1)), "rows": [],
                "note": "nothing in the range is this report's to read" if says else "every cell of the range is empty", **says}
    c0, c1 = filled[0], filled[-1]
    max_cells = max(20, min(int(max_cells or MAX_READ_CELLS), 2000))
    per_row = c1 - c0 + 1
    last = min(r1, r0 + max(1, max_cells // per_row) - 1)
    rows = []
    for r in range(r0, last + 1):
        got = {a1(r, c): v for c in range(c0, c1 + 1) if (v := value(r, c)) is not None}
        if got:
            rows.append({"row": r + 1, "cells": got})
    cut = f"rows {last + 2}-{r1 + 1} not read (cell limit {max_cells})" if last < r1 else ""
    out = {"sheet": sheet, "range": range_text((r0, last, c0, c1)), "asked": range_text((r0, r1, region[2], region[3])), "rows": rows,
           "columns": f"{letter(c0)}-{letter(c1)} ({per_row})", "cut": cut, **says}
    if with_formulas:
        here = {at: f for at, f in made_of.items() if at[0] <= last and c0 <= at[1] <= c1}
        out["formulas"] = {a1(r, c): f[:300] for (r, c), f in sorted(here.items())}
        empty = [a1(r, c) for (r, c) in sorted(here) if value(r, c) is None]
        if empty:
            out["no_stored_value"] = empty
        out["formulas_note"] = ("a formula says what a cell is made of: follow it by reading the cells it names. It is not an amount: the amount is the value shown for "
                                "the cell" + ("; the cells under no_stored_value have a formula and no value in this file (it was saved without being calculated)" if empty else ""))
    return out



# -- lookup: a long table, filtered and summed as the agent asks ---------------------------------------------------------
# 2026-12-06, the fourth to sixth real runs: a Portfolio I book's trial balance is one row per company, year and account for every company of the
# portfolio, its header in row 1 and the rows of one company hundreds of rows below. No range of it is a table of one line (bind refuses it,
# rightly: the rows the survey tried belonged to another company). The agent says which columns hold what it wants and which column to add up;
# Python only reads the rows and adds. Python picks nothing by itself (the owner, the same day: a line with no tab matters little, so only the
# agent's own call is worth having).

LOOKUP_ROWS = 12                                # matched rows shown; the totals count every one


def _plain(value: Any) -> str:
    """A cell as text to match: a whole number without its '.0' (a year), a date as YYYY-MM-DD."""
    from ..financial_common import cell_text, coerce_numeric
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = coerce_numeric(value)
        if number is not None and float(number).is_integer():
            return str(int(number))
    return cell_text(value).strip()


def _header_row(frame: Any, first: int = 15) -> Optional[int]:
    """The row (0-based) of the first rows with the most text cells, three at least: a long table's header."""
    best, at = 2, None
    for r in range(min(first, frame.shape[0])):
        n = sum(1 for c in range(frame.shape[1]) if isinstance(_cell(frame.iat[r, c]), str))
        if n > best:
            best, at = n, r
    return at


def _lookup_column(spec: Any, headers: Dict[int, str], width: int) -> int:
    """A column named by its header (the whole header, then a part of one header) or by its letter."""
    text = str(spec or "").strip()
    low = text.casefold()
    exact = [c for c, h in headers.items() if h.casefold() == low]
    if text and len(exact) == 1:
        return exact[0]
    if re.fullmatch(r"[A-Za-z]{1,3}", text):
        region = parse_a1(f"{text}1")
        if region is not None and region[2] < width:
            return region[2]
    part = [c for c, h in headers.items() if low and low in h.casefold()]
    if len(part) == 1:
        return part[0]
    raise _err("UNKNOWN_COLUMN", f"no column {text!r}: name it by its letter or its header (" + ", ".join(f"{letter(c)} {h}" for c, h in list(headers.items())[:30]) + ")",
               {"headers": {letter(c): h for c, h in list(headers.items())[:40]}})


def _cell_matches(text: str, wanted: Any) -> bool:
    low = text.casefold()
    for w in wanted if isinstance(wanted, list) else [wanted]:
        w = _plain(w) if isinstance(w, (int, float)) and not isinstance(w, bool) else str(w or "").strip()
        if w.startswith("=") and low == w[1:].strip().casefold():
            return True
        if w and not w.startswith("=") and w.casefold() in low:
            return True
    return False


def lookup(source: Any, state: Any, sheet: str, where: Dict[str, Any], total: str = "", by: str = "", line: str = "") -> Dict[str, Any]:
    """The rows of a long table whose cells hold every value of `where` (column -> a value or a list of values; '=value' for the whole cell, else a
    part of it), the total of the `total` column, by the `by` column, and with `line` how the total of the line's latest year compares with its
    balance. The header is the row of the first fifteen with the most text cells. Nothing is bound or filed: the agent notes what it understood."""
    from ..financial_common import coerce_numeric
    frame = _sheet_or_fail(source, sheet)
    if not isinstance(where, dict) or not where:
        raise _err("BAD_ARGS", "give where: {column: value, ...}, a column by its letter or its header")
    target = state.line(line) if line else None
    if line and target is None:
        raise _err("UNKNOWN_LINE", f"no Financials line '{line}' in the state")
    height, width = frame.shape
    head = _header_row(frame)
    headers = {c: str(_cell(frame.iat[head, c]))[:40] for c in range(width) if head is not None and isinstance(_cell(frame.iat[head, c]), str)}
    named = lambda c: f"{letter(c)} {headers.get(c, '')}".strip()             # noqa: E731
    conditions = [(_lookup_column(k, headers, width), v) for k, v in where.items()]
    sum_col = _lookup_column(total, headers, width) if total else None
    by_col = _lookup_column(by, headers, width) if by else None
    shown_cols = list(dict.fromkeys([c for c, _ in conditions] + [x for x in (by_col, sum_col) if x is not None]))
    mult = _sheet_multiplier(source, sheet)
    rows, groups, distinct = [], {}, {c: {} for c, _ in conditions}
    grand, matched = 0.0, 0
    for r in range((head + 1) if head is not None else 0, height):
        texts = {c: _plain(frame.iat[r, c]) for c, _ in conditions}
        if not all(_cell_matches(texts[c], v) for c, v in conditions):
            continue
        matched += 1
        for c, _ in conditions:
            distinct[c][texts[c]] = distinct[c].get(texts[c], 0) + 1
        amount = coerce_numeric(frame.iat[r, sum_col]) if sum_col is not None else None
        key = _plain(frame.iat[r, by_col]) or "(blank)" if by_col is not None else ""
        if by_col is not None:
            g = groups.setdefault(key, {"rows": 0, "total": 0.0})
            g["rows"] += 1
            g["total"] += amount or 0.0
        grand += amount or 0.0
        if len(rows) < LOOKUP_ROWS:
            rows.append({"row": r + 1, "cells": {named(c): v for c in shown_cols if (v := _cell(frame.iat[r, c])) is not None}})
    out: Dict[str, Any] = {"sheet": sheet, "header_row": None if head is None else head + 1, "where": {named(c): v for c, v in conditions},
                           "matched": matched, "rows": rows, "cut": f"{matched - len(rows)} more row(s) not shown" if matched > len(rows) else "",
                           "distinct": {named(c): dict(list(d.items())[:8]) for c, d in distinct.items() if len(d) > 1}, "unit_to_yuan": mult}
    if sum_col is not None:
        out["sum"] = {"column": named(sum_col), "total": round(grand, 2), "total_wan": round(grand * mult / 10000.0, 1),
                      "by": {k: {"rows": g["rows"], "total": round(g["total"], 2), "total_wan": round(g["total"] * mult / 10000.0, 1)} for k, g in groups.items()}}
    if not matched:                                 # what each column does hold, so the next lookup can name a value that is there
        out["values"] = {named(c): list(dict.fromkeys(t for r in range((head + 1) if head is not None else 0, height)
                                                      if (t := _plain(frame.iat[r, c]))))[:8] for c, _ in conditions}
    if matched and target is not None and sum_col is not None and target.value is not None:
        year = str(target.period or "")[:4]
        keys = [k for k in groups if year and year in k] or [k for k in groups if year and re.search(rf"(?<!\d){year[2:]}$", k)]   # '6M26' (2026-12-07)
        amount, what = ((groups[keys[0]]["total"], f"the {keys[0]} total") if len(keys) == 1 else (grand, "the total"))
        tie = tie_status(amount * mult, float(target.value))
        out["tie"] = {"line": target.name, "period": target.period, "balance_wan": round(float(target.value) / 10000.0, 1), "against": what,
                      "status": tie["status"], "gap_wan": None if tie["gap"] is None else round(tie["gap"] / 10000.0, 1),
                      "sign": "same" if (amount * mult >= 0) == (float(target.value) >= 0) else "opposite"}
    return out


# -- bindings (S3): Python's reading, and a range the agent binds to a line ------------------------------------------------

from ..ai.evidence_contract import BASIS_WORDS, LOCATED_WRITE_RULE as WRITE_RULE  # noqa: E402  (the rules live with the contract)


def _tol(a: float, b: float) -> float:
    from ..ai.evidence_contract import TIE_ABSOLUTE, TIE_RELATIVE
    return max(TIE_ABSOLUTE, TIE_RELATIVE * max(abs(a), abs(b)))


def tie_status(total: Optional[float], adjusted: Optional[float], adjustment: Optional[float] = None, comparable: bool = True) -> Dict[str, Any]:
    """How a range's total stands against the line's adjusted balance: ties, bridged (the gap is the adjustment), differs, or not_comparable (no
    balance for that period, a column that is not one of the account's periods, a table of terms)."""
    if not comparable or total is None or adjusted is None:
        return {"status": "not_comparable", "gap": None, "against": adjusted}
    gap = abs(adjusted) - abs(total)
    if abs(gap) <= _tol(total, adjusted):
        return {"status": "ties", "gap": round(gap, 2), "against": adjusted}
    if adjustment and min(abs(gap - adjustment), abs(gap + adjustment)) <= _tol(gap, adjustment):
        return {"status": "bridged", "gap": round(gap, 2), "against": adjusted, "adjustment": adjustment}
    return {"status": "differs", "gap": round(gap, 2), "against": adjusted}


def _adjustment(source: Any, tab: str, period: str) -> Optional[float]:
    """The account's indicative adjustment for the period, read from its own tab (the total row, the adjustment column), in yuan."""
    from ..ai.evidence_contract import BASIS_RAW, ROLE_TOTAL
    df, contract = (getattr(source, "dfs", None) or {}).get(tab), (getattr(source, "contracts", None) or {}).get(tab)
    if df is None or contract is None:
        return None
    col = next((int(c["col_idx"]) for c in df.attrs.get("normalized_columns") or [] if c.get("stage") == "Indicative adjustment" and c.get("date") == period), None)
    row = next((f.get("row") for f in contract.facts if f["period"] == period and f["role"] == ROLE_TOTAL and f["basis"] == BASIS_RAW), None)
    frame = frames(source).get(str(df.attrs.get("source_sheet_name") or ""))
    if col is None or row is None or frame is None or row >= frame.shape[0] or col >= frame.shape[1]:
        return None
    from ..financial_common import coerce_numeric
    v = coerce_numeric(frame.iat[int(row), col])
    return None if v is None else float(v) * float(df.attrs.get("source_multiplier") or 1)


def _adjusted(source: Any, line: Any, period: str) -> Optional[float]:
    from ..ai.evidence_contract import BASIS_ADJUSTED
    contract = (getattr(source, "contracts", None) or {}).get(line.tab) if line.tab else None
    if contract is not None:
        return contract.total(period, BASIS_ADJUSTED)
    return line.value if period == line.period else None


def _table_total(table: Dict[str, Any], col: int) -> Optional[float]:
    """A column's total: its last total row, else the sum of its lines."""
    totals = [r["values"][col] for r in table["rows"] if r.get("total") and col in r["values"]]
    if totals:
        return float(totals[-1])
    values = [r["values"][col] for r in table["rows"] if col in r["values"]]
    return float(sum(values)) if values else None


def _ties(source: Any, line: Any, table: Dict[str, Any], kind: str) -> Dict[str, Dict[str, Any]]:
    periods = set(getattr((getattr(source, "contracts", None) or {}).get(line.tab), "periods", None) or ([line.period] if line.period else []))
    out: Dict[str, Dict[str, Any]] = {}
    for col in table["columns"]:
        p = col.get("period") or ""
        comparable = bool(p) and p in periods and not col.get("assumed") and kind != "terms"
        out[p or col.get("header") or str(col["col"])] = tie_status(_table_total(table, col["col"]), _adjusted(source, line, p) if comparable else None,
                                                                   _adjustment(source, line.tab, p) if comparable and line.tab else None, comparable)
    return out


def _sheet_multiplier(source: Any, sheet: str) -> float:
    """What a cell of the sheet is multiplied by to be yuan: an account read from the sheet says (source_multiplier); else the sheet's unit marks."""
    for df in (getattr(source, "dfs", None) or {}).values():
        if str(df.attrs.get("source_sheet_name") or "") == sheet:
            return float(df.attrs.get("source_multiplier") or 1)
    marks = " ".join((visible(source).get(sheet) or {}).get("unit_markers") or []).lower()
    return 1_000_000.0 if ("million" in marks or "百万" in marks) else 1000.0 if ("'000" in marks or "千元" in marks) else 1.0


def _fingerprint(table: Dict[str, Any]) -> str:
    import hashlib
    import json
    rows = [[r["label"], sorted((str(k), v) for k, v in r["values"].items())] for r in table["rows"]]
    return hashlib.sha256(json.dumps(rows, ensure_ascii=False, sort_keys=True, default=str).encode("utf-8")).hexdigest()[:16]


def _read_table(source: Any, sheet: str, region: Tuple[int, int, int, int], periods: Sequence[str], as_shown: bool = False) -> Optional[Dict[str, Any]]:
    from ..workbook.supporting import read_block
    frame = frames(source).get(sheet)
    if frame is not None and as_shown:
        from ..workbook.visibility import shown
        frame = shown(frame)                                                 # a range the agent names is read as the sheet shows it (2026-12-22)
    if frame is None:
        return None
    r0, r1, c0, c1 = region
    region = (r0, min(r1, frame.shape[0] - 1), c0, min(c1, frame.shape[1] - 1))
    table = read_block(frame, region, periods=list(periods), multiplier=_sheet_multiplier(source, sheet), max_rows=60, max_columns=12)
    if table is not None:
        at = _stage_lookup(source, sheet, {})
        for col in table["columns"]:
            if not col.get("stage"):
                col["stage"] = at(table["header_row"] + 1, col["col"])[0]
    return table


def _why_no_table(source: Any, sheet: str, region: Tuple[int, int, int, int]) -> str:
    """Which of read_block's conditions a range fails, as far as can be told from its cells. 2026-12-06, the fourth run: four binds of one or
    three rows of a trial balance (its header hundreds of rows above) came back with every reason at once, and the model could not tell which."""
    frame = frames(source).get(sheet)
    r0, r1, c0, c1 = region
    if frame is not None:
        r1, c1 = min(r1, frame.shape[0] - 1), min(c1, frame.shape[1] - 1)
    if frame is None or r0 > r1 or c0 > c1:
        return "the range is outside the sheet"
    cells = [[_cell(frame.iat[r, c]) for c in range(c0, c1 + 1)] for r in range(r0, r1 + 1)]
    numbers = sum(1 for row in cells for v in row if isinstance(v, (int, float)) and not isinstance(v, bool))
    labels = max((sum(1 for row in cells if isinstance(row[i], str) and row[i].strip()) for i in range(c1 - c0 + 1)), default=0)
    if numbers + labels == 0:
        return "every cell is empty"
    out = []
    if labels < 2:
        out.append("no label column (a column with two labels or more) inside the range")
    if r1 - r0 < 1:
        out.append("one row: a table is bound with its header row (what each column is) and its label column, inside the range")
    if numbers < 3:
        out.append(f"{numbers} figure(s); a table has three or more")
    return "; ".join(out) or ("no header row Python can read inside the range (a row naming the columns above the figures), or only rates, "
                              "counts or a tie-out")


def _overlaps(a: Sequence[int], b: Sequence[int]) -> bool:
    return bool(a) and bool(b) and a[0] <= b[1] and b[0] <= a[1] and a[2] <= b[3] and b[2] <= a[3]


def _file_facts(contract: Any, binding: Any, table: Dict[str, Any]) -> List[str]:
    """The range's figures as facts on the account (basis located_support, role supporting), numbered after every ref the contract already has, each
    with its binding, its stage and its period's tie."""
    from ..ai import evidence_contract as ec
    taken = {f["id"] for f in contract.facts}
    last = max((int(f["ref"][1:]) for f in contract.facts if str(f.get("ref") or "")[1:].isdigit()), default=len(contract.facts))
    refs: List[str] = []
    for row in table["rows"]:
        for col in table["columns"]:
            if col["col"] not in row["values"]:
                continue
            last += 1
            period = col.get("period") or ""
            tie = (binding.ties.get(period) or binding.ties.get(col.get("header") or "") or {}).get("status") or "not_comparable"
            fid = ec._fact_id(contract.account, period, ec.BASIS_LOCATED, f"{binding.id}|{row['label']}|{col.get('header')}", taken)
            contract.facts.append({
                "id": fid, "ref": f"F{last}", "account": contract.account, "period": period, "basis": ec.BASIS_LOCATED, "role": ec.ROLE_SUPPORT,
                "line": row["label"], "value": float(row["values"][col["col"]]), "unit": "yuan", "sheet": binding.sheet, "visible": True, "row": row.get("row"),
                "column_index": col["col"], "table": binding.id, "table_title": table.get("title") or binding.title, "where": f"{binding.sheet}!{binding.range}",
                "column": col.get("header") or "", "period_assumed": bool(col.get("assumed")), "subtotal": bool(row.get("total")),
                "binding": binding.id, "stage": col.get("stage") or binding.stage, "tie": tie, "parser_version": ec.PARSER_VERSION})
            refs.append(f"F{last}")
    return refs


def _unfile(contract: Any, binding_id: str) -> int:
    before = len(contract.facts)
    contract.facts[:] = [f for f in contract.facts if f.get("binding") != binding_id]
    return before - len(contract.facts)


def python_bindings(source: Any, state: Any) -> int:
    """Python's own reading written as bindings (located_by python): a headline for every line with a tab (its sheet, the rows the schedule read, the
    columns of the stage production projected, with their columns) and a support for every table Python filed from the tab itself. Nothing in the
    contracts changes. Returns how many were written."""
    from ..ai import evidence_contract as ec
    from ..financial_common import cell_text
    from . import state as S
    made = 0
    for line in state.lines:
        if line.status == S.SKIPPED or not line.tab or line.headline:
            continue
        df, contract = (getattr(source, "dfs", None) or {}).get(line.tab), (getattr(source, "contracts", None) or {}).get(line.tab)
        if df is None or contract is None:
            continue
        attrs = df.attrs
        sheet = str(attrs.get("source_sheet_name") or "")
        stage = attrs.get("prompt_analysis_stage")
        cols = {str(c["date"]): int(c["col_idx"]) for c in attrs.get("normalized_columns") or [] if c.get("stage") == stage}
        if not sheet or not cols or "__source_row_idx" not in df.columns:
            continue
        rows = [int(r) for r in df["__source_row_idx"].tolist() if r == r]
        frame = frames(source).get(sheet)
        label_col = min(cols.values()) - 1
        if frame is not None and rows:
            first = cell_text(df.iloc[0, 0])
            label_col = next((c for c in range(min(cols.values())) if cell_text(frame.iat[rows[0], c]) == first), label_col)
        region = [min(rows), max(rows), max(0, label_col), max(cols.values())] if rows else []
        binding = S.Binding(id=state.next_binding_id(), line=line.name, role="headline", kind="breakdown", sheet=sheet,
                            range=range_text(tuple(region)) if region else "", header_row=None, label_col=label_col, period_cols=cols, stage=stage,
                            unit=float(attrs.get("source_multiplier") or 1), located_by=S.BY_PYTHON, status=S.IN_FORCE, account=line.tab,
                            title=str(attrs.get("block_title") or "")[:80], region=region)
        for p in contract.periods:
            binding.ties[p] = tie_status(contract.total(p, ec.BASIS_RAW), contract.total(p, ec.BASIS_ADJUSTED))
        state.bindings[binding.id] = binding
        line.headline = binding.id
        made += 1
        tables: Dict[str, List[Dict[str, Any]]] = {}
        for f in contract.facts:
            if f.get("role") == ec.ROLE_SUPPORT and f.get("basis") == ec.BASIS_SUPPORT:
                tables.setdefault(str(f.get("table")), []).append(f)
        for tid, facts in tables.items():
            region_s = parse_a1(str(facts[0].get("where") or ""))
            support = S.Binding(id=state.next_binding_id(), line=line.name, role="support", kind="other", sheet=str(facts[0].get("sheet") or sheet),
                                range=str(facts[0].get("where") or ""), stage=None, unit=1.0, located_by=S.BY_PYTHON, status=S.IN_FORCE, account=line.tab,
                                title=str(facts[0].get("table_title") or "")[:80], facts=[f["ref"] for f in facts], region=list(region_s) if region_s else [])
            by_period: Dict[str, List[Dict[str, Any]]] = {}
            for f in facts:
                by_period.setdefault(f["period"], []).append(f)
            for p, fs in by_period.items():
                subtotal = [f for f in fs if f.get("subtotal")]
                total = (subtotal[-1]["value"] if subtotal else sum(f["value"] for f in fs))
                assumed = any(f.get("period_assumed") for f in fs)
                support.ties[p] = tie_status(total, contract.total(p, ec.BASIS_ADJUSTED), _adjustment(source, line.tab, p), comparable=not assumed)
            state.bindings[support.id] = support
            line.supports.append(support.id)
            made += 1
    for row in state.map:
        row["lines"] = sorted({b.line for b in state.bindings.values() if b.sheet == row["sheet"]})
    return made


def bind(source: Any, state: Any, line: str, sheet: str, cells: str, role: str = "support", kind: str = "other", why: str = "",
         by: str = "agent") -> Dict[str, Any]:
    """A range of a sheet bound to a Financials line. Python reads the range (header row, label column, period columns, stage, unit) and says how it
    ties to the line's adjusted balance. A support is filed on the line's account as facts the writer may cite, whatever its tie; a headline other
    than Python's is recorded as a proposal for a person, never applied. Refused, with the reason: a line not in the state, a hidden sheet, a
    Financials sheet, a range that is empty or holds fewer than three figures (or no table of amounts), a range that overlaps one already bound to the
    line. A headline on a tab that has indicative adjusted columns, bound to another stage, is sent back once with the tab's stages; bound again it
    is kept as a proposal, with the agent's reason, for a person to see."""
    from . import state as S
    target = state.line(line)
    if target is None:
        raise _err("UNKNOWN_LINE", f"no Financials line '{line}' in the state")
    if role not in ("headline", "support"):
        raise _err("BAD_ARGS", "role is headline or support")
    _sheet_or_fail(source, sheet)
    if sheet in financial_sheets(source):
        raise _err("FINANCIALS_SHEET", f"'{sheet}' is the Financials itself: a line is bound to where it is read or supported, not to the Financials")
    region = parse_a1(cells)
    if region is None:
        raise _err("BAD_ARGS", f"'{cells}' is not an A1 range")
    python = state.headline_of(target)
    if role == "headline" and python is not None and python.sheet == sheet and python.region and list(region) == list(python.region):
        target.confirmed = by                       # Python's own range: the agent confirms the reading, nothing is read again
        state.trail.append({"step": state.steps, "phase": "bind", "node": "confirm", "line": target.name, "did": f"{sheet}!{python.range}", "gate": "the headline is Python's: confirmed"})
        return {"ok": True, "confirmed": python.id, "binding": python.to_dict()}
    for b in state.bindings_of(target.name):
        if b.sheet == sheet and b.region and _overlaps(region, b.region) and not (role == "headline" and b.role == "headline"):
            raise _err("OVERLAP", f"{sheet}!{range_text(region)} overlaps {b.id} ({b.role}, {b.sheet}!{b.range}) already bound to '{target.name}'")
    contract = (getattr(source, "contracts", None) or {}).get(target.tab) if target.tab else None
    periods = list(getattr(contract, "periods", None) or ([target.period] if target.period else []))
    table = _read_table(source, sheet, region, periods, as_shown=(by != "python"))
    if table is None:
        raise _err("NO_TABLE", f"Python could not read a table of amounts from {sheet}!{range_text(region)}: {_why_no_table(source, sheet, region)}")
    stages = sorted({str(c.get("stage")) for c in table["columns"] if c.get("stage")})
    binding = S.Binding(id=state.next_binding_id(), line=target.name, role=role, kind=kind or "other", sheet=sheet, range=range_text(region),
                        header_row=table["header_row"], label_col=table["label_col"],
                        period_cols={str(c["period"]): int(c["col"]) for c in table["columns"] if c.get("period") and not c.get("assumed")},
                        stage=stages[0] if len(stages) == 1 else (", ".join(stages) or None), unit=float(table["unit"]), located_by=by, why=str(why or "")[:240],
                        account=target.tab, title=str(table.get("title") or "")[:80], fingerprint=_fingerprint(table), region=list(region))
    binding.ties = _ties(source, target, table, binding.kind)
    read = {"title": table.get("title"), "columns": [{"letter": letter(c["col"]), "header": c.get("header"), "period": c.get("period"), "stage": c.get("stage"),
                                                     "assumed": bool(c.get("assumed"))} for c in table["columns"]],
            "rows": len(table["rows"]), "unit": table["unit"]}
    if role == "headline":
        info = stage_columns(source, sheet)
        if info["has_preferred"] and binding.stage != PREFERRED_STAGE:
            if not target.attempts.get("headline_gate"):
                target.attempts["headline_gate"] = 1
                binding.status, binding.note = S.REJECTED, f"sent back: '{sheet}' has indicative adjusted columns and this range is read as {binding.stage or 'no stage'}"
                state.bindings[binding.id] = binding
                state.trail.append({"step": state.steps, "phase": "bind", "node": "bind", "line": target.name, "did": f"{sheet}!{binding.range} headline", "gate": binding.note})
                return {"ok": False, "sent_back": binding.note, "stages": info, "binding": binding.to_dict(), "read": read,
                        "hint": "bind the indicative adjusted columns, or bind this again with the reason it is the headline"}
            binding.note = f"kept against the stage gate (the tab has indicative adjusted columns): {binding.why or 'no reason given'}"
        binding.status = S.PROPOSED
        target.confirmed = target.confirmed or "proposed"
        state.bindings[binding.id] = binding
        state.trail.append({"step": state.steps, "phase": "bind", "node": "bind", "line": target.name, "did": f"{sheet}!{binding.range} headline",
                            "gate": "proposed for a person (a headline is never changed by the agent)" + (f"; {binding.note}" if binding.note else "")})
        return {"ok": True, "proposed": binding.id, "binding": binding.to_dict(), "read": read}
    binding.status = S.IN_FORCE
    if contract is not None:
        binding.facts = _file_facts(contract, binding, table)
    else:
        binding.note = "the line has no tab: the range is kept in the state and not filed as evidence"
    target.supports.append(binding.id)
    state.bindings[binding.id] = binding
    for row in state.map:
        if row["sheet"] == sheet and target.name not in row["lines"]:
            row["lines"].append(target.name)
    state.trail.append({"step": state.steps, "phase": "bind", "node": "bind", "line": target.name, "did": f"{sheet}!{binding.range} support ({binding.kind})",
                        "gate": f"{binding.tie_summary() or 'no tie'}; {len(binding.facts)} fact(s) filed" + (f"; {binding.note}" if binding.note else "")})
    return {"ok": True, "binding": binding.to_dict(), "facts": binding.facts, "ties": binding.ties, "read": read,
            "rule": {p: WRITE_RULE.get(t.get("status"), "") for p, t in binding.ties.items()}}


def unbind(source: Any, state: Any, binding_id: str, by: str = "agent", why: str = "") -> Dict[str, Any]:
    """Take a binding back. The agent takes back only its own; a person may reject any (Python's reading stays in the evidence: only its binding is
    marked, because the contract is the extractor's)."""
    from . import state as S
    b = state.bindings.get(str(binding_id))
    if b is None:
        raise _err("UNKNOWN_BINDING", f"no binding {binding_id!r}")
    if by == S.BY_AGENT and b.located_by != S.BY_AGENT:
        raise _err("NOT_YOURS", f"{b.id} was bound by {b.located_by}: the agent takes back only what it bound")
    removed = 0
    if b.located_by == S.BY_AGENT and b.role == "support":
        contract = (getattr(source, "contracts", None) or {}).get(b.account)
        removed = _unfile(contract, b.id) if contract is not None else 0
    b.status, b.note = S.REJECTED, (f"rejected by {by}" + (f": {why}" if why else ""))
    line = state.line(b.line)
    if line is not None and b.id in line.supports:
        line.supports.remove(b.id)
    state.trail.append({"step": state.steps, "phase": "person" if by == S.BY_PERSON else "bind", "node": "unbind", "line": b.line, "did": b.id, "gate": f"{removed} fact(s) taken out"})
    return {"ok": True, "binding": b.id, "facts_removed": removed}


def refile_bindings(source: Any, state: Any) -> List[str]:
    """After a session is reopened (or the workbook read again): every support the agent bound is read again and filed as facts, in the order it was
    bound, so its refs come out as they were; a range that now reads differently is marked stale and filed nowhere. Returns the stale ids."""
    from . import state as S
    stale: List[str] = []
    for b in sorted(state.bindings.values(), key=lambda x: int(x.id[1:]) if x.id[1:].isdigit() else 0):
        if b.located_by != S.BY_AGENT or b.role != "support" or b.status != S.IN_FORCE or not b.region:
            continue
        line = state.line(b.line)
        contract = (getattr(source, "contracts", None) or {}).get(b.account) if b.account else None
        table = _read_table(source, b.sheet, tuple(b.region), list(getattr(contract, "periods", None) or []), as_shown=True)   # the agent's own bindings
        if table is None or _fingerprint(table) != b.fingerprint or line is None:
            b.status, b.note = S.STALE, "the range reads differently since it was bound: bind it again"
            stale.append(b.id)
            continue
        if contract is not None and not any(f.get("binding") == b.id for f in contract.facts):
            b.facts = _file_facts(contract, b, table)
    return stale
