"""Find and read the two bridge tables of a databook that are not accounts: quality of earnings (QoE) and net assets (NAV) (2026-12-14, agent.nav_qoe).

A balance-sheet or income-statement account is a schedule tab matched to a line of the Financials. A QoE or NAV table is a different thing: a short bridge
that starts from a total of the Financials (reported EBITDA, total equity), adds lines the team has judged (illustrative accounting adjustments,
normalisations) down to an adjusted figure, ties that figure back to the Financials in a CHECK row that reads 0, and then lists other considerations that
are not summed. On the one databook this was written from the table is on a tab of its own, formula-linked to the Financials, with a Note column and
some hidden rows, and the figures the team judged are typed in, not calculated. Of the 23 databooks reachable when this was planned, 2 had such a tab.

So the work is in this order, and the order is the cost:
  1. shortlist(frames): which tabs look like one, from LABELS ALONE, on frames the profile already read (no second read of the workbook). A label that
     appears in nearly every databook ("示意性调整" heads a column of each period tab) is never enough by itself.
  2. read_bridge(): only for a shortlisted tab, read it twice, once with formulas and once with the stored values (every other reader of this repo
     reads values only). What the sheet hides and what is another company's comes with the frame (V2, 2026-12-22: visibility.LeftOut, the one mark
     every reader goes by; this module read the hidden rows from the XML by itself, no hidden column, and a remark in one came out as an item's reason).
  3. the CHECK row decides: a candidate with no CHECK row, or one that does not read 0, is a candidate, not a bridge.
Python reads; nothing here calls a model. More than one tab that passes is not chosen between: no page is made, and the delivery says so.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

from .visibility import LeftOut, left_out

KINDS = ("QoE", "NAV")
#: a bridge tab is short; a tab with more labelled rows than this is a schedule that happens to use the words
MAX_ROWS = 120
MAX_COLS = 12
#: the CHECK row of a bridge reads 0 up to rounding of the unit the table is in (thousands)
CHECK_TOLERANCE = 0.5

#: the heading of the lines a bridge lists under its adjusted figure without adding them. ai/bridge_contract.py reads it too: the adjusted figure is the last total ABOVE
#: this heading, because the tax or other exposure listed under it has a total of its own (a SUM) and is not what the table adjusts to (neon, 2026-12-14, the real example)
CONSIDERATIONS = re.compile(r"other\s+considerations?|其他考虑|其他事项|其他考慮", re.I)

#: label classes, listed from the most specific to the least: a label counts for the FIRST class it matches, so one cell is never two pieces of evidence.
#: A tab is a candidate for a kind when it has the kind's key class and at least MIN_CLASSES distinct classes in all. Left out on purpose: "示意性调整"
#: (it heads a column of the period tab of almost every databook) and a total of equity (every balance sheet has one); the Financials tab itself, which
#: has EBITDA and an adjusted EBITDA, is left out by name (see shortlist) because it is what a bridge ties to, not a bridge.
_CLASSES: Dict[str, Dict[str, "re.Pattern[str]"]] = {
    "QoE": {
        "adjusted": re.compile(r"adjusted\s+ebitda|调整后\s*ebitda|ebitda\s*调整后|调整后息税|調整後\s*ebitda", re.I),
        "normalised": re.compile(r"normali[sz]|正常化|标准化", re.I),
        "quality": re.compile(r"quality\s+of\s+earnings|盈利质量|盈利品质|盈利質量|\bqoe\b", re.I),
        "considerations": CONSIDERATIONS,
        "ebitda": re.compile(r"ebitda|息税折旧摊销前|息税折旧|息稅折舊", re.I),
    },
    "NAV": {
        "adjusted": re.compile(r"adjusted\s+(?:nav|net\s+assets?)|调整后净资产|調整後淨資產|示意性调整后净资产", re.I),
        "considerations": CONSIDERATIONS,
        "nav": re.compile(r"net\s+assets?|\bnav\b|净资产|淨資產", re.I),
    },
}
_KEY_CLASS = {"QoE": "ebitda", "NAV": "nav"}
#: NAV has three classes in all, so 3 would need every one of them and any label worded another way would lose the tab; the CHECK row is the real test
MIN_CLASSES = {"QoE": 3, "NAV": 2}
#: the Financials tab ties the bridges and is not one; the profile knows which tab it is, and this is the name when the caller does not say
#: a tab that is simply called what the table is is a candidate whatever its labels say (the example's tabs are called QoE and NAV); the CHECK row still decides
_NAME = {"QoE": re.compile(r"^\s*(?:qoe|quality\s+of\s+earnings|盈利质量(?:分析)?|盈利品质|盈利質量)\s*$", re.I),
         "NAV": re.compile(r"^\s*(?:nav|net\s+assets?|净资产(?:分析)?|淨資產)\s*$", re.I)}
_FINANCIALS_NAME = re.compile(r"^\s*(?:financials?|财务报表|財務報表|财务数据)\s*$", re.I)
_CHECK = re.compile(r"\bcheck\b|核对|核對|检查|檢查|校验|校驗", re.I)       # not 差异: any variance table has a row of that name
_UNIT = re.compile(r"(?:cny|rmb|人民币|人民幣)[^\n]{0,12}|'000|千元|万元|萬元|百万元|百萬元|in\s+(?:thousands|millions)", re.I)
_NOTE_HEADER = re.compile(r"^\s*(?:notes?|注释|注釋|附注|附註|备注)\s*$", re.I)
_SHEET_REF = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_.一-鿿]+))!")
_FORMULA_SUM = re.compile(r"^=\s*sum\(", re.I)
#: a formula that is made of cells of its own sheet only (=D9+D11): the row is worked out from the rows above it, so it is a total of them like a SUM
_FORMULA_LOCAL = re.compile(r"^=[^!]*(?<![A-Za-z$])\$?[A-Z]{1,3}\$?\d+(?![\d(])[^!]*$")


_OTHER_SHEET_REF = re.compile(r"(?:'(?:[^']|'')+'|[A-Za-z0-9_.一-鿿]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?")
#: a cell of another sheet less one of this sheet, or the other way round, and nothing else: what a control cell is, with or without a word beside it
_CONTROL = re.compile(r"^=\s*(?:{o}\s*-\s*{c}|{c}\s*-\s*{o})\s*$".format(o=r"\+?(?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fff]+)!\$?[A-Z]{1,3}\$?\d+", c=r"\+?\$?[A-Z]{1,3}\$?\d+"))
_CELL_RANGE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")


def local_rows(formula: str) -> List[int]:
    """The rows of the table's own sheet a formula reads (=D14+D18 -> [14, 18]; =SUM(D7:D9) -> [7, 8, 9]); a cell of another sheet is not one of them."""
    text = _OTHER_SHEET_REF.sub("", formula or "")
    rows: List[int] = []
    for m in _CELL_RANGE.finditer(text):
        first = int(m.group(2))
        last = int(m.group(4)) if m.group(4) else first
        for n in range(min(first, last), max(first, last) + 1):
            if n not in rows:
                rows.append(n)
    return rows


@dataclass
class Candidate:
    kind: str
    sheet: str
    score: int
    classes: List[str]
    rows: int


@dataclass
class BridgeRow:
    row: int
    label: str
    note: str = ""
    values: Dict[str, Optional[float]] = field(default_factory=dict)
    formulas: Dict[str, str] = field(default_factory=dict)
    formats: Dict[str, str] = field(default_factory=dict)          # the cell's number format where it says per cent ("0.0%"); a figure kept as 0.325 is shown 32.5%
    texts: Dict[str, str] = field(default_factory=dict)            # a text in a value column ("[ - ]", "n/a"): shown as it is
    refs: List[str] = field(default_factory=list)
    kind: str = "line"                     # header | line | subtotal | check | blank
    hidden: bool = False
    # how the databook itself draws the row, read off its label cell (2026-12-15: the team's page is the databook's table with the databook's own bold, italic,
    # indent and fill). Keys: bold, italic, indent (levels), filled (a fill that is not white), blue (an explicit blue font). {} when the cell carries none of it.
    # Only the page's drawing reads it; no fact or check does.
    style: Dict[str, Any] = field(default_factory=dict)
    # what the databook itself says beside the row, in columns to the right of the periods (a remark, a reason): the text cells there, joined, as written. "" when there is none.
    # Only the page's schedule reads it (as the cause of an item, said to be the databook's own); no fact and no check does.
    remark: str = ""


@dataclass
class Bridge:
    kind: str
    sheet: str
    label_col: str
    note_col: str
    value_cols: List[str]
    periods: Dict[str, str]
    rows: List[BridgeRow]
    check_rows: List[int]
    check_ok: Optional[bool]               # None: there is no CHECK row; False: one reads other than 0
    ties_to: List[str]                     # the sheets the formulas of the table read from
    evidence: List[str] = field(default_factory=list)
    unit: str = ""                         # the unit the table says it is in ("CNY'000", "人民币千元"), from the cells above its first figure; "" when it does not say
    note_header: str = ""                  # what the databook calls the note column ("注释", "Note"); "" when it has none

    @property
    def ok(self) -> bool:
        """A bridge found by itself is a table with a CHECK row that reads 0: that row is what ties it to the Financials, and a tab that has the words and no
        such row is a schedule. A block an agent bound may have no CHECK row (check_ok is None); it is the agent's to defend, and the page shows that none was found."""
        return bool(self.rows) and bool(self.value_cols) and self.check_ok is True

    def hidden_with_values(self) -> List[BridgeRow]:
        return [r for r in self.rows if r.hidden and any(v not in (None, 0, 0.0) for v in r.values.values())]

    def names_the_measure(self, label: str) -> bool:
        """Whether a label names what the table is about (EBITDA for a QoE, net assets for a NAV): the table's adjusted figure is a total of that, and a total of
        something else that sits beside it (the revenue the margin is of) is not it."""
        pattern = _CLASSES[self.kind][_KEY_CLASS[self.kind]]
        return bool(label and pattern.search(label))

    def rows_adding_up_to(self, total_row: int) -> Optional[List[int]]:
        """The sheet rows of the lines a total is worked out from, by its own formulas: what it reads, and what the subtotals it reads read, down to the lines (a row with
        no formula, or one that only restates another cell, =-F7). None when the total reads no row of this sheet (its figures were typed): the caller then has only the
        position of the rows to go by. Hidden rows are followed too, so a figure the page does not draw is among them and the check against the total says so."""
        by_row = {r.row: r for r in self.rows}

        def reads(row: BridgeRow) -> List[int]:
            out: List[int] = []
            for f in row.formulas.values():
                out += [n for n in local_rows(f) if n != row.row and n not in out]
            return out

        def restates(row: BridgeRow) -> bool:
            return bool(row.formulas) and not any(_FORMULA_SUM.match(f) for f in row.formulas.values()) and all(len(local_rows(f)) <= 1 for f in row.formulas.values())

        total = by_row.get(total_row)
        if total is None or not reads(total):
            return None
        leaves: List[int] = []
        seen = {total_row}
        stack = list(reads(total))
        while stack:
            n = stack.pop(0)
            row = by_row.get(n)
            if n in seen or row is None:
                continue
            seen.add(n)
            if row.kind in ("header", "blank", "check"):
                continue
            if row.kind == "subtotal" and reads(row) and not restates(row):
                stack += reads(row)
            else:
                leaves.append(n)
        return sorted(leaves)

    def rows_read_by(self, total_row: int) -> List[int]:
        """Every sheet row a total's formulas read, down through the subtotals they read, whatever the row is: a row whose value cells are empty, or that holds a label and no
        figure, is read too (rows_adding_up_to leaves those out, because it names the lines that carry a figure). The page uses it for one thing, a hidden row the totals read that
        holds nothing the contract could cite (2026-12-17): the formula is the evidence that the row is one of the total's lines. [] when the total reads no row of this sheet."""
        by_row = {r.row: r for r in self.rows}
        total = by_row.get(total_row)
        if total is None:
            return []

        def reads(row: BridgeRow) -> List[int]:
            out: List[int] = []
            for f in row.formulas.values():
                out += [n for n in local_rows(f) if n != row.row and n not in out]
            return out
        found: List[int] = []
        seen = {total_row}
        stack = list(reads(total))
        while stack:
            n = stack.pop(0)
            row = by_row.get(n)
            if n in seen or row is None:
                continue
            seen.add(n)
            found.append(n)
            if row.kind == "subtotal":
                stack += reads(row)
        return sorted(found)

    def consideration_heading(self) -> Optional[int]:
        """The sheet row of the heading of the lines the table lists without adding them ("Other considerations"), among the rows a reader sees; None when it has none.
        The contract builder asks the table for it, so ai/ does not import this reader (test_bridges.TheFlag)."""
        return next((r.row for r in self.visible_rows() if r.label and CONSIDERATIONS.search(r.label)), None)

    def visible_rows(self) -> List[BridgeRow]:
        """The rows a reader of the workbook sees: not hidden, not blank, not the CHECK row. The page draws these and the contract's figures come from these,
        so a sentence cannot rest on a figure the page does not show."""
        return [r for r in self.rows if not r.hidden and r.kind not in ("blank", "check")]


@dataclass
class Located:
    bridges: Dict[str, Bridge] = field(default_factory=dict)
    candidates: List[Candidate] = field(default_factory=list)
    ambiguous: Dict[str, List[str]] = field(default_factory=dict)       # kind -> sheets that all passed
    unconfirmed: Dict[str, List[Tuple[str, str]]] = field(default_factory=dict)       # kind -> (sheet that reads as the table, why it was not taken)


# ---------------------------------------------------------------------------------------------------------------------------
# 1. the shortlist: labels only, on frames that are already read
# ---------------------------------------------------------------------------------------------------------------------------
def _text(value: Any) -> str:
    if value is None:
        return ""
    try:
        if value != value:                  # NaN
            return ""
    except Exception:                        # noqa: BLE001
        pass
    return re.sub(r"\s+", " ", str(value)).strip()


def _labels(block: Any) -> List[str]:
    """The text cells of a block, as labels: a number is a figure, not a label."""
    return [t for t in (_text(v) for v in block.to_numpy().ravel().tolist() if isinstance(v, str)) if t and len(t) <= 80]


def _class_of(kind: str, label: str) -> Optional[str]:
    for name, pattern in _CLASSES[kind].items():
        if pattern.search(label):
            return name
    return None


def _scan(frames: Dict[str, Any], visible: Optional[Iterable[str]], exclude: Iterable[str]) -> Iterable[Tuple[str, Any, List[str], str, List[str]]]:
    """(sheet, frame, labels, kind, classes found) for every tab a bridge could be on and every kind."""
    allowed = None if visible is None else set(visible)
    skip = set(exclude)
    for sheet, frame in frames.items():
        if (allowed is not None and sheet not in allowed) or sheet in skip or (not skip and _FINANCIALS_NAME.match(sheet)):
            continue
        try:
            head = frame.iloc[:MAX_ROWS, :MAX_COLS]
            labels = _labels(head)
        except Exception:                    # noqa: BLE001 -- a frame that cannot be read is not a candidate
            continue
        if not labels or len(frame.index) > 4 * MAX_ROWS:
            continue                          # empty, or a schedule: a bridge tab is short
        for kind in KINDS:
            found = sorted({_class_of(kind, t) for t in labels} - {None})
            if _NAME[kind].match(str(sheet)):
                found = sorted(set(found) | {"name"})
            yield sheet, frame, labels, kind, found


def shortlist(frames: Dict[str, Any], visible: Optional[Iterable[str]] = None, exclude: Iterable[str] = ()) -> List[Candidate]:
    """The tabs that look like a QoE or a NAV bridge, best first. `frames` is {sheet: DataFrame read with header=None} (inspector.load_workbook_frames);
    `visible` limits it to visible sheets when given, `exclude` names the Financials tab (the profile knows it; a tab called
    Financials is left out when it is not given). Nothing is opened."""
    out = [Candidate(kind, sheet, len(found), found, len(frame.index)) for sheet, frame, _labels, kind, found in _scan(frames, visible, exclude)
           if "name" in found or (_KEY_CLASS[kind] in found and len(found) >= MIN_CLASSES[kind])]
    out.sort(key=lambda c: (-c.score, c.rows, c.sheet))
    return out


def near_misses(frames: Dict[str, Any], visible: Optional[Iterable[str]] = None, exclude: Iterable[str] = ()) -> List[Candidate]:
    """Tabs that have a kind's key word and fewer other kinds of label than a candidate needs: what to look at when a table the team has is not found."""
    out = [Candidate(kind, sheet, len(found), found, len(frame.index)) for sheet, frame, _labels, kind, found in _scan(frames, visible, exclude)
           if "name" not in found and _KEY_CLASS[kind] in found and len(found) < MIN_CLASSES[kind]]
    out.sort(key=lambda c: (-c.score, c.rows, c.sheet))
    return out


def why(frames: Dict[str, Any], sheet: str, limit: int = 40) -> Dict[str, Any]:
    """For one tab: per kind, which label matched which class and which classes had no label, and the first labels that matched nothing. Labels only,
    no figures; they may carry a name, so this is for the person who owns the book."""
    frame = frames.get(sheet)
    if frame is None:
        return {}
    labels = _labels(frame.iloc[:MAX_ROWS, :MAX_COLS])
    out: Dict[str, Any] = {"rows": len(frame.index), "kinds": {}}
    for kind in KINDS:
        hits: Dict[str, List[str]] = {}
        for t in labels:
            c = _class_of(kind, t)
            if c:
                hits.setdefault(c, []).append(t)
        out["kinds"][kind] = {"matched": hits, "missing": [c for c in _CLASSES[kind] if c not in hits], "needs": MIN_CLASSES[kind], "key": _KEY_CLASS[kind]}
    out["unmatched"] = [t for t in labels if not any(_class_of(k, t) for k in KINDS)][:limit]
    return out


# ---------------------------------------------------------------------------------------------------------------------------
# 2. reading a shortlisted tab
# ---------------------------------------------------------------------------------------------------------------------------
def _without(grid: List[List[Any]], marks: LeftOut) -> List[List[Any]]:
    """A block without the columns the sheet hides and the cells of another company. The rows it hides stay: a total counts them, and each is marked (BridgeRow.hidden)."""
    theirs = {(r, c) for r, first, last, _whose in marks.theirs for c in range(first, last + 1)}
    return [[None if c in marks.cols or (r, c) in theirs else v for c, v in enumerate(row)] for r, row in enumerate(grid)]


def _refs(formula: str) -> List[str]:
    names = []
    for quoted, bare in _SHEET_REF.findall(formula or ""):
        name = (quoted.replace("''", "'") if quoted else bare)
        if name and name not in names:
            names.append(name)
    return names


def _number(value: Any) -> Optional[float]:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value) if value == value else None
    return None


def _date_label(value: Any) -> Any:
    """A date cell as the label it is (2024-09-30); anything else as it came."""
    import datetime as _dt
    if isinstance(value, _dt.datetime):
        return value.date().isoformat() if (value.hour, value.minute, value.second) == (0, 0, 0) else value.isoformat(sep=" ")
    if isinstance(value, _dt.date):
        return value.isoformat()
    return value


def _column_letter(index: int) -> str:
    from openpyxl.utils import get_column_letter
    return get_column_letter(index)


def _read_grid(path: str, sheet: str, max_row: int, max_col: int) -> Tuple[List[List[Any]], List[List[Any]], List[List[str]]]:
    """(formulas, values, number formats) of the top-left block, as lists of rows; formulas are the cell text ("=Financials!F100"), values the stored
    result, the formats the cell's number format ("General", "0.0%")."""
    from openpyxl import load_workbook

    def block(data_only: bool, attr: str = "value") -> List[List[Any]]:
        wb = load_workbook(path, read_only=True, data_only=data_only)
        try:
            ws = wb[sheet]
            return [[getattr(c, attr, None) for c in row] for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col)]
        finally:
            wb.close()
    return block(False), block(True), block(True, "number_format")


def _color_kind(color: Any) -> str:
    """"white", "blue", "other" or "" for an openpyxl colour: an explicit RGB is read, a theme colour is only told apart as white when it is theme 0 untinted (the
    window colour) and as blue when it is accent 1; anything else is "other" and a missing colour is ""."""
    try:
        if color is None:
            return ""
        kind = getattr(color, "type", None)
        if kind == "rgb":
            rgb = str(color.rgb or "")[-6:].upper()
            if len(rgb) != 6:
                return ""
            r, g, b = (int(rgb[i:i + 2], 16) for i in (0, 2, 4))
            if r > 245 and g > 245 and b > 245:
                return "white"
            return "blue" if b > r + 40 and b > g else "other"
        if kind == "theme":
            theme, tint = int(color.theme or 0), float(getattr(color, "tint", 0) or 0)
            if theme == 0 and tint == 0:
                return "white"
            return "blue" if theme == 4 else "other"
        return "other" if kind == "indexed" and int(color.indexed or 64) not in (64, 65) else ""
    except Exception:                        # noqa: BLE001
        return ""


def _cell_style(cell: Any) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    try:
        font, fill, align = cell.font, cell.fill, cell.alignment
        if font is not None and font.b:
            out["bold"] = True
        if font is not None and font.i:
            out["italic"] = True
        if font is not None and _color_kind(font.color) == "blue":
            out["blue"] = True
        if fill is not None and fill.fill_type == "solid" and _color_kind(fill.fgColor) not in ("white", ""):
            out["filled"] = True
        if align is not None and int(align.indent or 0) > 0:
            out["indent"] = int(align.indent)
    except Exception:                        # noqa: BLE001 -- a cell whose style cannot be read is drawn as a plain one
        return {}
    return out


def _read_styles(path: str, sheet: str, max_row: int, max_col: int) -> List[List[Dict[str, Any]]]:
    """Per cell of the top-left block, how the databook draws it (_cell_style); [] when the sheet cannot be read this way."""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb[sheet]
            return [[_cell_style(c) for c in row] for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col)]
        finally:
            wb.close()
    except Exception:                        # noqa: BLE001
        return []


def read_bridge(path: str, sheet: str, kind: str, marks: LeftOut) -> Optional[Bridge]:
    """Read one tab as a bridge of `kind`; None when it has no label column with numbers beside it.

    `marks`: what the tab's frame leaves out, asked of the caller each time (looked up here, it knew nothing of another company's cells). A hidden column
    and another company's cells are not read. A hidden row is one of the table's rows, for its totals and its CHECK, and says nothing: which column is
    which, the periods, the unit and the remarks are read from the rows the sheet shows."""
    try:
        formulas, values, formats = (_without(grid, marks) for grid in _read_grid(path, sheet, MAX_ROWS, MAX_COLS))
    except Exception:                        # noqa: BLE001 -- unreadable: not a bridge
        return None
    rows_f, rows_v, rows_n = formulas, values, formats
    if not rows_v:
        return None
    # V2, 2026-12-21: a cell Excel holds as a date is a label like any text one. A date-typed header was read as no label at all: the page drew the databook's own header
    # row a second time under its own, and the column was headed "2024-09-30 00:00:00" (the synthetic databook's NAV tab, whose header is a date cell as many real ones are).
    rows_v = [[_date_label(v) for v in r] for r in rows_v]
    width = max(len(r) for r in rows_v)
    hidden = [i in marks.rows for i in range(len(rows_v))]
    seen = [r for r, is_hidden in zip(rows_v, hidden) if not is_hidden]

    def num_count(col: int) -> int:
        return sum(1 for r in seen if col < len(r) and _number(r[col]) is not None)

    def text_count(col: int) -> int:
        return sum(1 for r in seen if col < len(r) and isinstance(r[col], str) and _text(r[col]))

    label_idx = max(range(width), key=lambda c: (text_count(c), -c), default=0)
    if text_count(label_idx) < 3:
        return None
    # the Note column is named by its header ("Note", "注释"); its entries are numbers (1, 2, 3) and would pass for a column of figures
    note_idx = next((c for c in range(label_idx + 1, width)
                     if any(c < len(r) and isinstance(r[c], str) and _NOTE_HEADER.match(_text(r[c])) for r in seen)), -1)
    value_idx = [c for c in range(label_idx + 1, width) if c != note_idx and num_count(c) >= 3]
    if not value_idx:
        return None
    note_header = next((_text(r[note_idx]) for r in seen if 0 <= note_idx < len(r) and isinstance(r[note_idx], str) and _NOTE_HEADER.match(_text(r[note_idx]))), "")
    styles = _read_styles(path, sheet, MAX_ROWS, MAX_COLS)
    # A row of control cells nobody labelled: each figure of it is a cell of another sheet less one of this table's. Two databooks keep their control over the headers, beside the
    # title or beside nothing, and no page was made of either table (the hand-over of 671045f, F15). A typed 0 is no control, and a labelled row under the headers is a line.
    control: set = set()
    for i, r in enumerate(rows_v):
        figures = [c for c in value_idx if c < len(r) and _number(r[c]) is not None]
        if not figures:
            continue
        labelled = label_idx < len(r) and bool(_text(r[label_idx]))
        by_formula = all(c < len(rows_f[i]) and _CONTROL.match(str(rows_f[i][c])) for c in figures)
        over_the_table = len(control) == sum(1 for before in rows_v[:i] if any(_number(before[c]) is not None for c in value_idx if c < len(before)))
        if by_formula and (not labelled or (over_the_table and all(abs(_number(r[c])) <= CHECK_TOLERANCE for c in figures))):
            control.add(i)
    # the period labels: the nearest text above the first numeric row, per value column
    first_numeric = next((i for i, r in enumerate(rows_v) if not hidden[i] and i not in control and any(_number(r[c]) is not None for c in value_idx if c < len(r))), 0)
    periods: Dict[str, str] = {}
    for c in value_idx:
        for i in range(first_numeric - 1, -1, -1):
            label = _text(rows_v[i][c]) if c < len(rows_v[i]) and not hidden[i] else ""
            if label:
                periods[_column_letter(c + 1)] = label
                break
    out: List[BridgeRow] = []
    for i, (rf, rv, rn) in enumerate(zip(rows_f, rows_v, rows_n)):
        number = i + 1
        label = _text(rv[label_idx]) if label_idx < len(rv) else ""
        vals = {_column_letter(c + 1): _number(rv[c]) if c < len(rv) else None for c in value_idx}
        fms = {_column_letter(c + 1): str(rf[c]) for c in value_idx if c < len(rf) and isinstance(rf[c], str) and str(rf[c]).startswith("=")}
        refs: List[str] = []
        for f in fms.values():
            refs += [n for n in _refs(f) if n not in refs]
        fmts = {_column_letter(c + 1): str(rn[c]) for c in value_idx if c < len(rn) and "%" in str(rn[c] or "")}
        words = {_column_letter(c + 1): _text(rv[c]) for c in value_idx if c < len(rv) and isinstance(rv[c], str) and _text(rv[c])}
        has_numbers = any(v is not None for v in vals.values())
        if not label and not has_numbers:
            kind_of = "blank"
        elif has_numbers and (_CHECK.search(label) or i in control):
            kind_of = "check"
        elif not has_numbers and not words:
            kind_of = "header"
        elif any(_FORMULA_SUM.match(f) or _FORMULA_LOCAL.match(f) for f in fms.values()):
            kind_of = "subtotal"
        else:
            kind_of = "line"
        note = _text(rv[note_idx]) if 0 <= note_idx < len(rv) else ""
        row_styles = styles[i] if i < len(styles) else []
        style = dict(row_styles[label_idx]) if label_idx < len(row_styles) else {}
        # A row with a label and no figures counts too (a real databook has a long remark beside a label-only row under its items, 2026-12-16), but only below the
        # first row with figures: above it the text to the right is a column title, not a remark.
        remarkable = not hidden[i] and (kind_of in ("line", "subtotal") or (kind_of == "header" and i > first_numeric and bool(label)))
        beside = " ".join(dict.fromkeys(_text(rv[c]) for c in range(max(value_idx) + 1, len(rv)) if c != note_idx and isinstance(rv[c], str) and len(_text(rv[c])) >= 4
                                        and not _CHECK.search(_text(rv[c])))) if remarkable else ""
        out.append(BridgeRow(number, label, note, vals, fms, fmts, words, refs, kind_of, hidden[i], style, beside))
    while out and out[-1].kind == "blank":
        out.pop()
    while out and out[0].kind == "blank":
        out.pop(0)
    checks = [r for r in out if r.kind == "check"]
    check_ok: Optional[bool] = None
    if checks:
        check_ok = all(abs(v) <= CHECK_TOLERANCE for r in checks for v in r.values.values() if v is not None)
    ties: List[str] = []
    for r in out:
        ties += [n for n in r.refs if n != sheet and n not in ties]
    evidence = [f"label column {_column_letter(label_idx + 1)}, value columns {', '.join(_column_letter(c + 1) for c in value_idx)}",
                f"{len(out)} rows, {sum(1 for r in out if r.hidden)} hidden", f"reads from: {', '.join(ties) or 'nothing (values only)'}"]
    unit = ""
    for rv, is_hidden in list(zip(rows_v, hidden))[:max(first_numeric, 1)]:
        for cell in () if is_hidden else rv:
            if isinstance(cell, str):
                found = _UNIT.search(_text(cell))
                if found and len(_text(cell)) <= 40:
                    unit = _text(cell)
                    break
        if unit:
            break
    return Bridge(kind, sheet, _column_letter(label_idx + 1), _column_letter(note_idx + 1) if note_idx >= 0 else "", [_column_letter(c + 1) for c in value_idx],
                  periods, out, [r.row for r in checks], check_ok, ties, evidence, unit, note_header)


# ---------------------------------------------------------------------------------------------------------------------------
# 3. the whole thing
# ---------------------------------------------------------------------------------------------------------------------------
def _why_not(bridge: Optional[Bridge]) -> str:
    """What a tab that reads as the table lacks to be taken for it, in words for the person who has the workbook open."""
    if bridge is None:
        return f"no column of labels with figures beside it was found in its first {MAX_ROWS} rows and {MAX_COLS} columns"
    if not bridge.check_rows:
        return ("nothing in its first {} columns holds the table to the Financials: a row called CHECK, or a cell that is a cell of the Financials less one of the table, by formula"
                .format(MAX_COLS))
    off = max((abs(v) for r in bridge.rows if r.row in bridge.check_rows for v in r.values.values() if v is not None), default=0.0)
    return f"its control (row {', '.join(map(str, bridge.check_rows))}) reads {off:,.1f}, not 0"


def locate(path: str, frames: Dict[str, Any], visible: Optional[Sequence[str]] = None, financials_sheet: str = "") -> Located:
    """Shortlist by labels, read each shortlisted tab, keep the ones whose CHECK row reads 0, and say of the others what was missing. With nothing shortlisted (most databooks) this opens nothing
    but the frames it is given, the report's own (workbook/scope.py)."""
    if visible is None:
        try:
            from .visibility import visible_sheet_names
            visible = visible_sheet_names(path)
        except Exception:                    # noqa: BLE001
            visible = None
    result = Located(candidates=shortlist(frames, visible, [financials_sheet] if financials_sheet else ()))
    for kind in KINDS:
        passed = []
        for cand in (c for c in result.candidates if c.kind == kind):
            bridge = read_bridge(path, cand.sheet, kind, marks=left_out(frames[cand.sheet]))
            if bridge is not None and bridge.ok:
                passed.append(bridge)
            else:
                result.unconfirmed.setdefault(kind, []).append((cand.sheet, _why_not(bridge)))
        if len(passed) == 1:
            result.bridges[kind] = passed[0]
        elif len(passed) > 1:
            # more than one tab passes: not guessed. The caller shows the sheets and the agent or the person chooses.
            result.ambiguous[kind] = [b.sheet for b in passed]
    return result
