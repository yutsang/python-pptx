"""Whose a cell of a workbook is, as the workbook itself says it (2026-12-22).

A databook can hold the tables of several companies, a tab each or one under the other on the same tab, each titled "Accounts receivable -
<company>". A title is known by where it stands: over the figures of a table, with nothing else on its row but a unit or a date. One table can
also hold several companies, told apart by a column that names them or by a row of headers, and a Financials sheet names the one it is of.

Before the second run on a real databook every text written "A - B" was taken for one, wherever it stood. A tenant in a list, a remark, a
lease term "from - to" each began "another entity's block", and everything below it stopped being evidence. The same reading compared such
a text with the plain one beside it on the row and failed, so on a tenancy list read_cells, search_workbook and pin_evidence answered with
an exception.

This module reads what the sheet says. What follows from it for a report on one of the companies is decided once, in workbook/scope.py."""
from __future__ import annotations

import re
from functools import lru_cache
from typing import Any, Dict, FrozenSet, Iterable, List, NamedTuple, Optional, Set, Tuple

#: a title may stand apart from its table: this many rows between the two at most
TITLE_GAP = 3
#: and this many columns to the side
TITLE_SIDE = 2


class Title(NamedTuple):
    row: int
    col: int
    name: str                                   # "Accounts receivable - Alder Logistics" gives Alder Logistics
    subject: str                                # and is about accounts receivable (as key_of writes it)


def is_a_time(text: str) -> bool:
    """Whether what a title says after its dash is when and not who: a date, a period, or the blank date of a template ("ZZ ZZZ 20ZZ"). Three of
    five databooks at hand have such a remark, and the page offered it as the entity's name."""
    from ..ai.figures import period_mentions
    from .schedules import parse_date
    from .supporting import _is_template
    return bool(parse_date(text) or any(m["kind"] in ("date", "month") for m in period_mentions(text)) or _is_template({"title": text}))


#: what stands between the two sides of a title
_DASH = re.compile(r"\s[-\u2013]\s")
#: "(continued)" after a title: the same table going on
_GOES_ON = re.compile(r"(?:\s*[(（\[]\s*|\s+|^)(?:续|續|continued|cont'd|cont\.)\s*[)）\]]?\s*$", re.I)
#: a way of cutting the figures, no company: "按项目", "by project", "Per customer"
_A_CUT = re.compile(r"按|(?:by|per|By|Per)\s+[a-z]")
#: a header that says the names under it are companies: "Company", "Entity name", "Landlord", "公司名称", "所属主体"
_COMPANIES = re.compile(r"(?:legal |group |owning |property )?(?:entity|company|landlord|lessor|owner)(?: name| code)?|(?:所属|项目|签约|集团)?(?:公司|主体|实体|法人|出租人|出租方|业主)(?:名称|简称|全称|代码)?", re.I)
#: the same in front of the name, in one cell: "Company: Alder Logistics"
_SAID_TO_BE = re.compile(rf"^\s*(?:{_COMPANIES.pattern})\s*[:\uff1a]\s*", re.I)
#: a statement's name
_STATEMENT = re.compile(r"balance sheet|income statement|profit (?:and|or) loss|financial position|资产负债表|資產負債表|利润表|利潤表|损益表|損益表", re.I)
#: what makes a name a legal one, at its end
_LEGAL = re.compile(r"(?:[\s,]*\b(?:co\.?\s*,?\s*ltd|company\s+limited|limited|ltd|inc|llc|corp|plc|gmbh|pte)\b\.?|(?:股份|责任)?有限(?:责任)?公司)\s*$", re.I)


@lru_cache(maxsize=1)
def _accounts() -> FrozenSet[str]:
    """Every name mappings.yml knows an account by, as key_of writes it."""
    from .mapping import load_mappings
    return frozenset(key_of(name) for account, entry in (load_mappings() or {}).items()
                     for name in (account, *((entry.get("aliases") or []) if isinstance(entry, dict) else []))) - {""}


def is_about(side: str) -> bool:
    """Whether a side of a title says what the table is about, an account or a statement, and so is no company."""
    about = _DASH.split(side, maxsplit=1)[0]
    return key_of(about) in _accounts() or bool(_STATEMENT.search(about))


def is_a_company(name: str) -> bool:
    """Whether a side of a title can be a company: no account or statement, no date or period, no way of cutting the figures ("by project"), and not
    words written small ("accrual basis"). One real databook has a table titled "<subject> - by project" far right of an account's own, and the
    account was taken for that project's and left out of the report (2026-12-22)."""
    small = re.search(r"[A-Za-z]", name) and not re.search(r"[A-Z\u4e00-\u9fff]", name)
    return bool(name) and not small and not _A_CUT.match(name) and not is_about(name) and not is_a_time(name)


def read_title(text: Any, first: Iterable[str] = (), known: Optional[Dict[str, str]] = None) -> Tuple[str, str]:
    """(the company a title names, what its table is about), without a unit in brackets or a "(continued)" after them; ('', '') for a text that is no
    such title. "Accounts receivable - <company>" is the usual order; `first` are the companies this workbook writes before the dash. In a title of
    more parts ("Accounts receivable - <company> - breakdown") the company is the part that is `known` for one."""
    from .inspector import contains_unit_marker
    from .schedules import _extract_entity_name_from_block_title
    after = (_extract_entity_name_from_block_title(str(text or "")) or "").strip()
    if not after:
        return "", ""
    parts = _DASH.split(str(text))
    if known and len(parts) > 2:
        for i, part in enumerate(parts):
            company = next((known[k] for k in _forms(part) if k in known), "")
            if company:
                return company, key_of(parts[0] if i else parts[1])
    before = _DASH.split(str(text), maxsplit=1)[0].strip()
    if key_of(before) in first:
        return before, key_of(_DASH.split(after, maxsplit=1)[0])
    unit = re.search(r"\s*[(\uff08\[][^()\uff08\uff09\[\]]*[)\uff09\]]\s*$", after)
    if unit and unit.start() and contains_unit_marker(unit.group()):
        after = after[:unit.start()].strip()
    after = _GOES_ON.sub("", after)
    return (after, key_of(before)) if is_a_company(after) else ("", "")


def name_in(text: Any) -> str:
    """The company a title names, '' for a text that is no title."""
    return read_title(text)[0]


def _aside(text: str) -> bool:
    """What may stand on a title's row without making it something else: a unit, a date."""
    from .inspector import contains_unit_marker
    from .schedules import parse_date
    return bool(contains_unit_marker(text) or parse_date(text))


def key_of(name: str) -> str:
    return re.sub(r"[\W_]+", "", str(name or "")).casefold()


def _forms(name: str) -> Set[str]:
    """The name as written and, for one written in two languages, each half: the page offers the halves and fills in the report language's. Each with
    its legal form and without it: one tab says "Alder Logistics Co., Ltd." and the next "Alder Logistics"."""
    from .preflight import split_bilingual_entity_name
    names = [str(n) for n in (name, *split_bilingual_entity_name(str(name or ""))) if n]
    return {k for n in names for k in (key_of(n), key_of(_LEGAL.sub("", n))) if k}


def same_entity(a: str, b: str) -> bool:
    """Whether two names are one entity's: the same name, in one of its languages or both, with its legal form or without."""
    return bool(_forms(a) & _forms(b))


class SheetTitles:
    """One sheet's titled tables. `rows` of a table begin at its title, wherever that stands."""

    def __init__(self, entry: Dict[str, Any], name: str = "", first: Iterable[str] = ()):
        self.name = name                                                     # the tab's
        self.first = first                                                   # the companies the workbook writes before the dash of a title (written_first)
        self.blocks = {int(b["id"]): b for b in entry.get("blocks") or []}
        cells = entry.get("cells") or {}
        self.numbers: Dict[int, Set[int]] = {}                               # block -> its rows that hold a figure
        for r, b in zip(cells.get("r") or [], cells.get("block") or []):
            self.numbers.setdefault(int(b), set()).add(int(r))
        self.texts: Dict[Tuple[int, int], List[Tuple[int, str]]] = {}        # (block, row) -> [(column, text)], left to right
        for t in entry.get("texts") or []:
            self.texts.setdefault((int(t[3]), int(t[0])), []).append((int(t[1]), str(t[2])))
        self._texts_of: Dict[int, Dict[int, List[Tuple[int, str]]]] = {}     # the same, block by block
        for (block, r), row in self.texts.items():
            row.sort()
            self._texts_of.setdefault(block, {})[r] = row
        self.entry = entry
        self.is_statements = entry.get("kind") == "financial_summary"
        self.titles: Dict[int, List[Title]] = {}                             # block of figures -> its titles, top to bottom, left to right
        self._where: Optional[Dict[Tuple[int, int], int]] = None

    def _title_row(self, block: int, row: int, known: Optional[Dict[str, str]] = None) -> List[Title]:
        """The titles on a row of a block: every text on it but a unit or a date is one, and no figure stands on it. [] when it is no title row. A `known`
        company ({its name as key_of writes it: the name}) is a title by its name alone, too: "Alder Logistics", "Company: Alder Logistics Ltd". Two such
        on a row head columns."""
        if row in self.numbers.get(block, ()):
            return []
        titles, alone = [], 0
        for col, text in self.texts.get((block, row), []):
            name, about = read_title(text, self.first, known)
            if not name and known:
                name = next((known[k] for k in _forms(_SAID_TO_BE.sub("", text)) if k in known), "")
                alone += bool(name)
            if name:
                titles.append(Title(row, col, name, about))
            elif not _aside(text) and not _COMPANIES.fullmatch(text.strip(" :\uff1a")):
                return []
        return titles if alone < 2 else []

    def candidates(self, known: Optional[Dict[str, str]] = None) -> Dict[int, List[List[Title]]]:
        """block of figures -> the title rows over it: its own rows above its first figure, else those of a block of text just above it. The name of a
        `known` company stands over the first table under it however many rows are blank between."""
        found: Dict[int, List[List[Title]]] = {}
        rows_of: Dict[int, List[int]] = {}
        for block, row in sorted(self.texts):
            rows_of.setdefault(block, []).append(row)
        for block, numbered in self.numbers.items():
            first = min(numbered)
            found[block] = [t for row in rows_of.get(block, []) if row < first and (t := self._title_row(block, row, known))]
        for block, rows in rows_of.items():
            if block in self.numbers:
                continue
            titled = [t for row in rows if (t := self._title_row(block, row, known))]
            if not titled:
                continue
            r1, (c0, c1) = self.blocks[block]["rows"][1], self.blocks[block]["cols"]
            under = {b: at["rows"][0] for b, at in ((b, self.blocks[b]) for b in self.numbers) if at["rows"][0] > r1 and at["cols"][0] - TITLE_SIDE <= c1 and c0 <= at["cols"][1] + TITLE_SIDE}
            reach = r1 + TITLE_GAP + 1
            if under and known and any(key_of(t.name) in known for titles in titled for t in titles):
                reach = max(reach, min(under.values()))
            for other, begins in under.items():
                if not found[other] and begins <= reach:
                    found[other] = titled
        return {block: rows for block, rows in found.items() if rows}

    def settle(self, candidates: Dict[int, List[List[Title]]], uses: Dict[str, int]) -> None:
        """One title row for each table: the one whose name titles the most tables of the workbook, the nearest to the figures when they tie. Then
        the rows further down that are titles too, a table that begins under another with no blank row between. A section of a table can be
        written "A - B" as well, so there a name counts only when a table is titled with it elsewhere, or when it stands after the same subject
        as the table's own title."""
        for block, rows in candidates.items():
            self.titles[block] = list(max(rows, key=lambda titles: (max(uses.get(key_of(t.name), 0) for t in titles), titles[0].row)))
        for (block, row) in sorted(self.texts):
            if block in self.numbers and row > min(self.numbers[block]):
                subjects = {t.subject for t in self.titles.get(block, [])}
                self.titles.setdefault(block, []).extend(t for t in self._title_row(block, row) if key_of(t.name) in uses or t.subject in subjects)
        self.titles = {b: sorted(t) for b, t in self.titles.items() if t}

    # -- asking ---------------------------------------------------------------------------------------------------------------

    def _block_at(self, row: int, col: int) -> Optional[int]:
        if self._where is None:
            cells = self.entry.get("cells") or {}
            self._where = {(int(r), int(c)): int(b) for r, c, b in zip(cells.get("r") or [], cells.get("c") or [], cells.get("block") or [])}
            self._where.update({(int(t[0]), int(t[1])): int(t[3]) for t in self.entry.get("texts") or []})
        return self._where.get((row, col))

    def _table_for(self, row: int, col: int) -> Optional[int]:
        """The titled table a cell of an untitled block goes with: the one it stands beside, else the nearest above it. A block goes with a table
        at its left or over it, not with one that begins further right: a remark stands right of its table, and an account's main table, untitled,
        was read as going with a titled table forty columns to its right."""
        spans = {b: (min(self.blocks[b]["rows"][0], t[0].row), self.blocks[b]["rows"][1], *self.blocks[b]["cols"]) for b, t in self.titles.items()
                 if col >= self.blocks[b]["cols"][0] - TITLE_SIDE}
        beside = [(max(c0 - col, col - c1, 0), c0 > col, b) for b, (r0, r1, c0, c1) in spans.items() if r0 <= row <= r1]
        if beside:
            return min(beside)[2]
        above = [(not (c0 - TITLE_SIDE <= col <= c1 + TITLE_SIDE), row - r1, b) for b, (r0, r1, c0, c1) in spans.items() if r1 < row]
        return min(above)[2] if above else None

    def name_at(self, row: int, col: int) -> str:
        """The name the title over a filled cell gives; '' for an empty cell and for one no title stands over."""
        block = self._block_at(row, col)
        if block is None or not self.titles:
            return ""
        table = block if block in self.titles else self._table_for(row, col)
        if table is None:
            return ""
        titles = self.titles[table]
        above = [t for t in titles if t.row <= row] or [t for t in titles if t.row == titles[0].row]
        on_row = [t for t in above if t.row == above[-1].row]                # tables side by side: the last title that begins at or left of the cell
        return next((t.name for t in reversed(on_row) if t.col <= col), on_row[0].name)

    # -- one table of several companies ---------------------------------------------------------------------------------------------

    def told_apart(self, block: int, own: str, known: Iterable[str]) -> List["Told"]:
        """The tables of a block that hold several companies, `own` among them: a column names the company of each row, or a row of headers the
        company of each column. A list of counterparties looks much the same, so a column counts only when its header says that the names under
        it are companies, or when every one of them is a name the workbook titles tables with."""
        names = [own] + [n for n in known if not same_entity(n, own)]
        rows = self._texts_of.get(block) or {}
        whose = {text: which(text, names) for texts in rows.values() for _c, text in texts}
        if own not in whose.values():
            return []
        columns: Dict[int, List[Tuple[int, str]]] = {}
        for r in sorted(rows):
            for c, text in rows[r]:
                columns.setdefault(c, []).append((r, text))
        found: List[Told] = []
        listed = [(not headed, c, of_row) for c, cells in columns.items() for headed, of_row in [self._down(cells, own, whose, rows, block)] if of_row]
        for _unheaded, c, of_row in sorted(listed, key=lambda x: x[:2]):
            table = Told(min(of_row), max(of_row), *self._across(block, min(of_row), c), True, of_row)
            if not any(t.first <= table.last and table.first <= t.last and t.left <= table.right and table.left <= t.right for t in found):
                found.append(table)
        return found + self._heads(block, own, whose, rows)

    def _down(self, cells: List[Tuple[int, str]], own: str, whose: Dict[str, str], rows: Dict[int, List[Tuple[int, str]]], block: int) -> Tuple[bool, Dict[int, Optional[str]]]:
        """(whether a header says so, {row: whose}) for a column that names the company of each row, else no rows. None is the report's own."""
        from .schedules import _row_type
        first = next((r for r, text in cells if whose[text]), None)
        if first is None or not any(whose[text] == own for _r, text in cells):
            return False, {}
        head = next((r for r, text in cells if r < first and _COMPANIES.fullmatch(text.strip())), None)
        body = {r: text for r, text in cells if r >= (first if head is None else head + 1) and key_of(text)}
        a_total = {r for r, texts in rows.items() if (r not in body or not whose[body[r]]) and any(_row_type(text) in ("total", "subtotal") for _c, text in texts)}
        others = {whose[text] or text for r, text in body.items() if r not in a_total} - {own}
        if not others or (head is None and any(not whose[text] for r, text in body.items() if r not in a_total)):
            return False, {}
        of_row: Dict[int, Optional[str]] = {}
        at: Optional[str] = ""                                               # nobody's until the first name; then a blank cell goes on with the name above it
        since: Set[Optional[str]] = set()
        for r in range(min(body), self.blocks[block]["rows"][1] + 1):
            if r in a_total:                                                 # a total is of the rows since the one before it, and the last one of all
                summed = since or set(of_row.values())
                of_row[r], since = (next(iter(summed)) if len(summed) == 1 else ""), set()
                continue
            if r in body:
                name = whose[body[r]] or body[r]
                at = None if name == own else name
            of_row[r] = at
            since.add(at)
        return head is not None, of_row

    def _heads(self, block: int, own: str, whose: Dict[str, str], rows: Dict[int, List[Tuple[int, str]]]) -> List["Told"]:
        """The same for headers: a row without a figure that names the report's own company and others, each over figures."""
        named = [r for r in sorted(rows) if r not in self.numbers[block] and len({whose[text] for _c, text in rows[r]} - {""}) > 1 and any(whose[text] == own for _c, text in rows[r])]
        found = []
        for i, r in enumerate(named):
            last = named[i + 1] - 1 if i + 1 < len(named) else self.blocks[block]["rows"][1]
            texts = dict(rows[r])
            left = min(c for c, text in texts.items() if whose[text])
            of_col: Dict[int, Optional[str]] = {}
            at: Optional[str] = None
            for c in range(left, self._across(block, r + 1, left)[1] + 1):
                if c in texts:                                               # a blank header goes on with the one before it; "Total" is of all together
                    at = None if whose[texts[c]] == own else whose[texts[c]]
                of_col[c] = at
            if {of_col.get(c) for c in self._figures_in(block, r + 1, last) if c in of_col} - {None}:
                found.append(Told(r + 1, last, left, max(of_col), False, of_col))
        return found

    def _figures_in(self, block: int, first: int, last: int) -> Set[int]:
        cells = self.entry["cells"]
        return {int(c) for r, c, b in zip(cells["r"], cells["c"], cells["block"]) if b == block and first <= r <= last}

    def _across(self, block: int, first: int, col: int) -> Tuple[int, int]:
        """From which column to which the table that `col` belongs to runs, from row `first` down. A blank column parts two tables of a block, unless
        the column right of it holds no text: those are more figures of the table at its left."""
        texts = {c for r, row in (self._texts_of.get(block) or {}).items() if r >= first for c, _text in row}
        parts: List[List[int]] = []
        for c in sorted(texts | self._figures_in(block, first, self.blocks[block]["rows"][1])):
            if parts and (c == parts[-1][1] + 1 or c not in texts):
                parts[-1][1] = c
            else:
                parts.append([c, c])
        return next(((a, b) for a, b in parts if a <= col <= b), (col, col))

    # -- the sheet as a whole ------------------------------------------------------------------------------------------------------

    def names_on(self, names: Iterable[str]) -> List[str]:
        """Which of `names` a sheet of statements says it is of: a cell that is the name and labels no row of figures, a title that ends in it, a
        heading over the first figure that holds it, or the name of the tab."""
        names = list(names)
        first = min((min(rows) for rows in self.numbers.values()), default=0)
        tab = which(re.sub(r"(?i)financials?|财务报表|报表", " ", self.name), names)

        def says(t: List[Any], name: str) -> bool:
            row, text, role = int(t[0]), str(t[2]), t[4]
            return ((role != "label" and same_entity(text, name)) or same_entity(read_title(text, self.first)[0], name)
                    or (row < first and any(k in key_of(text) for k in _forms(name))))
        return [name for name in names if name == tab or any(says(t, name) for t in self.entry["texts"])]

    def theirs(self, own: str, known: Iterable[str]) -> List[Tuple[int, int, int, str]]:
        """The filled cells that are not `own`'s: (row, first column, last column, whose), '' for several companies' together. A sheet of
        statements that names one company is all that company's. In a table, what names each row's or column's company comes before the title."""
        on = self.names_on(known) if self.is_statements else []
        whole = on[0] if len(on) == 1 and not same_entity(on[0], own) else None
        told = {b: t for b in self.numbers if (t := self.told_apart(b, own, known))}
        others = {name for name in known if not same_entity(name, own)}
        titled = any(t.name in others for titles in self.titles.values() for t in titles)
        if whole is None and not told and not titled:
            return []

        def of(row: int, col: int, block: int) -> Optional[str]:
            for t in told.get(block, []):
                if t.first <= row <= t.last and t.left <= col <= t.right:
                    return t.whose.get(row if t.by_row else col)
            name = self.name_at(row, col) if titled else ""
            return name if name in others else None
        cells = self.entry["cells"]
        filled = [(int(r), int(c), int(b)) for r, c, b in zip(cells["r"], cells["c"], cells["block"])] + [(int(t[0]), int(t[1]), int(t[3])) for t in self.entry["texts"]]
        out: List[Tuple[int, int, int, str]] = []
        before: Tuple[int, Optional[str]] = (-1, None)                       # (row, whose) of the filled cell just before
        for row, col, block in sorted(filled):
            whose = whole if whole is not None else of(row, col, block)
            if whose is not None and before == (row, whose):
                out[-1] = (row, out[-1][1], col, whose)
            elif whose is not None:
                out.append((row, col, col, whose))
            before = (row, whose)
        return out


class Told(NamedTuple):
    """A table that holds several companies: from which row and column to which, whether each row or each column is one company's, and whose
    (None the report's own, '' several together)."""
    first: int
    last: int
    left: int
    right: int
    by_row: bool
    whose: Dict[int, Optional[str]]


def which(text: str, names: Iterable[str]) -> str:
    """The one of `names` a cell names: written the same, with its legal form after it, or shortened; '' when it is none of them or could be two."""
    key = key_of(_LEGAL.sub("", str(text or "")))
    names = list(names)
    found = [n for n in names if same_entity(text, n)] or ([n for n in names if key in key_of(n)] if len(key) > 2 else [])
    return found[0] if len(found) == 1 else ""


# -- a workbook's titles ------------------------------------------------------------------------------------------------------

def read_titles(digest: Optional[Dict[str, Any]]) -> Dict[str, SheetTitles]:
    """{visible sheet: its titled tables}, from the digest of a workbook."""
    from .digest import visible_sheets
    entries = visible_sheets(digest)
    first = written_first(entries.values())
    sheets = {name: SheetTitles(entry, name, first) for name, entry in entries.items()}
    uses: Dict[str, int] = {}                                                # a name -> how many tables it titles
    about: Dict[str, Set[str]] = {}                                          # and what those are about
    of_schedules: Dict[str, str] = {}
    for sheet in sheets.values():
        for rows in sheet.candidates().values():
            for t in {key_of(t.name): t for titles in rows for t in titles}.values():
                key = key_of(t.name)
                uses[key] = uses.get(key, 0) + 1
                about.setdefault(key, set()).add(t.subject)
                if not sheet.is_statements:
                    of_schedules.setdefault(key, t.name)
    # a name over tables of several accounts is known for a company's: it is read as one where it stands alone, or far over its table, as well
    known = {form: name for key, name in of_schedules.items() if len(about[key]) > 1 for form in _forms(name)}
    for sheet in sheets.values():
        sheet.settle(sheet.candidates(known), uses)
    return sheets


def written_first(entries: Iterable[Dict[str, Any]]) -> FrozenSet[str]:
    """The companies a workbook writes before the dash, "<company> - Accounts receivable", as key_of writes them: what stands there over two accounts or
    more, as a company does and the number or the heading of a table does not."""
    over: Dict[str, Set[str]] = {}
    for entry in entries:
        for t in entry.get("texts") or []:
            sides = _DASH.split(str(t[2]), maxsplit=1)
            if len(sides) == 2 and is_about(sides[1]) and is_a_company(sides[0].strip()):
                over.setdefault(key_of(sides[0]), set()).add(key_of(_DASH.split(sides[1])[0]))
    return frozenset(name for name, accounts in over.items() if len(accounts) > 1)


def names_of(sheets: Dict[str, SheetTitles]) -> Set[str]:
    """The companies of a workbook: every name one of its schedules is titled with. The title of a statement is not asked, it says the project's
    name as often as a company's ("Indicative adjusted balance sheet - Project Alder")."""
    return {t.name for sheet in sheets.values() if not sheet.is_statements for titles in sheet.titles.values() for t in titles}


def name_meant(chosen: str, names: Iterable[str], guess: bool = True) -> str:
    """The one of the workbook's `names` a person means by `chosen`: that name, half of it, a part of it or a longer form of it, or, for a `guess`,
    the only one that shares with it a word the others do not have. '' when it is none of them, or could be several: a project's name, for one."""
    names = sorted(set(names))
    for means in (lambda n: same_entity(n, chosen), lambda n: len(key_of(chosen)) > 2 and (key_of(chosen) in key_of(n) or key_of(n) in key_of(chosen))):
        found = [n for n in names if means(n)]
        if found:
            return found[0] if len(found) == 1 else ""
    if not guess:
        return ""

    def words(text: str) -> Set[str]:
        low = str(text or "").casefold()
        return set(re.findall(r"[^\W\d_\u4e00-\u9fff]{3,}", low)) | {run[i:i + 2] for run in re.findall(r"[\u4e00-\u9fff]+", low) for i in range(len(run) - 1)}
    common = set.intersection(*(words(n) for n in names)) if len(names) > 1 else set()
    shared = {n: len((words(n) & words(chosen)) - common) for n in names}
    best = [n for n in names if shared[n] and shared[n] == max(shared.values())]
    return best[0] if len(best) == 1 else ""
