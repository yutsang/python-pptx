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
from bisect import bisect_left
from collections import Counter
from functools import lru_cache
from typing import Any, Callable, Dict, FrozenSet, Iterable, List, NamedTuple, Optional, Sequence, Set, Tuple, Union

#: a title may stand apart from its table: this many rows between the two at most
TITLE_GAP = 3
#: and this many columns to the side
TITLE_SIDE = 2


class Title(NamedTuple):
    row: int
    col: int
    name: str                                   # "Accounts receivable - Alder Logistics" gives Alder Logistics
    subject: str                                # and is about accounts receivable (as key_of writes it)
    heads: bool = False                         # a row of headers stands between it and the figures under it: a table begins there


def is_a_time(text: str) -> bool:
    """Whether what a title says after its dash is when and not who: a date, a period, or the blank date of a template ("ZZ ZZZ 20ZZ"). Three of
    five databooks at hand have such a remark, and the page offered it as the entity's name."""
    from ..ai.figures import period_mentions
    from .schedules import parse_date
    from .supporting import _is_template
    return bool(parse_date(text) or any(m["kind"] in ("date", "month") for m in period_mentions(text)) or _is_template({"title": text}))


#: what stands between the two sides of a title
_DASH = re.compile(r"\s[-\u2013]\s")
#: dates a title is written with that ai/figures.period_mentions, which reads sentences, does not read: 2024-09-30, 30/09/2024, 30 Sep 24, FY24, 9M24
_DATE_IN_FIGURES = re.compile(r"(?<!\d)(?:\d{4}\s?[-/.]\s?\d{1,2}(?:\s?[-/.]\s?\d{1,2})?|\d{1,2}\s?[-/.]\s?\d{1,2}\s?[-/.]\s?(?:\d{4}|\d{2}))(?!\d)"
                              r"|\bas\s+(?:at|of)\s*[-\u2013]?\s*\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]{3,10}\.?\s+\d{4}\b"        # "as at - 30 Sptember 2022": a day, a word and a year, however the month is spelt
                              r"|\b(?:\d{1,2}[\s-]+)?(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?[\s'\u2019-]+(?:\d{4}|\d{2})\b|\b(?:FY|\d{1,2}M)\s?\d{2}(?:\d{2})?\b", re.I)
#: the words that lead up to a date and are part of saying when: "as at", "for the year ended", "\u622a\u81f3"
_UP_TO_A_DATE = re.compile(r"(?:(?<![^\s(\uff08\[])(?:as|at|of|on|for|the|from|to|and|years?|periods?|months?|end(?:ed|ing)?|\d+)|\u622a\u81f3|\u622a\u6b62|[\u4e8e\u81f3\u5230])\s*$", re.I)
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


def without_a_time(text: str) -> str:
    """What a side of a title says besides when: "Alder Logistics as at 30 September 2024", "Alder Logistics (30 September 2024)" and "30 September 2024 - Alder
    Logistics" give Alder Logistics, a date alone ''. It is what stands before the first date, or behind a dash after the last.

    Until the review of e49c431 a title with a date in it named nobody. Three commits had been made to keep a sister company's table out of a report, and with
    "as at 30 September 2024" after her name, which is how most databooks write it, it was read as the report's own: pinned, cited and printed with no mark."""
    from ..ai.figures import period_mentions
    spans = sorted([(m["start"], m["end"]) for m in period_mentions(text)] + [m.span() for m in _DATE_IN_FIGURES.finditer(text)])
    if not spans:
        return text
    before, after = text[:spans[0][0]], _DASH.split(" " + text[max(end for _start, end in spans):], maxsplit=1)
    while before != (cut := _UP_TO_A_DATE.sub("", before).rstrip(" -\u2013\u2014,\uff0c\u3001:\uff1a(\uff08[")):
        before = cut
    return before.strip() or (after[1].strip() if len(after) > 1 else "")


def read_title(text: Any, first: Iterable[str] = (), known: Optional[Dict[str, str]] = None) -> Tuple[str, str]:
    """(the company a title names, what its table is about), without a unit in brackets or a "(continued)" after them; ('', '') for a text that is no
    such title. A date in it is when, and what is left is who (without_a_time). "Accounts receivable - <company>" is the usual order; `first` are the companies this workbook writes before the dash. In a title of
    more parts ("Accounts receivable - <company> - breakdown") the company is the part that is `known` for one."""
    from .inspector import contains_unit_marker
    from .schedules import _extract_entity_name_from_block_title
    after = (_extract_entity_name_from_block_title(str(text or "")) or "").strip()
    if not after:
        return "", ""
    parts = _DASH.split(str(text))
    if known and len(parts) > 2:
        for i, part in enumerate(parts):
            company = next((known[k] for k in _forms(without_a_time(part)) if k in known), "")
            if company:
                return company, key_of(parts[0] if i else parts[1])
    before = _DASH.split(str(text), maxsplit=1)[0].strip()
    if key_of(before) in first:
        return before, key_of(_DASH.split(after, maxsplit=1)[0])
    after = without_a_time(after)
    unit = re.search(r"\s*[(\uff08\[][^()\uff08\uff09\[\]]*[)\uff09\]]\s*$", after)
    if unit and unit.start() and contains_unit_marker(unit.group()):
        after = after[:unit.start()].strip()
    after = _GOES_ON.sub("", after)
    return (after, key_of(before)) if is_a_company(after) else ("", "")


def _aside(text: str) -> bool:
    """What may stand on a title's row without making it something else: a unit, a date."""
    from .inspector import contains_unit_marker
    from .schedules import parse_date
    return bool(contains_unit_marker(text) or parse_date(text))


def key_of(name: str) -> str:
    return re.sub(r"[\W_]+", "", str(name or "")).casefold()


@lru_cache(maxsize=4096)                                                     # asked of every text of a table that may hold several companies
def _forms(name: str) -> FrozenSet[str]:
    """The name as written and, for one written in two languages, each half: the page offers the halves and fills in the report language's. Each with
    its legal form and without it: one tab says "Alder Logistics Co., Ltd." and the next "Alder Logistics"."""
    from .preflight import split_bilingual_entity_name
    names = [str(n) for n in (name, *split_bilingual_entity_name(str(name or ""))) if n]
    return frozenset(k for n in names for k in (key_of(n), key_of(_LEGAL.sub("", n))) if k)


def same_entity(a: str, b: str) -> bool:
    """Whether two names are one entity's: the same name, in one of its languages or both, with its legal form or without."""
    return bool(_forms(a) & _forms(b))


def is_one_of(name: str, names: Iterable[str]) -> bool:
    return any(same_entity(name, n) for n in names)


def _says_what_columns_are(text: str) -> bool:
    """A header that is one wherever it stands: a unit, a date, a period, a stage of the accounts."""
    from .inspector import canonical_stage_label
    return _aside(text) or is_a_time(text) or bool(canonical_stage_label(text))


def _are_years(values: Sequence[float]) -> bool:
    """Two years or more typed as numbers, one after the other: headers of columns, not amounts."""
    return (len(values) > 1 and all(float(v).is_integer() and 1990 <= v <= 2100 for v in values)
            and len({b - a for a, b in zip(values, values[1:])}) == 1 and abs(values[1] - values[0]) == 1)


class SheetTitles:
    """One sheet's titled tables. `rows` of a table begin at its title, wherever that stands."""

    def __init__(self, entry: Dict[str, Any], name: str = "", first: Iterable[str] = ()):
        self.name = name                                                     # the tab's
        self.first = first                                                   # the companies the workbook writes before the dash of a title (written_first)
        self.blocks = {int(b["id"]): b for b in entry.get("blocks") or []}
        cells = entry.get("cells") or {}
        filled: Dict[int, Dict[int, Dict[int, float]]] = {}                  # block -> row -> {column: figure}
        for r, c, v, b in zip(cells.get("r") or [], cells.get("c") or [], cells.get("v") or [], cells.get("block") or []):
            filled.setdefault(int(b), {}).setdefault(int(r), {})[int(c)] = v
        #: block -> {row: {column: figure}}. A row of years typed as numbers heads columns: "AR - Birch Storage | 2023 | 2024" is a title
        self.numbers: Dict[int, Dict[int, Dict[int, float]]] = {}
        self.years: Dict[int, Set[int]] = {}                                 # block -> those rows
        for b, rows in filled.items():
            self.years[b] = {r for r, held in rows.items() if r < max(rows) and _are_years([held[c] for c in sorted(held)])}
            self.numbers[b] = {r: held for r, held in rows.items() if r not in self.years[b]}
        self.texts: Dict[Tuple[int, int], List[Tuple[int, str]]] = {}        # (block, row) -> [(column, text)], left to right
        for t in entry.get("texts") or []:
            self.texts.setdefault((int(t[3]), int(t[0])), []).append((int(t[1]), str(t[2])))
        self._texts_of: Dict[int, Dict[int, List[Tuple[int, str]]]] = {}     # the same, block by block
        for (block, r), row in self.texts.items():
            row.sort()
            self._texts_of.setdefault(block, {})[r] = row
        self._filled = Counter([(int(b), int(c)) for c, b in zip(cells.get("c") or [], cells.get("block") or [])]
                               + [(int(t[3]), int(t[1])) for t in entry.get("texts") or []])                 # (block, column) -> its filled cells
        self.entry = entry
        self.is_statements = entry.get("kind") == "financial_summary"
        self.hides: Any = None                                               # what the sheet hides (visibility.LeftOut), for a sheet of another file
        self.titles: Dict[int, List[Title]] = {}                             # block of figures -> its titles, top to bottom, left to right
        self.unplaced: List[Title] = []                                      # titles that stand over no table: too far from one, to the side or above it
        self._where: Optional[Dict[Tuple[int, int], int]] = None
        self._columns: Dict[int, List[int]] = {}                             # row -> its filled columns, left to right
        self._split: Dict[Tuple[int, int], List[Tuple[int, int]]] = {}

    def _title_row(self, block: int, row: int, known: Optional[Dict[str, str]] = None, over: Optional[int] = None) -> List[Title]:
        """The titles on a row of a block: every text on it is one, or a unit, or a date, or stands in a column that holds nothing else (a link back to the
        index, left of the title), and no figure stands on it. [] when it is no title row. A `known` company ({its name as key_of writes it: the name}) is
        a title by its name alone, too: "Alder Logistics", "Company: Alder Logistics Ltd". Two such on a row head columns. `over` is the block of figures
        the row stands over, when that is another one."""
        if row in self.numbers.get(block, ()):
            return []
        titles, alone = [], 0
        for col, text in self.texts.get((block, row), []):
            name, about = read_title(text, self.first, known)
            if not name and known:
                name = next((known[k] for k in _forms(without_a_time(_SAID_TO_BE.sub("", text))) if k in known), "")
                alone += bool(name)
            if name:
                titles.append(Title(row, col, name, about))
            elif self._filled[(block, col)] > 1 and not _aside(text) and not _COMPANIES.fullmatch(text.strip(" :\uff1a")):
                return []
        if not titles or alone > 1:
            return []
        heads = self._has_headers(block, row, block if over is None else over)
        return [t._replace(heads=heads) for t in titles]

    def _has_headers(self, block: int, row: int, table: int) -> bool:
        """Whether a row of headers stands under a title on `row` (or on the row itself), over the next figures of block `table`: one that says when or in
        what unit, with a word over a column of figures, or one with a word over every figure of the first row under it.

        A remark can read like a title: "Comment - Alder Logistics", written inside a sister company's table, took the rows under it out of her table and
        into the report (the third scope review, 2026-12-22). A table that begins has headers of its own and a remark has none."""
        under = sorted(r for r in self.numbers.get(table, ()) if r > row)
        if not under:
            return False
        first = set(self.numbers[table][under[0]])
        columns = set().union(*(self.numbers[table][r] for r in under))
        if any(row <= r < under[0] for r in self.years.get(table, ())):
            return True
        for r in range(row, under[0]):
            texts = [x for b in {block, table} for x in self.texts.get((b, r), [])]
            over = {c for c, _text in texts}
            if over & columns and (any(_says_what_columns_are(text) for _c, text in texts) or (len(over) > 1 and first <= over)):
                return True
        return False

    def candidates(self, known: Optional[Dict[str, str]] = None) -> Dict[int, List[List[Title]]]:
        """block of figures -> the title rows over it: its own rows above its first figure, else those of a block of text just above it. The name of a
        `known` company stands over the first table under it however many rows are blank between."""
        found: Dict[int, List[List[Title]]] = {}
        self.unplaced = []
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
                    found[other] = [self._title_row(block, titles[0].row, known, over=other) for titles in titled]
            if not any(begins <= reach for begins in under.values()):
                self.unplaced += [t for titles in titled for t in titles]
        return {block: rows for block, rows in found.items() if rows}

    def settle(self, candidates: Dict[int, List[List[Title]]], uses: Dict[str, int], known: Optional[Dict[str, str]] = None) -> None:
        """Every title over a table, whichever of them is the company's (whose() asks them all). Then the rows further down that are titles too, a table
        that begins under another with no blank row between. A section of a table can be written "A - B" as well, so there a title counts when headers
        stand under it, when another table is titled with its name, or when it is about the same thing as the title of the table."""
        for block, rows in candidates.items():
            self.titles[block] = [t for titles in rows for t in titles]
        for (block, row) in sorted(self.texts):
            if self.numbers.get(block) and row > min(self.numbers[block]):
                subjects = {t.subject for t in self.titles.get(block, [])} - {""}
                self.titles.setdefault(block, []).extend(t for t in self._title_row(block, row, known)
                                                         if t.heads or (t.subject and (key_of(t.name) in uses or t.subject in subjects)))
        self.titles = {b: sorted(t) for b, t in self.titles.items() if t}

    def over_no_table(self, whose: Callable[[int, int], Optional[str]]) -> List[Title]:
        """The titles that stand over no table, on a sheet where a table below them has no title of its own and `whose` gives it to the report: it may be theirs. The
        review of e49c431, F8: a sister company's title three columns left of her table, and the table was in the report with nothing to say so."""
        firsts = [min((r, c) for r, row in self.numbers[b].items() for c in row) for b in self.numbers if b not in self.titles and self.numbers[b]]
        return [t for t in self.unplaced if any(r > t.row and whose(r, c) is None for r, c in firsts)]

    # -- asking ---------------------------------------------------------------------------------------------------------------

    def _block_at(self, row: int, col: int) -> Optional[int]:
        if self._where is None:
            cells = self.entry.get("cells") or {}
            self._where = {(int(r), int(c)): int(b) for r, c, b in zip(cells.get("r") or [], cells.get("c") or [], cells.get("block") or [])}
            self._where.update({(int(t[0]), int(t[1])): int(t[3]) for t in self.entry.get("texts") or []})
            for r, c in sorted(self._where):
                self._columns.setdefault(r, []).append(c)
        return self._where.get((row, col))

    def _table_for(self, row: int, col: int, titled: Dict[int, List[Title]]) -> Optional[int]:
        """The titled table a cell of an untitled block goes with: the one it stands beside, else the nearest above it. A block goes with a table
        at its left or over it, not with one that begins further right: a remark stands right of its table, and an account's main table, untitled,
        was read as going with a titled table forty columns to its right."""
        spans = {b: (min(self.blocks[b]["rows"][0], t[0].row), self.blocks[b]["rows"][1], *self.blocks[b]["cols"]) for b, t in titled.items()
                 if col >= self.blocks[b]["cols"][0] - TITLE_SIDE}
        beside = [(max(c0 - col, col - c1, 0), c0 > col, b) for b, (r0, r1, c0, c1) in spans.items() if r0 <= row <= r1]
        if beside:
            return min(beside)[2]
        above = [(not (c0 - TITLE_SIDE <= col <= c1 + TITLE_SIDE), row - r1, b) for b, (r0, r1, c0, c1) in spans.items() if r1 < row]
        return min(above)[2] if above else None

    def names_over(self, table: int, titles: List[Title], row: int, col: int) -> List[str]:
        """The names the titles of a table give for a cell, top to bottom. The titles over it are the rows of them with no figure between (one with figures
        under it is over a table of its own). Tables side by side, parted by a blank column, are each asked for their own titles; in one table each row of
        titles answers with the last that begins at or left of the cell."""
        rows = sorted(self.numbers[table])
        nearest = max((t.row for t in titles if t.row <= row), default=titles[0].row)
        over = [t for t in titles if bisect_left(rows, t.row) == bisect_left(rows, nearest)]
        parts = self._parts(table, over[0].row)
        place = {t: next((part for part in parts if part[0] <= t.col <= part[1]), (t.col, t.col)) for t in over}
        titled = sorted(set(place.values()))
        here = next((p for p in titled if p[0] <= col <= p[1]), None) or max((p for p in titled if p[1] < col), default=titled[0])
        names = []
        for r in sorted({t.row for t in over}):
            on_row = [t for t in over if t.row == r and place[t] == here]
            if on_row:
                names.append(next((t.name for t in reversed(on_row) if t.col <= col), on_row[0].name))
        return names

    def tables(self) -> List[Tuple[int, List[Title], List[int]]]:
        """[(block, its titles, the rows of figures under them)]: the titled tables of the sheet, one under the other in a block."""
        found = []
        for block, titles in self.titles.items():
            rows = sorted(self.numbers[block])
            begins: Dict[int, List[Title]] = {}
            for t in titles:
                begins.setdefault(bisect_left(rows, t.row), []).append(t)
            at = sorted(begins)
            found += [(block, begins[i], rows[i:j]) for i, j in zip(at, at[1:] + [len(rows)]) if i < j]
        return found

    # -- one table of several companies ---------------------------------------------------------------------------------------------

    def told_apart(self, block: int, own: Union[str, Sequence[str]], known: Iterable[str]) -> List["Told"]:
        """The tables of a block that hold several companies: a column names the company of each row, or a row of headers the company of each column.
        A list of counterparties looks much the same, so a column counts only when its header says that the names under it are companies, or when
        every one of them is a name the workbook titles tables with. One that does not name the report's own company counts when its header says
        so and a company the workbook knows stands under it (`ours` False): a sheet of a sister's balances with no title was handed over whole."""
        ours = names_as_one(own)
        others = [n for n in known if not is_one_of(n, ours)]
        rows = self._texts_of.get(block) or {}

        def named(text: str, headed: bool = False) -> str:
            found = called(text, [*ours, *others], headed)
            return ours[0] if found and all(n in ours for n in found) else found[0] if len(found) == 1 else ""
        whose = {text: named(text) for texts in rows.values() for _c, text in texts}
        if not any(whose.values()) and not any(_COMPANIES.fullmatch(text.strip()) for text in whose):
            return []
        mine = ours[0] if ours else None
        columns: Dict[int, List[Tuple[int, str]]] = {}
        for r in sorted(rows):
            for c, text in rows[r]:
                columns.setdefault(c, []).append((r, text))
        found: List[Told] = []
        listed = [(not headed, c, of_row) for c, cells in columns.items() for headed, of_row in [self._down(cells, mine, whose, named, rows, block)] if of_row]
        for _unheaded, c, of_row in sorted(listed, key=lambda x: x[:2]):
            table = Told(min(of_row), max(of_row), *self._across(block, min(of_row), c), True, of_row, None in of_row.values())
            if not any(t.first <= table.last and table.first <= t.last and t.left <= table.right and table.left <= t.right for t in found):
                found.append(table)
        return found + self._heads(block, mine, whose, rows)

    def _down(self, cells: List[Tuple[int, str]], own: Optional[str], whose: Dict[str, str], named: Callable[..., str], rows: Dict[int, List[Tuple[int, str]]],
              block: int) -> Tuple[bool, Dict[int, Optional[str]]]:
        """(whether a header says so, {row: whose}) for a column that names the company of each row, else no rows. None is the report's own."""
        from .schedules import _row_type
        head = next((r for r, text in cells if _COMPANIES.fullmatch(text.strip())), None)
        if head is not None:                                                 # what stands under such a header is a company, written as short as "港湾"
            whose = {text: named(text, headed=True) for _r, text in cells}
        first = next((r for r, text in cells if (head is None or r > head) and whose[text]), None)
        if first is None or (head is None and not any(whose[text] == own for _r, text in cells)):
            return False, {}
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

    def _heads(self, block: int, own: Optional[str], whose: Dict[str, str], rows: Dict[int, List[Tuple[int, str]]]) -> List["Told"]:
        """The same for headers: a row without a figure that names the report's own company and others, each over figures."""
        numbers = self.numbers.get(block, {})
        named = [r for r in sorted(rows) if r not in numbers and len({whose[text] for _c, text in rows[r]} - {""}) > 1 and any(whose[text] == own for _c, text in rows[r])]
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
                found.append(Told(r + 1, last, left, max(of_col), False, of_col, True))
        return found

    def _figures_in(self, block: int, first: int, last: int) -> Set[int]:
        cells = self.entry["cells"]
        return {int(c) for r, c, b in zip(cells["r"], cells["c"], cells["block"]) if b == block and first <= r <= last}

    def _parts(self, block: int, first: int) -> List[Tuple[int, int]]:
        """The tables that stand side by side in a block from row `first` down, as (first column, last column). A blank column parts two of them, unless the
        column right of it holds no text: those are more figures of the table at its left."""
        if (block, first) not in self._split:                                # asked again for every cell of a block
            texts = {c for r, row in (self._texts_of.get(block) or {}).items() if r >= first for c, _text in row}
            parts: List[Tuple[int, int]] = []
            for c in sorted(texts | self._figures_in(block, first, self.blocks[block]["rows"][1])):
                if parts and (c == parts[-1][1] + 1 or c not in texts):
                    parts[-1] = (parts[-1][0], c)
                else:
                    parts.append((c, c))
            self._split[(block, first)] = parts
        return self._split[(block, first)]

    def _across(self, block: int, first: int, col: int) -> Tuple[int, int]:
        """From which column to which the table that `col` belongs to runs, from row `first` down."""
        return next(((a, b) for a, b in self._parts(block, first) if a <= col <= b), (col, col))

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

    def whose(self, own: Union[str, Sequence[str]], known: Iterable[str]) -> Callable[[int, int], Optional[str]]:
        """Whose a cell is, asked by its row and column: None for the report's own company and for nobody's, else the other company's name, '' for several
        together. `own` is every name the report's company goes by, `known` the names the workbook's tables are titled with.

        Everything that says something of the cell is asked: what a statement says of itself, the column or header that names the company of each row or
        column, every title over the table. One that names another company is enough. The report's own name counts as a title only where it heads a table."""
        ours, known = names_as_one(own), list(known)
        others = {name for name in known if not is_one_of(name, ours)}
        on = self.names_on(known) if self.is_statements else []
        if on and set(on) <= others:                                         # the statements of another company, or of several and none of them this one
            whole = on[0] if len(on) == 1 else ""
            return lambda row, col: whole
        told = {b: t for b in self.blocks if (t := self.told_apart(b, ours, known))}
        titled = {b: kept for b, titles in self.titles.items() if (kept := [t for t in titles if t.heads or t.name in others])}
        if not told and not any(t.name in others for titles in titled.values() for t in titles):
            return lambda row, col: None
        rows_of = {b: sorted({t.row for t in titles}) for b, titles in titled.items()}
        said: Dict[Tuple[int, int, int], Tuple[Optional[str], bool]] = {}

        def by_title(row: int, col: int, block: Optional[int]) -> Tuple[Optional[str], bool]:
            """(the other company the titles over a cell name, whether they name this one)"""
            table = block if block in titled else self._table_for(row, col, titled)
            if table is None:
                return None, False
            key = (table, bisect_left(rows_of[table], row + 1), col)
            if key not in said:
                names = self.names_over(table, titled[table], row, col)
                said[key] = (next((n for n in reversed(names) if n in others), None), any(is_one_of(n, ours) for n in names))
            return said[key]

        def of(row: int, col: int) -> Optional[str]:
            block = self._block_at(row, col)
            if block is None:                                                # it holds no value (a formula can stand there): with the filled cell at its left, or by where it is
                left = self._columns.get(row, [])[:bisect_left(self._columns.get(row, []), col)]
                found = of(row, left[-1]) if left else None
                return found if found is not None else by_title(row, col, None)[0]
            other, this = by_title(row, col, block)
            for t in told.get(block, []):
                if t.first <= row <= t.last and t.left <= col <= t.right and (t.ours or not this):
                    name = t.whose.get(row if t.by_row else col)
                    return name if name is not None else other
            return other
        return of

    def theirs(self, own: Union[str, Sequence[str]], known: Iterable[str]) -> List[Tuple[int, int, int, str]]:
        """The filled cells that are not the report's own company's: (row, first column, last column, whose), '' for several companies' together."""
        of = self.whose(own, known)
        cells = self.entry["cells"]
        filled = {(int(r), int(c)) for r, c in zip(cells["r"], cells["c"])} | {(int(t[0]), int(t[1])) for t in self.entry["texts"]}
        out: List[Tuple[int, int, int, str]] = []
        before: Tuple[int, Optional[str]] = (-1, None)                       # (row, whose) of the filled cell just before
        for row, col in sorted(filled):
            whose = of(row, col)
            if whose is not None and before == (row, whose):
                out[-1] = (row, out[-1][1], col, whose)
            elif whose is not None:
                out.append((row, col, col, whose))
            before = (row, whose)
        return out


class Told(NamedTuple):
    """A table that holds several companies: from which row and column to which, whether each row or each column is one company's, whose (None the
    report's own, '' several together), and whether it names the report's own."""
    first: int
    last: int
    left: int
    right: int
    by_row: bool
    whose: Dict[int, Optional[str]]
    ours: bool


def names_as_one(own: Union[str, Sequence[str], None]) -> Tuple[str, ...]:
    """The names the report's company goes by, as a tuple; one name may be given as it is."""
    return tuple(n for n in ((own,) if isinstance(own, str) else own or ()) if n)


def _says_enough(key: str) -> bool:
    """Whether a part of a name is enough to know it by: three letters, or two characters of Chinese."""
    return len(key) > (1 if re.search("[\u4e00-\u9fff]", key) else 2)


def called(text: str, names: Sequence[str], headed: bool = False) -> List[str]:
    """Those of `names` a cell can mean: written the same, with its legal form after it, or shortened. Two characters of Chinese are a company only under a
    header that says so (`headed`): by themselves they are as often a place."""
    key = key_of(_LEGAL.sub("", str(text or "")))
    return [n for n in names if same_entity(text, n)] or ([n for n in names if key in key_of(n)] if (_says_enough(key) if headed else len(key) > 2) else [])


def which(text: str, names: Iterable[str]) -> str:
    """The one of `names` a cell names; '' when it is none of them or could be two."""
    found = called(text, list(names))
    return found[0] if len(found) == 1 else ""


# -- a workbook's titles ------------------------------------------------------------------------------------------------------

def read_titles(digest: Optional[Dict[str, Any]], names: Iterable[str] = ()) -> Dict[str, SheetTitles]:
    """{visible sheet: its titled tables}, from the digest of a workbook. `names` are companies known from elsewhere (another workbook's titles)."""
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
    known = {form: name for name in [*names, *(n for key, n in of_schedules.items() if len(about[key]) > 1)] for form in _forms(name)}
    for sheet in sheets.values():
        sheet.settle(sheet.candidates(known), uses, known)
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
    """The names a workbook's tables are titled with: a person says which of them are the report's company's. The title of a statement says the project's
    name as often as a company's ("Indicative adjusted balance sheet - Project Alder"), so one name there is not asked about. Two or more are, when one
    of them titles a schedule too, or when no schedule is titled at all."""
    def named(statements: bool) -> Set[str]:
        return {t.name for sheet in sheets.values() if sheet.is_statements == statements for titles in sheet.titles.values() for t in titles}
    schedules, statements = named(False), named(True)
    several = any(not same_entity(a, b) for a in statements for b in statements)
    return schedules | (statements if several and (not schedules or any(is_one_of(n, schedules) for n in statements)) else set())


def name_meant(chosen: str, names: Iterable[str]) -> str:
    """The one of the workbook's `names` a person means by `chosen`: that name, half of it, a part of it or a longer form of it. '' when it is none of
    them, or could be several: a project's name, for one. A word the two share was a guess here ("Project Alder", Alder Logistics) until the third
    review of 2026-12-22: whose the tables are is for the person to say then."""
    names = sorted(set(names))
    for means in (lambda n: same_entity(n, chosen), lambda n: _says_enough(key_of(chosen)) and (key_of(chosen) in key_of(n) or key_of(n) in key_of(chosen))):
        found = [n for n in names if means(n)]
        if found:
            return found[0] if len(found) == 1 else ""
    return ""


# -- a name taken from the file's own ------------------------------------------------------------------------------------------

#: words of a file name that say what the file is, and not whose. The first product's list, and since 2026-12-23 the words of a trial run: the deck of a file
#: called "<project> testing demo" had "testing demo" in the title of every page.
_OF_THE_FILE = {"project", "databook", "data", "book", "workbook", "fdd", "template", "final", "draft", "copy", "xlsx", "xls", "xlsm", "confidential", "test", "tests", "testing",
                "demo", "sample", "trial", "latest", "updated", "revised", "version", "backup", "测试", "演示", "样本", "示例", "底稿", "数据簿", "最终版", "终稿", "初稿", "副本"}
_NO_NAME = re.compile(r"v\d+|\(\d+\)|(?:19|20)\d{2}(?:[01]\d[0-3]\d)?", re.I)


def _words_of_file(filename: str) -> List[str]:
    return re.sub(r"[._-]+", " ", re.split(r"[\\/]", str(filename or ""))[-1].rsplit(".", 1)[0]).split()


def name_in_filename(filename: str) -> str:
    """The name a file's own name gives, as the first product read it: "Project Alder_databook_final.xlsx" -> "Alder"."""
    return " ".join(w for w in _words_of_file(filename) if w.casefold() not in _OF_THE_FILE and not _NO_NAME.fullmatch(w)).strip()


def without_file_words(name: str, filename: str) -> str:
    """A project's name for the titles of the deck. One that came from the file's name, all of its words standing there, goes without those that say what the file is; a
    legal name, and one a person wrote otherwise, stay as they are."""
    words, there = str(name or "").split(), {w.casefold() for w in _words_of_file(filename)}
    if not words or _LEGAL.search(name) or not all(w.casefold() in there for w in words):
        return name
    return " ".join(w for w in words if w.casefold() not in _OF_THE_FILE and not _NO_NAME.fullmatch(w)) or name
