"""The titles of a workbook's tables, and the company each names (2026-12-22).

A databook can hold the tables of several companies, a tab each or one under the other on the same tab, each titled "Accounts receivable -
<company>". A title is known by where it stands: over the figures of a table, with nothing else on its row but a unit or a date.

Before the second run on a real databook every text written "A - B" was taken for one, wherever it stood. A tenant in a list, a remark, a
lease term "from - to" each began "another entity's block", and everything below it stopped being evidence. The same reading compared such
a text with the plain one beside it on the row and failed, so on a tenancy list read_cells, search_workbook and pin_evidence answered with
an exception.

Reading an account (workbook/databook.py) and showing, finding and pinning cells (sources/entities.py) both ask this module."""
from __future__ import annotations

import re
from typing import Any, Dict, Iterable, List, NamedTuple, Optional, Set, Tuple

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


def name_in(text: Any) -> str:
    """The name a title gives, "Accounts receivable - <name>", without a unit in brackets after it; '' for a text that is no such title."""
    from .inspector import contains_unit_marker
    from .schedules import _extract_entity_name_from_block_title
    name = (_extract_entity_name_from_block_title(str(text or "")) or "").strip()
    unit = re.search(r"\s*[(\uff08\[][^()\uff08\uff09\[\]]*[)\uff09\]]\s*$", name)
    if unit and unit.start() and contains_unit_marker(unit.group()):
        name = name[:unit.start()].strip()
    return "" if not name or is_a_time(name) else name


def _aside(text: str) -> bool:
    """What may stand on a title's row without making it something else: a unit, a date."""
    from .inspector import contains_unit_marker
    from .schedules import parse_date
    return bool(contains_unit_marker(text) or parse_date(text))


def key_of(name: str) -> str:
    return re.sub(r"[\W_]+", "", str(name or "")).casefold()


def _forms(name: str) -> Set[str]:
    """The name as written and, for one written in two languages, each half: the page offers the halves and fills in the report language's."""
    from .preflight import split_bilingual_entity_name
    return {k for k in (key_of(n) for n in (name, *split_bilingual_entity_name(str(name or "")))) if k}


def same_entity(a: str, b: str) -> bool:
    """Whether two names are one entity's: the same name, or one is a half of the other's two-language name."""
    return bool(key_of(a) and key_of(b)) and (key_of(a) in _forms(b) or key_of(b) in _forms(a))


class SheetTitles:
    """One sheet's titled tables. `rows` of a table begin at its title, wherever that stands."""

    def __init__(self, entry: Dict[str, Any]):
        self.blocks = {int(b["id"]): b for b in entry.get("blocks") or []}
        cells = entry.get("cells") or {}
        self.numbers: Dict[int, Set[int]] = {}                               # block -> its rows that hold a figure
        for r, b in zip(cells.get("r") or [], cells.get("block") or []):
            self.numbers.setdefault(int(b), set()).add(int(r))
        self.texts: Dict[Tuple[int, int], List[Tuple[int, str]]] = {}        # (block, row) -> [(column, text)], left to right
        for t in entry.get("texts") or []:
            self.texts.setdefault((int(t[3]), int(t[0])), []).append((int(t[1]), str(t[2])))
        for row in self.texts.values():
            row.sort()
        self.entry = entry
        self.titles: Dict[int, List[Title]] = {}                             # block of figures -> its titles, top to bottom, left to right
        self._where: Optional[Dict[Tuple[int, int], int]] = None

    def _title_row(self, block: int, row: int) -> List[Title]:
        """The titles on a row of a block: every text on it but a unit or a date is one, and no figure stands on it. [] when it is no title row."""
        if row in self.numbers.get(block, ()):
            return []
        titles = []
        for col, text in self.texts.get((block, row), []):
            name = name_in(text)
            if name:
                titles.append(Title(row, col, name, key_of(re.split(r"\s[-\u2013]\s", text, maxsplit=1)[0])))
            elif not _aside(text):
                return []
        return titles

    def candidates(self) -> Dict[int, List[List[Title]]]:
        """block of figures -> the title rows over it: its own rows above its first figure, else those of a block of text just above it."""
        found: Dict[int, List[List[Title]]] = {}
        rows_of: Dict[int, List[int]] = {}
        for block, row in sorted(self.texts):
            rows_of.setdefault(block, []).append(row)
        for block, numbered in self.numbers.items():
            first = min(numbered)
            found[block] = [t for row in rows_of.get(block, []) if row < first and (t := self._title_row(block, row))]
        for block, rows in rows_of.items():
            if block in self.numbers:
                continue
            titled = [t for row in rows if (t := self._title_row(block, row))]
            if not titled:
                continue
            r1, (c0, c1) = self.blocks[block]["rows"][1], self.blocks[block]["cols"]
            for other in self.numbers:
                at = self.blocks[other]
                if not found[other] and r1 < at["rows"][0] <= r1 + TITLE_GAP + 1 and at["cols"][0] - TITLE_SIDE <= c1 and c0 <= at["cols"][1] + TITLE_SIDE:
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
        """The titled table a cell of an untitled block goes with: the one it stands beside, else the nearest above it."""
        spans = {b: (min(self.blocks[b]["rows"][0], t[0].row), self.blocks[b]["rows"][1], *self.blocks[b]["cols"]) for b, t in self.titles.items()}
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

    def others_in(self, region: Iterable[int], own: str) -> str:
        """The first name other than `own` that a title over a cell of the region (first row, last row, first column, last column) gives."""
        r0, r1, c0, c1 = (int(n) for n in region)
        return next((n for r in range(r0, r1 + 1) for c in range(c0, c1 + 1) if (n := self.name_at(r, c)) and not same_entity(n, own)), "")

    def texts_of_others(self, own: str) -> Set[str]:
        """Every text of the sheet that stands only in tables titled for a company other than `own`."""
        if all(same_entity(t.name, own) for titles in self.titles.values() for t in titles):
            return set()
        theirs: Dict[str, bool] = {}
        for (_block, row), texts in self.texts.items():
            for col, text in texts:
                name = self.name_at(row, col)
                theirs[text] = theirs.get(text, True) and bool(name) and not same_entity(name, own)
        return {text for text, only in theirs.items() if only}

    def name_over(self, rows: Iterable[Any], cols: Iterable[Any]) -> str:
        """The name the title over a table read at these rows and columns gives: of its first filled cell that stands under one."""
        cols = [int(c) for c in cols if c is not None]
        return next((n for r in rows if isinstance(r, (int, float)) and r == r for c in cols if (n := self.name_at(int(r), c))), "")


# -- a workbook's titles ------------------------------------------------------------------------------------------------------

def read_titles(digest: Optional[Dict[str, Any]]) -> Dict[str, SheetTitles]:
    """{visible sheet: its titled tables}, from the digest of a workbook."""
    from .digest import visible_sheets
    sheets = {name: SheetTitles(entry) for name, entry in visible_sheets(digest).items()}
    candidates = {name: sheet.candidates() for name, sheet in sheets.items()}
    uses: Dict[str, int] = {}
    for by_block in candidates.values():
        for rows in by_block.values():
            for name in {key_of(t.name) for titles in rows for t in titles}:
                uses[name] = uses.get(name, 0) + 1
    for name, sheet in sheets.items():
        sheet.settle(candidates[name], uses)
    return sheets


def names_of(sheets: Dict[str, SheetTitles]) -> Set[str]:
    """Every name a table of the workbook is titled with."""
    return {t.name for sheet in sheets.values() for titles in sheet.titles.values() for t in titles}


def name_meant(chosen: str, names: Iterable[str]) -> str:
    """The one of the workbook's `names` a person means by `chosen`: that name, half of it, a part of it or a longer form of it, or the only one
    that shares with it a word the others do not have. '' when it is none of them, or could be several: a project's name, for one."""
    names = sorted(set(names))
    for means in (lambda n: same_entity(n, chosen), lambda n: len(key_of(chosen)) > 2 and (key_of(chosen) in key_of(n) or key_of(n) in key_of(chosen))):
        found = [n for n in names if means(n)]
        if found:
            return found[0] if len(found) == 1 else ""

    def words(text: str) -> Set[str]:
        low = str(text or "").casefold()
        return set(re.findall(r"[^\W\d_\u4e00-\u9fff]{3,}", low)) | {run[i:i + 2] for run in re.findall(r"[\u4e00-\u9fff]+", low) for i in range(len(run) - 1)}
    common = set.intersection(*(words(n) for n in names)) if len(names) > 1 else set()
    shared = {n: len((words(n) & words(chosen)) - common) for n in names}
    best = [n for n in names if shared[n] and shared[n] == max(shared.values())]
    return best[0] if len(best) == 1 else ""


def read_from_others(digest: Optional[Dict[str, Any]], entity: str, results: Dict[str, Any]) -> Dict[str, str]:
    """{tab: the company its table is titled for}, for the tabs whose account Python read from a table that is not `entity`'s. Only when the
    workbook's titles use the name: a name they do not use tells no table from another.

    A tab that holds no table of the chosen entity was read all the same, from the first table on it. On a real databook of three companies one
    account of the report on the first was written from the third one's schedule."""
    from . import INTERNAL_ROW_KEY
    sheets = read_titles(digest)
    if not any(same_entity(name, entity) for name in names_of(sheets)):
        return {}
    others: Dict[str, str] = {}
    for tab, result in (results or {}).items():
        frame, titles = (result or {}).get("projection_df"), sheets.get(str(tab))
        if frame is None or titles is None or INTERNAL_ROW_KEY not in getattr(frame, "columns", []):
            continue
        name = titles.name_over(frame[INTERNAL_ROW_KEY].tolist(), [c.get("col_idx") for c in (result.get("columns") or []) if isinstance(c, dict)])
        if name and not same_entity(name, entity):
            others[str(tab)] = name
    return others
