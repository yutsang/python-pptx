"""What of a workbook is this report's, decided once (2026-12-22).

Two reviews and a real databook of three companies found the same fault in one reader after another: a remark in a hidden column came back as a
note, a hidden label beside a visible figure, a sister company's schedule as an account of this one, its rows from a search. Each reader had a
check of its own, or none. There is one judgement now, made here for a workbook and the company the report is on, and it travels with the frames:

    own cells     the frames own_frames() hands out: the cells of other companies are emptied. Python computes from these: an account's total,
                  its lines, the tie to the Financials. What a sheet hides is still in them, because the total Excel wrote counts it
    shown cells   visibility.shown() of such a frame: without the hidden rows and columns too. Whatever becomes words or a ref for the agent or
                  the deck is read from these: the sheet map, a search, a label, a note, a supporting table, a pin and the same pin read again

Every frame says what it leaves out (visibility.LeftOut), so a tool can tell the agent that something is there and is not read, and why.
Nothing is moved: a cell keeps its Excel address. The Financials come through the same door whichever file they are in (statements()).

Whose the tables are, a person says wherever the workbook leaves it open (settle()). Python had a rule for each case: the name on most tables, the one
whose totals came to the Financials, a word shared with the name typed. The third review the same day had a workbook for each of them on which it read
another company's figures. What the rules are good for is a suggestion, and that is what is left of them (suggested())."""
from __future__ import annotations

from functools import lru_cache
from typing import Any, Callable, Dict, Iterable, List, NamedTuple, Optional, Sequence, Set, Tuple, Union

from .inspector import cached_by_file, file_stamp, load_workbook_frames, profile_own_rows, profile_sheet, profile_workbook
from .titles import SheetTitles, is_one_of, key_of, name_meant, names_as_one, names_of, read_titles, same_entity
from .visibility import emptied, left_out

#: one name, or every name the report's company goes by
Names = Union[str, Sequence[str], None]


class EntityError(RuntimeError):
    """Whose the tables of the workbook are, or whose the Financials chosen are, is for a person to say. `beside` are names that stand in the headings of
    the company's own tables: its group's, a word that is no company ("Alder Group - Databook"), or a second company's."""

    def __init__(self, said: str, beside: Sequence[str] = ()):
        super().__init__(said)
        self.beside = tuple(beside)


class Company(NamedTuple):
    """A name tables of the workbook are titled with."""
    name: str
    tabs: Tuple[str, ...]
    tables: int
    shown: bool                                 # a reader of the workbook sees the name: it does not stand on hidden rows only


@cached_by_file(maxsize=2)
def index(workbook: str) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, SheetTitles]]:
    """({sheet: every filled cell of it, as the digest lists them}, {visible sheet: whose its tables are}) of a workbook as it is, hidden cells
    included: a title on a hidden row still says whose the table is."""
    from .digest import _digest_sheet
    profiles = profile_workbook(workbook)
    entries = {str(name): _digest_sheet(str(name), frame, profiles.get(name) or {}) for name, frame in load_workbook_frames(workbook).items()}
    return entries, read_titles({"sheets": entries})


# -- the names in a workbook ---------------------------------------------------------------------------------------------------------

def _statements(workbook: str, sheet: Optional[str], other_file: Optional[str]) -> Optional[SheetTitles]:
    """The titles of the Financials sheet the report follows: the one named, in this workbook or in the other file, else the only one the workbook has."""
    titles = index(workbook)[1]
    if other_file:
        return _statements_in(str(other_file), file_stamp(other_file), sheet, tuple(sorted(names_of(titles)))) if sheet else None
    named = [sheet] if sheet else [name for name, read in titles.items() if read.is_statements]
    return titles.get(named[0]) if len(named) == 1 else None


@lru_cache(maxsize=2)
def _statements_in(path: str, _stamp: Any, sheet: str, names: Tuple[str, ...]) -> SheetTitles:
    from .digest import _digest_sheet
    frame = load_workbook_frames(path).get(sheet)
    if frame is None:
        raise EntityError(f"the Financials file has no sheet '{sheet}'")
    read = read_titles({"sheets": {sheet: {**_digest_sheet(sheet, frame, profile_sheet(frame, sheet)), "kind": "financial_summary"}}}, names)[sheet]
    read.hides = left_out(frame)
    return read


def _sheets(workbook: str, sheet: Optional[str], other_file: Optional[str]) -> Dict[str, SheetTitles]:
    """Every sheet the report may be made of: the workbook's visible ones, and the Financials sheet of the other file under ''."""
    titles = index(workbook)[1]
    return {**titles, "": _statements(workbook, sheet, other_file)} if other_file and sheet else titles


def companies(workbook: str, typed: str = "", sheet: Optional[str] = None, financials_from: Optional[str] = None) -> List[Company]:
    """The names tables of the workbook are titled with, the one on most tables first; [] when it names nobody, and so tells no table from another. A name
    that titles none and stands in a table of several companies (a column headed Company, a header for each) counts when it is `typed` or the statements'."""
    sheets = _sheets(workbook, sheet, financials_from)
    known = names_of(sheets)
    where: Dict[str, Dict[str, int]] = {}
    for tab, read in sheets.items():
        for _block, titles, _rows in read.tables():
            for name in {t.name for t in titles} & known:
                where.setdefault(name, {})[tab] = where.get(name, {}).get(tab, 0) + 1
    of_statements = {t.name for read in sheets.values() if read.is_statements for titles in read.titles.values() for t in titles}
    for name in [typed, *(of_statements if len(of_statements) == 1 else ())]:
        if name and not is_one_of(name, where):
            listed = [tab for tab, read in sheets.items() if any(t.ours for block in read.numbers for t in read.told_apart(block, name, known))]
            if listed:
                where[name] = {tab: 1 for tab in listed}
    groups: List[List[str]] = []                                             # the ways one company's name is written
    for name in sorted(where, key=lambda n: (-sum(where[n].values()), n)):
        same = next((g for g in groups if is_one_of(name, g)), None)
        same.append(name) if same else groups.append([name])
    found = [Company(g[0], tuple(tab for tab in sheets if any(tab in where[n] for n in g)), sum(sum(where[n].values()) for n in g),
                     any(_is_shown(workbook, n, sheets.get("")) for n in g)) for g in groups]
    return sorted(found, key=lambda c: (-c.tables, c.name))


def _is_shown(workbook: str, name: str, statements: Optional[SheetTitles] = None) -> bool:
    """Whether a reader of the workbook (or of the Financials in the other file) sees this name anywhere: one that stands only on hidden rows is not passed on."""
    key, frames = key_of(name), load_workbook_frames(workbook)
    seen = [(entry, left_out(frames[tab])) for tab, entry in index(workbook)[0].items() if not entry.get("hidden")]
    seen += [(statements.entry, statements.hides)] if statements is not None else []
    return any(key in key_of(t[2]) for entry, hidden in seen for t in entry["texts"] if t[0] not in hidden.rows and t[1] not in hidden.cols)


# -- whose the report is ---------------------------------------------------------------------------------------------------------------

def settle(workbook: str, typed: str = "", own: Optional[Sequence[str]] = None, sheet: Optional[str] = None,
           financials_from: Optional[str] = None) -> Tuple[Tuple[str, ...], str]:
    """(every name the report's company goes by, the workbook's own name for it as a reader sees it or '').

    `own` is what a person said: the names whose tables are the report's, [] for none of them. Not said, it is settled only where nothing is open: the
    workbook names nobody, or the name typed is written on its tables; or it is a part of one of them, or one name is all there is, and that name is on most
    schedules or on the Financials ("Alder" was enough to read the one table of Alder East's into a report on Alder West, whose own have no
    title). Otherwise this stops, and says which names there are and what it would suggest."""
    typed = str(typed or "").strip()
    found = companies(workbook, typed, sheet, financials_from)
    names = [c.name for c in found]
    meant = name_meant(typed, names) if typed else ""
    written = bool(meant) and same_entity(typed, meant)
    if own is not None:
        said = [str(n).strip() for n in own if str(n or "").strip()]
        strange = [n for n in said if not is_one_of(n, names)]
        if strange:
            raise EntityError(f"no table of the workbook is titled for {' or '.join(strange)}: " + (f"its tables are titled for {', '.join(names)}" if names else "they name no company"))
        ours = sorted((n for n in names if is_one_of(n, said)), key=lambda n: n != meant)     # the one the person wrote first: a bank can stand on more tables
        if written and meant not in ours:
            raise EntityError(f"the report is on '{typed}', and {meant} is not among the names said to be its own ({', '.join(ours) or 'none'}): say which of the two it is")
        if names and not ours and not typed:
            raise EntityError(f"none of the names the tables are titled with ({', '.join(names)}) is the report's company: write the name of the company it is on")
    else:
        ours = [c.name for c in found if (c.name == meant or (len(found) == 1 and not meant)) and (written or _is_the_workbooks(workbook, c))]
        if found and not ours:
            likely = suggested(workbook, found, sheet, financials_from)
            raise EntityError(f"the tables of the workbook are titled for {_listed(found)}" + (f", and '{typed}' is none of them as written" if typed else "") + ". Say which of these names are the "
                              "report's own company's; the tables of the others are left out" + (f". The Financials, or the number of its tables, point to {likely}" if likely else "")
                              + ". On the command line: --own NAME, once for each, or --own none")
        beside = _in_one_heading(workbook, ours, names)
        if beside:
            raise EntityError(f"tables titled for {ours[0]} stand under the name {', '.join(beside)} as well: say whether that is the report's company too (a group's name over its own "
                              f"tables), or another one. On the command line: --own \"{ours[0]}\", and --own \"{beside[0]}\" too when it is", beside)
    if typed and meant not in ours:
        ours.append(typed)
    shown = {c.name for c in found if c.shown}
    return tuple(ours), next((n for n in ours if n in shown), "")


def refuse_nothing_left(workbook: str, own: Names) -> None:
    """Raises EntityError when a reading that found no schedule left out tables of other names: the answer to whose they are is what to look at first."""
    left = sorted(n for n in names_of(index(workbook)[1]) if not is_one_of(n, names_as_one(own)))
    if left:
        raise EntityError(f"no schedule is left to read: the tables of the workbook stand under the name {' or '.join(left)}, which was not said to be the report's. A group's name, or a "
                          "heading that is no company, has to be said too when it stands over the report's own tables")


def _listed(found: List[Company]) -> str:
    def tabs(c: Company) -> str:
        named = [tab or "the Financials" for tab in c.tabs]
        return ", ".join(named[:4]) + (f" and {len(named) - 4} more" if len(named) > 4 else "")
    return "; ".join(f"{c.name} ({tabs(c)})" for c in found)


def _is_the_workbooks(workbook: str, company: Company) -> bool:
    """Whether a name is the workbook's: on more than half of its schedules, or on its Financials. A loan titled with its bank is not."""
    entries, titles = index(workbook)
    schedules = [tab for tab in titles if entries[tab].get("kind") == "financial_schedule"]
    return sum(tab in company.tabs for tab in schedules) * 2 > len(schedules) or any(read.is_statements and read.names_on([company.name]) for read in titles.values())


def _in_one_heading(workbook: str, ours: Sequence[str], names: Sequence[str]) -> List[str]:
    """The other names that stand over tables titled for this company, in the same heading: a group's on every page, or a second company's."""
    over = {name for read in index(workbook)[1].values() for block, titles, rows in read.tables() for t in titles if is_one_of(t.name, ours)
            for name in read.names_over(block, read.titles[block], rows[0], t.col)}
    return [n for n in names if is_one_of(n, over) and not is_one_of(n, ours)]


def suggested(workbook: str, found: List[Company], sheet: Optional[str] = None, financials_from: Optional[str] = None) -> str:
    """The company it most likely is, for a person to confirm: the one the Financials are of, by the name on them, else by the totals of its tables, when at
    least half of them are figures of the Financials; else the one most tables are titled with. '' when none is ahead."""
    names = [c.name for c in found]
    statements = _statements(workbook, sheet, financials_from)
    on = [n for n in names if is_one_of(n, statements.names_on(names))] if statements is not None else []
    if len(on) == 1:
        return on[0]
    held = _held(workbook, statements)
    tied = {n: [sum(h[i] for name, h in held.items() if is_one_of(name, [n])) for i in (0, 1)] for n in names}
    for score in ({n: some if some * 2 >= of else 0 for n, (some, of) in tied.items()}, {c.name: c.tables for c in found}):
        best = sorted(names, key=lambda n: -score[n])
        if best and score[best[0]] and (len(best) == 1 or score[best[0]] > score[best[1]]):
            return best[0]
    return ""


#: the units a schedule and the Financials are written in, one against the other: the same, ten thousands against thousands, thousands against yuan, ten thousands against yuan
_SCALES = (1, 0.1, 0.001, 0.0001)


def _pairs(row: Dict[int, float]) -> Set[Tuple[int, int]]:
    """The figures of a row two by two, in every unit the other side may be written in. Two figures of a row that both stand in one row of the Financials say
    whose the table is with three digits each, which one figure alone does not (an account of 3,460 thousand was not told of until the third review)."""
    values = [abs(v) for _c, v in sorted(row.items()) if v]
    return {tuple(sorted(pair)) for a, b in zip(values, values[1:]) for s in _SCALES if min(pair := (round(a * s), round(b * s))) >= 100}


def _held(workbook: str, statements: Optional[SheetTitles]) -> Dict[str, Tuple[int, int]]:
    """{name: (how many of the tables titled with it come to figures of the Financials, how many have a total to compare)}.

    What stands after a title's dash is a company, or a way of cutting the figures ("Accounts receivable - Ageing"), a phase, a bank, and they are written
    alike. The figures tell what the wording does not: the report's own tables come to the Financials it follows, whatever they are titled. On a real
    workbook of three companies 21 to 23 of the 22 to 25 tables of the company the Financials are of did, and two or three of each of the others'. An
    equal total is not proof of whose a table is, so nothing is read or left out by this: it makes a suggestion (suggested) or a warning (taken_for_others)."""
    from .schedules import _row_type
    if statements is None:
        return {}
    lines = {pair for rows in statements.numbers.values() for row in rows.values() for pair in _pairs(row)}
    counted: Dict[str, Tuple[int, int]] = {}
    for read in index(workbook)[1].values():
        for block, _titles, rows in () if read.is_statements else read.tables():
            totals = {r for r in rows if any(_row_type(text) in ("total", "subtotal") for _c, text in read.texts.get((block, r), []))} | {rows[-1]}
            of_name: Dict[str, Set[Tuple[int, int]]] = {}
            for r in totals:
                part: Dict[str, Dict[int, float]] = {}
                for c, value in read.numbers[block][r].items():
                    for name in set(read.names_over(block, read.titles[block], r, c)):
                        part.setdefault(name, {})[c] = value
                for name, row in part.items():
                    of_name.setdefault(name, set()).update(_pairs(row))
            for name, pairs in of_name.items():
                if pairs:
                    tied, of = counted.get(name, (0, 0))
                    counted[name] = (tied + bool(pairs & lines), of + 1)
    return counted


def taken_for_others(workbook: str, own: Names, financials_sheet: Optional[str] = None, financials_from: Optional[str] = None) -> List[str]:
    """The names whose tables were left out as another company's though at least half of them come to figures of the report's own Financials. They stay out;
    the person is told, for it may be a heading and no company at all."""
    ours = names_as_one(own)
    held = _held(workbook, _statements(workbook, financials_sheet, financials_from)) if ours else {}
    return sorted(name for name, (tied, of) in held.items() if tied and tied * 2 >= of and not is_one_of(name, ours))


def titles_over_no_table(workbook: str, own: Names) -> List[Tuple[str, int, int, str]]:
    """[(sheet, row, column, the name)]: titles of other companies that stand over no table, on sheets where the report reads a table that nothing is written over.
    Whose that table is, is for a person to say; until they do it is read as the report's own, as every untitled table is."""
    ours = _stripped(own)
    return [(sheet, t.row, t.col, t.name) for sheet, read in index(workbook)[1].items() if read.unplaced
            for t in read.over_no_table(_asked(str(workbook), file_stamp(workbook), ours, sheet)) if not is_one_of(t.name, ours)]


def financials_of(workbook: str, own: Names) -> Optional[str]:
    """The Financials sheet that names the report's company and no other, when exactly one does: a workbook of three companies has three."""
    titles, ours = index(workbook)[1], names_as_one(own)
    known = names_of(titles)
    named = {sheet: read.names_on(known) for sheet, read in titles.items() if read.is_statements}
    found = [sheet for sheet, on in named.items() if on and all(is_one_of(n, ours) for n in on)]
    return found[0] if len(found) == 1 else None


def refuse_another_companys(workbook: str, own: Names, sheet: Optional[str], financials_from: Optional[str] = None) -> None:
    """Raises EntityError when the Financials sheet the report is to follow says that it is of other companies only."""
    ours, statements = names_as_one(own), _statements(workbook, sheet, financials_from) if sheet else None
    on = statements.names_on(names_of(_sheets(workbook, sheet, financials_from))) if statements is not None else []
    if on and not any(is_one_of(n, ours) for n in on):
        theirs = None if financials_from else financials_of(workbook, ours)
        raise EntityError(f"the Financials sheet '{sheet}' is {' and '.join(sorted(on))}'s, and the report is on {ours[0] if ours else 'none of them'}: choose " + (f"the sheet '{theirs}'" if theirs else "its own Financials sheet")
                          + f", or say that {'this name is' if len(on) == 1 else 'these names are'} the report's company too")


# -- the frames ------------------------------------------------------------------------------------------------------------------------------

def own_frames(workbook: str, own: Names) -> Tuple[Dict[str, Any], Dict[str, Dict[str, Any]]]:
    """({sheet: its frame, the cells of other companies emptied}, {sheet: its profile, of that frame}) for a report on the company of these names. The
    frames are shared: a reader that changes one takes a copy. A workbook that names companies is not handed out before it is said which one it is for."""
    return _divided(str(workbook), file_stamp(workbook), _stripped(own))


def _stripped(own: Names) -> Tuple[str, ...]:
    return tuple(n for n in (name.strip() for name in names_as_one(own)) if n)


@lru_cache(maxsize=4)
def _divided(workbook: str, _stamp: Any, ours: Tuple[str, ...]) -> Tuple[Dict[str, Any], Dict[str, Dict[str, Any]]]:
    frames, profiles = dict(load_workbook_frames(workbook)), dict(profile_workbook(workbook))
    titles = index(workbook)[1]
    known = names_of(titles)
    if known and not ours:
        raise EntityError(f"the tables of the workbook are titled for {', '.join(sorted(known))}, and it was not said which of them the report is on")
    for sheet, read in titles.items() if ours else ():
        mine = _own_part(workbook, frames[sheet], read, ours, known)
        if mine is not frames[sheet]:
            frames[sheet] = mine
            profiles[sheet] = {**profiles[sheet], **profile_own_rows(mine, sheet)}
            if not mine.notna().to_numpy().any():
                profiles[sheet]["sheet_kind"] = "other"                      # a sister's Financials is told by its tab's name even when emptied, and the mapping took it for its reference
    return frames, profiles


def _own_part(workbook: str, frame: Any, read: SheetTitles, ours: Tuple[str, ...], known: Iterable[str], statements: Optional[SheetTitles] = None) -> Any:
    """The frame with the cells of other companies emptied; the frame itself when it holds none."""
    spans = read.theirs(ours, known)
    if not spans:
        return frame
    said = {whose: whose if whose and _is_shown(workbook, whose, statements) else "" for *_at, whose in spans}
    mine = emptied(frame, spans=spans)
    mine.attrs["left_out"] = left_out(frame)._replace(theirs=tuple((r, a, b, said[whose]) for r, a, b, whose in spans))
    return mine


def statements(workbook: str, own: Names, sheet: Optional[str], financials_from: Optional[str] = None) -> Any:
    """The frame of the Financials sheet the report follows, of this workbook or of another file; None when there is none. The sheet of another file was
    read by itself until the third review: with two companies' statements on it the first was taken, and what it hides was named to the agent."""
    if not sheet:
        return None
    if not financials_from:
        return own_frames(workbook, own)[0].get(sheet)
    return _other_files(str(workbook), file_stamp(workbook), _stripped(own), str(financials_from), file_stamp(financials_from), sheet)


@lru_cache(maxsize=2)
def _other_files(workbook: str, _stamp: Any, ours: Tuple[str, ...], path: str, _its_stamp: Any, sheet: str) -> Any:
    read = _statements(workbook, sheet, path)
    return _own_part(workbook, load_workbook_frames(path)[sheet], read, ours, names_of(_sheets(workbook, sheet, path)), read)


def is_another_companys(workbook: str, own: Names, sheet: str, row: int, col: int) -> bool:
    """The same judgement for a cell that may hold no value: a formula stands there and the file stored no result for it."""
    return _asked(str(workbook), file_stamp(workbook), _stripped(own), sheet)(row, col) is not None


@lru_cache(maxsize=8)
def _asked(workbook: str, _stamp: Any, ours: Tuple[str, ...], sheet: str) -> Callable[[int, int], Optional[str]]:
    titles = index(workbook)[1]
    return titles[sheet].whose(ours, names_of(titles)) if ours and sheet in titles else lambda row, col: None
