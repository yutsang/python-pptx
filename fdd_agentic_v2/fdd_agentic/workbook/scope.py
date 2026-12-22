"""What of a workbook is this report's, decided once (2026-12-22).

Two reviews and a real databook of three companies found the same fault in one reader after another: a remark in a hidden column came back as a
note, a hidden label beside a visible figure, a sister company's schedule as an account of this one, its rows from a search. Each reader had a
check of its own, or none. There is one judgement now, made here for a workbook and the company the report is on, and it travels with the frames:

    own cells     the frames own_frames() hands out: the cells of other companies are emptied. Python computes from these: an account's total,
                  its lines, the tie to the Financials. What a sheet hides is still in them, because the total Excel wrote counts it
    shown cells   visibility.shown() of such a frame: without the hidden rows and columns too. Whatever becomes words or a ref for the agent or
                  the deck is read from these: the sheet map, a search, a label, a note, a supporting table, a pin and the same pin read again

Every frame says what it leaves out (visibility.LeftOut), so a tool can tell the agent that something is there and is not read, and why.
Nothing is moved: a cell keeps its Excel address."""
from __future__ import annotations

from functools import lru_cache
from typing import Any, Dict, List, Optional, Set, Tuple

from .inspector import cached_by_file, file_stamp, load_workbook_frames, profile_own_rows, profile_sheet, profile_workbook
from .titles import SheetTitles, key_of, name_meant, names_of, read_titles, same_entity
from .visibility import emptied, left_out


class EntityError(RuntimeError):
    """The workbook holds several companies' tables and nothing says which of them the report is on, or the Financials chosen are another's."""


@cached_by_file(maxsize=2)
def index(workbook: str) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, SheetTitles]]:
    """({sheet: every filled cell of it, as the digest lists them}, {visible sheet: whose its tables are}) of a workbook as it is, hidden cells
    included: a title on a hidden row still says whose the table is."""
    from .digest import _digest_sheet
    profiles = profile_workbook(workbook)
    entries = {str(name): _digest_sheet(str(name), frame, profiles.get(name) or {}) for name, frame in load_workbook_frames(workbook).items()}
    return entries, read_titles({"sheets": entries})


def _statements(workbook: str, sheet: Optional[str], other_file: Optional[str]) -> Optional[SheetTitles]:
    """The Financials sheet the report follows (it may be a sheet of another file)."""
    return _statements_in(other_file, file_stamp(other_file), sheet) if sheet and other_file else index(workbook)[1].get(sheet or "")


@lru_cache(maxsize=2)
def _statements_in(path: str, _stamp: Any, sheet: str) -> SheetTitles:
    import pandas as pd
    from .digest import _digest_sheet
    frame = pd.read_excel(path, sheet_name=sheet, header=None, engine="openpyxl")
    return SheetTitles(_digest_sheet(sheet, frame, profile_sheet(frame, sheet)), sheet)


#: a figure in thousands and the same one in yuan are told alike by their first digits: with fewer than these, two figures say nothing of each other
FEWEST_DIGITS, MOST_DIGITS = 4, 7


def _digits(value: Any) -> str:
    """A figure's digits, from its first to its last that is not nothing: 42,373,118.20 and 0.0423731182 are both 423731182."""
    return f"{abs(float(value)):.9e}".split("e")[0].replace(".", "").rstrip("0")


def _leading(value: Any, digits: int) -> str:
    return f"{abs(float(value)):.{digits - 1}e}".split("e")[0].replace(".", "")


def _held(workbook: str, statements: Optional[SheetTitles]) -> Dict[str, int]:
    """{name: how many of the tables titled with it come to figures of the Financials}, for the names at least half of whose tables do.

    What stands after a title's dash is a company, or a way of cutting the figures ("Accounts receivable - Ageing"), a phase, a bank, and they are
    written alike. The figures tell what the wording does not: the report's own tables come to the Financials it follows, whatever they are titled,
    and a sister's do not. On a real workbook of three companies 21 to 23 of the 22 to 25 tables of the company the Financials are of did, and two or
    three of each of the others' (2026-12-22). It is asked only where no name settles whose the report is: an equal total is not proof of whose a table is."""
    from .schedules import _row_type
    if statements is None:
        return {}
    exact: Set[str] = set()                                                  # the figures of the Financials by all their digits, and by fewer
    cut: Set[str] = set()
    for value in (statements.entry.get("cells") or {}).get("v") or []:
        digits = min(len(_digits(value)), MOST_DIGITS)
        if digits >= FEWEST_DIGITS:
            exact.add(_leading(value, digits))
            cut.update(_leading(value, d) for d in range(FEWEST_DIGITS, digits + 1))

    def stands_there(value: Any, digits: int) -> bool:                       # to the digits of whichever of the two is written shorter
        return _leading(value, digits) in cut or any(_leading(value, d) in exact for d in range(FEWEST_DIGITS, digits))
    entries, titles = index(workbook)
    counted: Dict[str, Tuple[int, int]] = {}                                 # name -> (its tables that do, its tables with a total to compare)
    for sheet, read in titles.items():
        if read.is_statements or not read.titles:
            continue
        figures: Dict[int, Dict[int, List[Tuple[int, Any]]]] = {}
        cells = entries[sheet]["cells"]
        for r, c, value, block in zip(cells["r"], cells["c"], cells["v"], cells["block"]):
            if int(block) in read.titles:
                figures.setdefault(int(block), {}).setdefault(int(r), []).append((int(c), value))
        for block, rows in figures.items():
            begins = sorted({t.row for t in read.titles[block]})
            tables: Dict[Tuple[int, str], Dict[str, bool]] = {}              # (the row its title stands on, the name) -> {a figure of its totals: it is the Financials'}
            for i, begin in enumerate(begins):
                its = [r for r in rows if r > begin and (i + 1 == len(begins) or r < begins[i + 1])]
                totals = {r for r in its if any(_row_type(text) in ("total", "subtotal") for _c, text in read.texts.get((block, r), []))} | set(its[-1:] and [max(its)])
                for r in totals:
                    for c, value in rows[r]:
                        digits = min(len(_digits(value)), MOST_DIGITS)
                        if digits >= FEWEST_DIGITS:
                            tables.setdefault((begin, read.name_at(r, c)), {})[_leading(value, digits)] = stands_there(value, digits)
            for (_begin, name), found in tables.items():
                hits = sum(found.values())
                tied, of = counted.get(name, (0, 0))
                counted[name] = (tied + (hits > 1 or (hits == 1 and len(found) < 3)), of + 1)
    return {name: tied for name, (tied, of) in counted.items() if tied and tied * 2 >= of}


def financials_of(workbook: str, chosen: str) -> Optional[str]:
    """The Financials sheet that names the company a person chose, when exactly one does: a workbook of three companies has three."""
    _entries, titles = index(workbook)
    names = sorted(names_of(titles))
    meant = name_meant(chosen, names)
    found = [sheet for sheet, read in titles.items() if meant and read.is_statements and read.names_on(names) == [meant]]
    return found[0] if len(found) == 1 else None


def report_entity(workbook: str, chosen: str, financials_sheet: Optional[str] = None, financials_from: Optional[str] = None) -> str:
    """The company the report is on, by the name the workbook uses for it; '' when the workbook names no company, and so tells no table from another.

    The name a person gives comes first. A project's name, or none, is no company of the workbook: then the Financials sheet the report follows
    says whose it is, by the name on it, else by its figures (_held), else the company more than half of the titled tables are for. A project's name
    that shares a word with one of the companies ("Project Alder", Alder Logistics) is a guess: it settles what nothing else does and overrules
    nothing. When these disagree or say nothing, it stops and asks. Before, the first table of each tab was read, and one report could be made of
    three companies' accounts.

    It asks only where the workbook does tell its companies apart by title, which takes a title on more than half of its schedules. Where a loan or
    two is titled with its bank and nothing else has a name, no table is left out; nor where the Financials' figures stand in tables of several
    names with none in the lead ("- Ageing", "- Breakdown"), and the person gave a name that is none of these. unsettled() says so to the person."""
    entries, titles = index(workbook)
    names = sorted(names_of(titles))
    chosen = str(chosen or "").strip()
    meant = name_meant(chosen, names, guess=False)
    if not meant and chosen and any(read.told_apart(block, chosen, names) for read in titles.values() for block in read.numbers):
        meant = chosen                                                       # no title has the name, a table of several companies does
    statements = _statements(workbook, financials_sheet, financials_from) if names else None
    on = statements.names_on(names) if statements is not None else []
    if meant and len(on) == 1 and not same_entity(on[0], meant):
        theirs = financials_of(workbook, meant) if not financials_from else None
        raise EntityError(f"the Financials sheet '{financials_sheet}' is {on[0]}'s and the report is on {meant}: choose " + (f"the sheet '{theirs}'" if theirs else f"{meant}'s own Financials sheet"))
    if meant or not names:
        return meant
    schedules = [read for sheet, read in titles.items() if entries[sheet].get("kind") == "financial_schedule"]
    if sum(bool(read.titles) for read in schedules) * 2 <= len(schedules):
        return on[0] if len(on) == 1 else ""
    held = _held(workbook, statements)
    if len(on) == 1:
        says = on
    elif held:
        says = [name for name, tables in held.items() if tables * 4 > sum(held.values()) * 3]      # a sister's one table can come to a figure of ours, too
    else:
        tables = [{t.name for t in table} for read in titles.values() for table in read.titles.values()]
        says = [name for name in names if sum(name in table for table in tables) * 2 > len(tables)]
    guessed = name_meant(chosen, names)
    settled = set(says) | ({guessed} - {""})
    if len(settled) == 1:
        return settled.pop()
    if held and chosen and not settled:
        return ""
    raise EntityError(f"the tables of the workbook are titled for {len(names)} companies ({', '.join(names)}), and " + (f"'{chosen}' is none of them" if chosen else "none was named")
                      + ": name the one the report is on. What stands after the dash of a title is read as a company; if these are none, write the titles without it")


def unsettled(workbook: str, own: str) -> List[str]:
    """The names tables of the workbook are titled with when the report was settled on none of them, so that no table was left out."""
    return [] if own else sorted(names_of(index(workbook)[1]))


def taken_for_others(workbook: str, own: str, financials_sheet: Optional[str] = None, financials_from: Optional[str] = None) -> List[str]:
    """The names whose tables were left out as another company's though at least half of them come to figures of the report's own Financials. They stay
    out, since an equal total is no proof of whose a table is; the person is told, for it may be a heading and no company at all."""
    return sorted(name for name in (_held(workbook, _statements(workbook, financials_sheet, financials_from)) if own else ()) if not same_entity(name, own))


def own_frames(workbook: str, own: str) -> Tuple[Dict[str, Any], Dict[str, Dict[str, Any]]]:
    """({sheet: its frame, the cells of other companies emptied}, {sheet: its profile, of that frame}) for a report on `own`. The frames are shared:
    a reader that changes one takes a copy."""
    return _divided(str(workbook), file_stamp(workbook), str(own or "").strip())


@lru_cache(maxsize=4)
def _divided(workbook: str, _stamp: Any, own: str) -> Tuple[Dict[str, Any], Dict[str, Dict[str, Any]]]:
    frames, profiles = dict(load_workbook_frames(workbook)), dict(profile_workbook(workbook))
    if not own:
        return frames, profiles
    entries, titles = index(workbook)
    known = sorted(names_of(titles))
    printed: Dict[str, bool] = {"": True}
    for sheet, read in titles.items():
        spans = read.theirs(own, known)
        if not spans:
            continue
        for name in {whose for *_at, whose in spans} - set(printed):
            printed[name] = _is_shown_somewhere(name, entries, frames)
        mine = emptied(frames[sheet], spans=spans)
        mine.attrs["left_out"] = left_out(frames[sheet])._replace(theirs=tuple((r, a, b, whose if printed[whose] else "") for r, a, b, whose in spans))
        frames[sheet] = mine
        profiles[sheet] = {**profiles[sheet], **profile_own_rows(mine, sheet)}
        if not mine.notna().to_numpy().any():
            profiles[sheet]["sheet_kind"] = "other"                          # a sister's Financials is told by its tab's name even when emptied, and the mapping took it for its reference
    return frames, profiles


def _is_shown_somewhere(name: str, entries: Dict[str, Dict[str, Any]], frames: Dict[str, Any]) -> bool:
    """Whether a reader of the workbook sees this name anywhere: one that stands only on hidden rows is not passed on."""
    key = key_of(name)
    for sheet, entry in entries.items():
        hidden = left_out(frames[sheet])
        if not entry.get("hidden") and any(key in key_of(t[2]) for t in entry["texts"] if t[0] not in hidden.rows and t[1] not in hidden.cols):
            return True
    return False
