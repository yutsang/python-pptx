"""What a reading leaves out of a workbook, told from the sheets themselves, and a look for it in what was sent.

A text or a figure is left out when it stands in no cell the report is shown: only in hidden ones, in another company's, on a hidden tab, or on
a sheet of the other file that is not its Financials. None of the product's readers is asked what it read, so a way round the judgement of
workbook/scope.py is found wherever it is. The gate looks through a whole run like this (test_scope.Sent), and ad-hoc/databook-probes/sweep_books.py through every
answer on real databooks, where it prints counts only."""
from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any, Iterable, List, NamedTuple, Set, Tuple

#: a figure is written in the sheet's unit or in one of these times it
UNITS = (1, 1e3, 1e4, 1e6)
_NUMBER = re.compile(r"\d[\d,]*(?:\.\d+)?")


class LeftOut(NamedTuple):
    texts: List[str]                       # the first 60 characters of each, spaces as one
    figures: List[float]
    shown: List[str]                       # the texts the report is shown, cut the same way: what a reader that drops everything does not send


def _one_line(text: str) -> str:
    return " ".join(text.split())


def _digits(value: float) -> int:
    """How many figures it has that say something: 7 in 1,234,567 and 2 in 120,000."""
    return len(f"{abs(value):.2f}".rstrip("0").rstrip(".").replace(".", "").strip("0"))


def _read(frames: Iterable[Any]) -> Tuple[Set[str], Set[float]]:
    texts, figures = set(), set()
    for frame in frames:
        for row in frame.itertuples(index=False, name=None):
            for value in row:
                if isinstance(value, str):
                    texts.add(_one_line(value))
                elif isinstance(value, (int, float)) and value == value:
                    figures.add(round(abs(float(value)), 2))
    return texts, figures


def left_out(source: Any, digits: int = 7) -> LeftOut:
    """Of the workbook of a source session, and of the other file its Financials are in. Texts of four letters or more (two Chinese characters count
    as three letters); figures of `digits` digits or more: a shorter one stands somewhere else by chance. Two kinds of text are none of it: the name of
    another company, which a read gives on purpose where it says whose the rows are that it leaves out, and what stands in the product's own files (the
    team's reference sentences use the words a databook uses)."""
    import fdd_utils
    from fdd_utils.sources import explore
    from fdd_utils.workbook import load_workbook_frames, scope, visibility
    own, on = explore.frames(source), explore.visible(source)
    whole, seen = list(load_workbook_frames(source.workbook_path).values()), [visibility.shown(own[name]) for name in on]
    if source.financials_from:
        whole += list(load_workbook_frames(source.financials_from).values())
        own = {**own, "": scope.statements(source.workbook_path, source.ours, source.financials_sheet, source.financials_from)}
        seen.append(visibility.shown(own[""]))
    (texts, figures), (seen_texts, seen_figures) = _read(whole), _read(seen)
    told = {_one_line(whose) for frame in own.values() for *_at, whose in visibility.left_out(frame).theirs}
    files = [p.read_text(encoding="utf-8") for p in Path(fdd_utils.__file__).parent.rglob("*") if p.suffix in (".yml", ".md")]
    everything_shown = "\n".join([*sorted(seen_texts | told), *files])
    known = {round(v * unit, 2) for v in seen_figures for unit in UNITS}
    return LeftOut(sorted({t[:60] for t in texts if len(re.findall(r"[^\W\d_]", t)) + len(re.findall(r"[\u4e00-\u9fff]", t)) // 2 >= 4 and t[:60] not in everything_shown}),
                   sorted(v for v in figures if _digits(v) >= digits and not any(round(v * unit, 2) in known for unit in UNITS)),
                   sorted({t[:60] for t in seen_texts if len(t) >= 4}))


def sent(what: LeftOut, said: Iterable[str]) -> LeftOut:
    """Which of these stand in what was said (JSON texts, as the wire carries them)."""
    said = _one_line(re.sub(r"\\[nrt]", " ", "\n".join(said)))
    pieces = {said[i:i + 3] for i in range(len(said))}                         # looking for ten thousand texts one by one in all of it is slow, and most fail at this
    numbers = {round(float(n.replace(",", "")), 2) for n in _NUMBER.findall(said)}

    def among(texts: List[str]) -> List[str]:
        written = [(t, json.dumps(t, ensure_ascii=False)[1:-1]) for t in texts]
        return [t for t, w in written if all(w[i:i + 3] in pieces for i in range(len(w) - 2)) and w in said]
    return LeftOut(among(what.texts), [v for v in what.figures if any(round(v * unit, 2) in numbers for unit in UNITS)], among(what.shown))
