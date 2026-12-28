"""The hard conditions of a report, held by Python.

A paragraph is checked when it is written and again whenever the report is checked:

  refused (it does not enter the report; the tool says why)
    a cite that names nothing, that was never shown to the model in this session, or that holds something else since the workbook was read
    again; a figure that could not be computed; a direction the figure does not have; a tab's total stated where the Financials says
    otherwise; a typed amount or percentage that no figure of its own sentence holds; a date (typed, or printed by a handle) that is not
    the date of a figure of its sentence; in a sentence that prints figures of more than one date, a date that does not stand next to its
    own figure, or a figure left without one; a change set beside a figure of the same line at a date it does not run between, or printed
    with nothing that shows the date it is measured from; a line of a schedule, or another account, printed without the name the databook
    gives it next to it ({{F5|name}}), or a name next to a figure of another line; a cause said to be the databook's with no text of the
    databook behind it

  marked for a person (it enters the report, the deck colours it, the delivery says so)
    a figure read from the grid whose unit or period only the agent read; a figure pinned from a sheet Python mapped to no account (what
    it is, is the agent's reading); a breakdown that does not add up to its total; an account the Financials does not tie; a typed number
    nothing cited holds; a cause that is the agent's own inference (shown as one)

What a paragraph should say, which figures matter and how far to look are not here: they are the agent's. There is no word list and no rule
about how a sentence is phrased: the checks read the cites, the forms, the digits and where each of them stands in its sentence. The words
between two figures are never read, which is why a sentence with figures of two dates must put each date next to its own figure: Python can
place a date, it cannot tell "X as at D, against Y" from the same sentence with X and Y exchanged. A name is held the same way: Python
prints it from the databook and checks that it stands next to a figure of its own line."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from ..errors import ToolError
from . import handles as H
from .evidence import short_period_forms
from .state import BAND, BODY, BRIDGE, ITEM, SUMMARY, Paragraph, Section

RED, ORANGE, BLUE = "hallucination", "reasoning", "inference"
_NUMBER = re.compile(r"(?<![A-Za-z_\d.])\d[\d,]*(?:\.\d+)?")
_ENDS = "。！？；;!?"


@dataclass
class Checked:
    ok: bool = True
    refusals: List[Dict[str, str]] = field(default_factory=list)
    rendered: str = ""
    earlier: Tuple[str, ...] = ()                                            # how the same paragraph was printed before: its handles and nothing else, until 2026-12-23, and then until e49c431
    cites: List[Dict[str, Any]] = field(default_factory=list)
    marks: List[Dict[str, Any]] = field(default_factory=list)

    def refuse(self, code: str, message: str) -> None:
        self.ok = False
        if not any(r["code"] == code and r["message"] == message for r in self.refusals):
            self.refusals.append({"code": code, "message": message})

    def mark(self, code: str, severity: str, message: str, clause: str, colour: str = ORANGE) -> None:
        if not any(m["code"] == code and m["message"] == message and m["clause"] == clause for m in self.marks):      # a ref printed twice in a sentence is marked once
            self.marks.append({"code": code, "severity": severity, "message": message, "clause": clause, "colour": colour})


def sentence_spans(text: str) -> List[Tuple[int, int]]:
    """Where each sentence of the text starts and ends: after 。！？；;!? and after a full stop that a space or the end follows."""
    spans, start, n = [], 0, len(text)
    for i, ch in enumerate(text):
        end = ch in _ENDS or (ch == "." and (i + 1 == n or text[i + 1].isspace()) and not (i > 0 and text[i - 1].isdigit() and i + 1 < n and text[i + 1].isdigit()))
        if ch == "\n":
            end = True
        if end:
            if text[start:i + 1].strip():
                spans.append((start, i + 1))
            start = i + 1
    if text[start:].strip():
        spans.append((start, n))
    return spans


def _period_key(mention: Dict[str, Any]) -> Tuple[Any, ...]:
    if mention["kind"] == "date":
        return (mention["year"], mention["month"], mention["day"])
    if mention["kind"] == "month":
        return (mention["year"], mention["month"])
    return (mention["year"],)


def _period_matches(key: Tuple[Any, ...], periods: List[str]) -> bool:
    for p in periods:
        try:
            y, m, d = (int(x) for x in str(p)[:10].split("-"))
        except Exception:                                                    # noqa: BLE001
            continue
        if key == (y, m, d)[:len(key)]:
            return True
    return False


def _contract_checks(contract: Any, period: Optional[str]) -> Dict[str, str]:
    return {c["kind"]: c["status"] for c in (getattr(contract, "checks", None) or []) if c.get("period") == period}


def _where(record: Dict[str, Any]) -> str:
    if record.get("where"):
        return str(record["where"])
    sheet, row = record.get("sheet"), record.get("row")
    if sheet and row is not None:
        return f"{sheet}, row {int(row) + 1}"
    return str(sheet or record.get("formula") or "")


def _cite_entry(record: Dict[str, Any], how: str) -> Dict[str, Any]:
    out = {"cite": record["cite"], "identity": record["identity"], "kind": record.get("dkind") or record.get("kind"), "how": how, "where": _where(record)}
    if record.get("value") is not None:
        out["value"] = round(float(record["value"]), 6 if record.get("measure") == "percent" else 2)
    if record.get("period"):
        out["period"] = record["period"]
    if record.get("line"):
        out["line"] = str(record["line"])[:80]
    return out


def _dates_beside_figures(singles: List[Tuple[int, str]], named: List[Dict[str, Any]], loose: List[str]) -> str:
    """A sentence prints figures of more than one date (`singles`: where each stands, and its date) and names dates (`named`). Python does not
    read the words between them, so it can tell which figure a date belongs to in one case only: the date stands next to a figure of that date,
    with no figure of another date between them. Returns what is wrong, or "" when every run of figures of one date has that date beside it.

    Held by position alone: a date before the first figure or after the last is that figure's; between two figures of different dates it is the
    date of the one it matches, the earlier figure's dates coming before the later figure's. A date of neither neighbour is let through only as
    an end of a change the sentence prints (`loose`). A figure left with no date of its own fails the sentence: with one date and two figures
    Python cannot tell "X as at D, against Y a year earlier" from the same sentence with X and Y the other way round.

    One other shape is read: the dates standing together on one side of all the figures, one date to each run of figures and in the same order
    ("As at D1 and D0, the balance was X1 and X0", "D0及D1余额分别为X0和X1")."""
    count = len(singles)
    run = [0] * count
    for i in range(1, count):
        run[i] = run[i - 1] + (singles[i][1] != singles[i - 1][1])
    if all(d["start"] < singles[0][0] for d in named) or all(d["start"] > singles[-1][0] for d in named):
        runs = [singles[i][1] for i in range(count) if i == 0 or run[i] != run[i - 1]]
        if len(named) == len(runs) and all(_period_matches(d["key"], [period]) for d, period in zip(named, runs)):
            return ""
    dated = [False] * (run[-1] + 1)
    for i in range(count + 1):                                               # the stretch between figure i-1 and figure i
        low = singles[i - 1][0] if i else -1
        high = singles[i][0] if i < count else None
        later_seen = False
        for d in named:
            if d["start"] <= low or (high is not None and d["start"] >= high):
                continue
            before = bool(i) and _period_matches(d["key"], [singles[i - 1][1]])
            after = i < count and _period_matches(d["key"], [singles[i][1]])
            if before and after:
                if singles[i - 1][1] != singles[i][1]:
                    return f"{d['text']} could be the date of the figure before it or of the one after it: print the full date with the figure's own handle"
                dated[run[i]] = True
            elif before:
                if later_seen:
                    return f"{d['text']} comes after the date of the next figure: put each date next to its own figure"
                dated[run[i - 1]] = True
            elif after:
                later_seen = True
                dated[run[i]] = True
            elif not _period_matches(d["key"], loose):
                return f"{d['text']} stands next to a figure of another date"
    if not all(dated):
        return "one of the figures has no date of its own next to it"
    return ""


def _each_with_its_date(evidence: Any, here: List[Tuple[int, Dict[str, Any]]], named: List[Dict[str, Any]]) -> str:
    """The figures a refused sentence prints, each with its ref and the date it is of; and for one whose date the sentence does not name, the same line at the dates it does.

    2026-12-23, a real run: "of the balance at the end of 2023, one line was 0", with that line's ref of the latest date. It was told that "one of the figures has no
    date of its own", not which, and moved its commas and full stops about until the run was ended. Python has the date of every ref."""
    said = []
    for _at, r in here:
        if not r.get("periods"):
            continue
        others = []
        if r["kind"] == "fact" and not any(_period_matches(d["key"], r["periods"]) for d in named):
            for f in evidence.contract(r["account"]).facts:
                if (f.get("role"), str(f.get("line") or ""), f.get("basis")) == (r.get("role"), r.get("line"), r.get("basis")) \
                        and f"{r['account']}|{f['ref']}" in evidence.seen and any(_period_matches(d["key"], [f.get("period")]) for d in named):
                    others.append(f"{r['account']}:{f['ref']} at {f['period']}")
        said.append(f"{r['cite']} ({r['printed']}) is of {' to '.join(r['periods'])}" + (f", and the same line is in {', '.join(others)}" if others else ""))
    return "; ".join(dict.fromkeys(said))


def sheet_of(source: Any, account: str) -> str:
    """The sheet Python reads an account's figures from (the page's sheet for QoE and NAV); '' when it reads none for that name."""
    name = str(account or "")
    if name.startswith("__"):
        bridge = (getattr(source, "bridges", None) or {}).get(name.strip("_"))
        return str(getattr(bridge, "sheet", "") or "")
    frame = (getattr(source, "dfs", None) or {}).get(name)
    return str(frame.attrs.get("source_sheet_name") or name) if frame is not None else ""


def _series(record: Dict[str, Any]) -> Optional[Tuple[Any, ...]]:
    """Which run of figures a fact belongs to: an account's total, or one line of it."""
    if record.get("kind") != "fact":
        return None
    if record.get("role") == "total":
        return (record.get("account"), "total", "")
    return (record.get("account"), record.get("role"), record.get("line"))


def _series_of_change(evidence: Any, record: Dict[str, Any]) -> Optional[Tuple[Any, ...]]:
    """The run of figures a change runs along: the account's total for a movement Python offers (D#), the line both ends belong to for one
    `compute` made. None when it is no movement, or its ends are not two figures of one line."""
    if record.get("dkind") != "movement":
        return None
    if record.get("kind") == "derived":
        return (record.get("account"), "total", "")
    ends = []
    for cite in record.get("inputs") or []:
        account, ref = H.split_token(str(cite))
        try:
            ends.append(_series(evidence.resolve("", account, ref, need_seen=False)))
        except ToolError:
            return None
    return ends[0] if len(ends) == 2 and ends[0] is not None and ends[0] == ends[1] else None


def _words(record: Dict[str, Any]) -> bool:
    """Whether a handle printed words about a figure (its date, its name, the date a change is measured from) and not the figure."""
    return any(form in H.WORDS for form in record.get("forms", []))


def _line_of(evidence: Any, record: Dict[str, Any]) -> Optional[Tuple[Any, ...]]:
    """The line a figure belongs to: a fact's own, or the one a change runs along. None for a share, a sum, a pinned cell."""
    return _series(record) or _series_of_change(evidence, record)


def _name_of_line(session: Any, line: Optional[Tuple[Any, ...]]) -> str:
    """The name the databook gives a line: its label as the schedule writes it, without the asterisk some sheets put in front of it (a pointer to a footnote of
    the sheet, which the deck has not), and for an account's total the heading the deck prints."""
    if line is None or len(line) != 3:
        return ""
    account, role, label = line
    if role == "total":
        from .render import deck_names
        return str((deck_names(getattr(session, "session", session)).get(str(account)) or {}).get("heading") or "").strip()
    return str(label or "").strip().lstrip("*＊").strip()


def _total_of(contract: Any, period: Any) -> Optional[float]:
    check = next((c for c in getattr(contract, "checks", None) or [] if c.get("kind") == "detail_vs_total" and c.get("period") == period), None) or {}
    return check.get("right") or None


def _sum_that_is_the_total(evidence: Any, contract: Any, record: Dict[str, Any]) -> str:
    """The C ref of a sum of lines of this account and period, this one among them, that comes to the account's total; "" when the session has worked none out. A
    contract adds every line of the tab as one flat list, and a tab that gives its account twice (each bank, and each currency) adds up to a multiple of the total: which
    of its lines are one way of listing it, the writer knows from reading it.

    Failed attempt, 2026-12-23 to e49c431: Python lifted the mark by itself, for all lines when the flat sum was two or three times the total, and for any of the cited lines
    that came to the total in some combination. Of a dozen unrelated lines some combination often does, and a breakdown with one line entered twice too many comes to
    twice the total as well (the review of e49c431, F6). It is lifted now for a sum somebody meant, and that sum stays in the ledger for whoever reads the report."""
    total = _total_of(contract, record.get("period"))
    if not total:
        return ""
    for ref, made in evidence.computed.items():
        cites = made.get("inputs") or []
        if made.get("dkind") != "sum" or not made.get("valid") or made.get("stale") or record["cite"] not in cites or len(set(cites)) != len(cites) \
                or abs(float(made["value"]) - total) > max(1.0, 0.0005 * abs(total)):       # much narrower than the tie's own tolerance: this takes a mark away
            continue
        try:
            lines = [evidence.resolve("", *H.split_token(cite), need_seen=False) for cite in cites]
        except ToolError:
            continue
        if all((x.get("kind"), x.get("role"), x.get("account"), x.get("period")) == ("fact", "component", record["account"], record.get("period")) for x in lines):
            return ref
    return ""


def _about(evidence: Any, record: Dict[str, Any]) -> List[Tuple[Any, ...]]:
    """The lines a figure may stand next to the name of: its own; for a share or a ratio the line that is measured, for an annualised figure
    the line it restates, for a sum or a difference the lines that go into it. A pinned cell stands next to no line's name."""
    own = _line_of(evidence, record)
    if own is not None:
        return [own]
    if record.get("kind") != "computed":
        return []
    cites = list(record.get("inputs") or [])
    if record.get("dkind") in ("share", "ratio"):
        cites = cites[:1]
    out: List[Tuple[Any, ...]] = []
    for cite in cites:
        account, ref = H.split_token(str(cite))
        try:
            line = _line_of(evidence, evidence.resolve("", account, ref, need_seen=False))
        except ToolError:
            line = None
        if line is not None:
            out.append(line)
    return out


def _names_beside_figures(session: Any, evidence: Any, home: str, tokens: List[Dict[str, Any]]) -> Tuple[str, str, List[Tuple[str, str]]]:
    """One sentence's names and figures, in the order they stand. ("", "", ...) when every name stands next to a figure of its own line and every
    figure that has to be named is; otherwise the refusal's code and what to say. Third, the names printed with no figure of their own, each with
    the figure that came next, which is another line's.

    A name printed by a handle waits for the next figure, which has to be of that line (several names in a row are taken in order, so "A and
    B were x and y respectively" reads), or of the name right before it: a line can be named with no figure of its own. A figure with no name in front of it continues the line just named, or is named by the name that
    follows it. What has to be named: a line of a schedule, and the total of any account other than the section's own (the page's heading
    names that one). Python reads none of the words in between, so it cannot tell "mostly A, of which B was 5" from "A and B were 5": both
    are written, and the second is why the names passed by are told to the writer (the review of e49c431, F4)."""
    def needs(line: Optional[Tuple[Any, ...]]) -> bool:
        if line is None or not _name_of_line(session, line):
            return False
        return not (line[1] == "total" and line[0] == home)

    def called(line: Tuple[Any, ...]) -> str:
        return f"'{_name_of_line(session, line)}'" + (f" of {line[0]}" if line[0] != home else "")

    pending: List[Tuple[Tuple[Any, ...], Dict[str, Any]]] = []      # names printed, waiting for their figure
    waiting: List[Tuple[Tuple[Any, ...], Dict[str, Any]]] = []      # figures printed, waiting for their name
    passed: List[Tuple[Any, ...]] = []                              # names printed with no figure of their own
    told: List[Tuple[str, str]] = []                                # the same, said: the name, and the figure behind it
    current: Optional[Tuple[Any, ...]] = None
    for record in tokens:
        own = _line_of(evidence, record)
        if "name" in record.get("forms", []):
            if waiting:
                line, figure = waiting[0]
                if line != own:
                    return "NAME_NOT_BESIDE_ITS_FIGURE", (f"{figure['cite']} is {called(line)}, and the name printed after it is {called(own)} ({record['cite']}): "
                                                          f"a name stands next to a figure of its own line ({{{{{figure['cite']}|name}}}})"), told
                waiting.pop(0)
                current = own
            elif own is not None:
                pending.append((own, record))
            continue
        about = _about(evidence, record)
        if pending:
            taken = 0
            while pending and pending[0][0] in about:
                pending.pop(0)
                taken += 1
            if not taken and pending[-1][0] in about:
                # 2026-12-23: "revenue is all {{F4|name}}, of which {{F15|name}} was {{F15}}" was refused, because the first name had to be served first. The
                # sentence was right, no change to it but leaving the first name out could mend it, and a real model sent it some fifty times.
                told += [(f"{called(line)} ({name['cite']})", f"{record['cite']}, which is of {called(pending[-1][0])}") for line, name in pending[:-1]]
                passed, pending, taken = passed + [line for line, _name in pending[:-1]], [], 1
            if not taken:
                line, name = pending[0]
                what = f"{called(own)}" if own is not None and _name_of_line(session, own) else "not a figure of that line"
                return "NAME_NOT_BESIDE_ITS_FIGURE", (f"the sentence prints the name {called(line)} ({name['cite']}) and the next figure is {record['cite']}, which is {what}: "
                                                      "a name stands next to a figure of its own line. "
                                                      + (f"Write {{{{{record['cite']}|name}}}} right before {{{{{record['cite']}}}}}; a name you type yourself is not counted"
                                                         if own is not None and _name_of_line(session, own) else "Give each figure its own name next to it")), told
            current = own if own is not None else (about[0] if len(about) == 1 else None)
        elif own is not None and own == current:
            continue
        elif own is None:
            current = about[0] if len(about) == 1 else None
        else:
            current = own
            if own in passed:                                        # "A and B were {{B}} and {{A}}": the names in one order, the figures in the other
                return "NAME_NOT_BESIDE_ITS_FIGURE", (f"{record['cite']} is {called(own)}, a name the sentence printed before a figure of another line: names and figures stand in the "
                                                      f"same order, or each name right before its figure ({{{{{record['cite']}|name}}}} {{{{{record['cite']}}}}})"), told
            if needs(own):
                waiting.append((own, record))
    if waiting:
        line, figure = waiting[0]
        return "NAME_NOT_PRINTED", (f"{figure['cite']} is {called(line)}: print that name next to it with its handle ({{{{{figure['cite']}|name}}}} before or after "
                                    f"the figure, as in \"{{{{{figure['cite']}|name}}}} of {{{{{figure['cite']}}}}}\"). Python does not read a name you type, so the name "
                                    "on the page has to be the databook's; a sentence that goes on about the same line names it again"), told
    return "", "", told


def check_paragraph(session: Any, section: Section, text: str, *, reason: Optional[Dict[str, Any]] = None, role: str = BODY) -> Checked:
    """A paragraph as the agent wrote it, held to the evidence. `Checked.ok` False means it may not enter the report as it stands."""
    from ..ai import figures
    evidence, source = session.evidence, session.source
    chinese = evidence.chinese
    out = Checked()
    text = str(text or "").strip()
    if not text:
        out.refuse("EMPTY", "the paragraph is empty")
        return out
    home = "" if section.kind == SUMMARY else section.key
    admitted = set(getattr(getattr(source, "selection", None), "admitted_keys", None) or [])
    # -- the cites ---------------------------------------------------------------------------------------------------------
    pieces: List[Tuple[int, int, str, Optional[Dict[str, Any]]]] = []
    records: List[Dict[str, Any]] = []
    for handle in H.parse(text):
        if handle.problem:
            out.refuse("BAD_HANDLE", f"{handle.raw}: {handle.problem}")
            continue
        try:
            record = evidence.resolve(home, handle.account, handle.ref, raw=handle.raw)
        except ToolError as exc:
            out.refuse(exc.code, exc.message)
            continue
        if record["kind"] == "fact" and "period" not in handle.forms and "name" not in handle.forms:
            contract = (source.contracts or {}).get(record["account"])
            status = _contract_checks(contract, record.get("period"))
            if record.get("role") == "total" and status.get("total_vs_financials") == "mismatch" and record.get("basis") != "financials":
                out.refuse("NOT_THE_FINANCIALS_FIGURE", f"{record['cite']} is the tab's total for {record.get('period')}, and the Financials says otherwise: state the "
                                                        "Financials figure of that period (the evidence lists it); the difference can be described with a computed figure")
                continue
        if "name" in handle.forms:
            record = dict(record, name=_name_of_line(session, _line_of(evidence, record)), raw=handle.raw)
        if "base" in handle.forms and record.get("dkind") == "movement" and len(record.get("periods") or []) == 2:
            contract = (source.contracts or {}).get(record.get("account") or record.get("home") or home)
            record = dict(record, base_label=evidence.label(contract, record["periods"][0]), raw=handle.raw)
        try:
            printed = H.render_one(record, handle.forms, chinese)
        except H.RenderError as exc:
            out.refuse(exc.code, exc.message)
            continue
        record = dict(record, forms=list(handle.forms), printed=printed)
        records.append(record)
        pieces.append((handle.start, handle.end, printed, record))
    if not out.ok:
        return out
    # -- the text the deck prints, and where each printed figure sits in it ------------------------------------------------------
    on_1223 = H.compose(text, pieces, chinese, as_on_1223=True)[0]
    out.rendered, masked_text, placed, plain = H.compose(text, pieces, chinese)
    out.earlier = (plain, on_1223)
    if "{{" in out.rendered or "}}" in out.rendered:
        out.refuse("BAD_HANDLE", "the paragraph still holds '{{' or '}}' after its handles were printed: a handle is written {{F3}} or {{F3|form}}")
        return out
    # -- the reason, when the paragraph gives one ----------------------------------------------------------------------------------
    reason = dict(reason or {})
    status = str(reason.get("status") or "").strip().lower()
    sources: List[Dict[str, Any]] = []
    if status not in ("", "none", "databook", "inference"):
        out.refuse("BAD_REASON", "reason.status is databook (the databook's own text says so, and you cite that text) or inference (your own reading of the figures)")
    for token in reason.get("sources") or []:
        account, ref = H.split_token(str(token))
        try:
            sources.append(evidence.resolve(home, account, ref, raw=str(token)))
        except ToolError as exc:
            out.refuse(exc.code, f"reason source {token}: {exc.message}")
    if status == "databook":
        texts = [s for s in sources if s.get("measure") == "text"]
        numeric = [s for s in sources if s.get("measure") != "text"]
        if numeric:
            out.refuse("NOT_A_REASON_SOURCE", f"{', '.join(s['cite'] for s in numeric)} hold figures, and a figure does not say why: a cause the databook gives is cited to "
                                              "the databook's words (a note, a remark, a text you pinned). If the cause is your own reading of the figures, say status: inference")
        elif not texts:
            out.refuse("REASON_WITHOUT_SOURCE", "status databook needs the text of the databook that says so in reason.sources (a note N#, or a text pinned with pin_evidence)")
    if role == ITEM and status not in ("databook", "inference"):
        out.refuse("REASON_STATUS_REQUIRED", "the reason of a bridge item says where it comes from: reason.status databook (with the text cited) or inference")
    if not out.ok:
        return out
    if status == "inference":
        out.mark("REASON_INFERRED", "info", "the cause given here is the agent's inference from the figures, not a statement of the databook", out.rendered, BLUE)
    # -- marks on what was cited -----------------------------------------------------------------------------------------------------
    spans = sentence_spans(out.rendered)

    def sentence_of(position: int) -> Tuple[int, int]:
        return next(((a, b) for a, b in spans if a <= position < b), (0, len(out.rendered)))

    def clause_at(position: int) -> str:
        a, b = sentence_of(position)
        return out.rendered[a:b].strip()

    for a, _b, record in placed:
        if _words(record):
            continue                                                         # a name or a date is not a figure: its figure, next to it, carries the marks
        if record.get("direction_open"):
            up = "up" in record["forms"]
            out.mark("DIRECTION_NOT_PRINTED", "review", f"{record['cite']} is {'an increase' if up else 'a decrease'} from {' to '.join(record['periods'])}. Its clause can be read as measuring either "
                                                        f"date against the other, so Python printed the amount and no direction: write the word yourself right before the handle "
                                                        f"({'增加' if up else '减少'}{record['raw']} for the later against the earlier, {'低' if up else '高'}{record['raw']} for the earlier against the later)", clause_at(a))
        if record["kind"] == "fact":
            contract = (source.contracts or {}).get(record["account"])
            perm = ((getattr(contract, "permissions", None) or {}).get(record.get("period")) or {})
            if record.get("role") == "component" and perm and not perm.get("explain_with_detail", True):
                by = _sum_that_is_the_total(evidence, contract, record)
                if by:
                    out.mark("DETAIL_TIED_BY_A_SUM", "info", f"the breakdown of {record['account']} at {record.get('period')} as a whole does not add up to its total; {record['cite']} is "
                                                             f"one of the lines that {by} ({evidence.computed[by]['formula']}) adds up to it", clause_at(a), "")
                else:
                    out.mark("DETAIL_NOT_TIED", "review", f"the breakdown of {record['account']} at {record.get('period')} does not add up to its total: {record['cite']} is a line of it. "
                                                          "If the tab lists the account more than once, or with lines that are part of others, compute the sum of the lines that make up "
                                                          "the total, this one among them: when it comes to the total, this mark goes", clause_at(a))
            if admitted and record["account"] not in admitted and not str(record["account"]).startswith("__"):
                out.mark("ACCOUNT_NOT_TIED", "review", f"{record['account']} has no Financials line it ties to: {record['cite']} is the tab's own figure", clause_at(a))
        elif record["kind"] == "pin":
            told = True                                                       # whether a person is already sent to this figure
            if record.get("tie") and record["tie"].get("status") == "mismatch":
                out.mark("PIN_DOES_NOT_TIE", "review", f"{record['cite']} ({record['where']}) was pinned against {record['tie']['to']} and does not tie to it "
                                                       f"(difference {record['tie']['difference_yuan']:,.0f} yuan)", clause_at(a))
            elif record.get("unconfirmed"):
                out.mark("FIGURE_AS_READ", "review", f"{record['cite']} is a figure the agent read from {record['where']}: its unit or period is as the agent read it, "
                                                     "not confirmed by a header or a tie", clause_at(a))
            else:
                told = False
            for note in record.get("notes") or []:
                out.mark("PIN_UNIT_NOTE", "review", f"{record['cite']}: {note}", clause_at(a))
            mapped = sheet_of(source, record.get("home") if section.kind == SUMMARY else section.key)   # a summary's figures come from the accounts' sheets
            # a line of the statement itself, called what the statement calls it, is the item the sentence says it is (evidence._line_of_no_account)
            is_the_line = bool(record.get("statement_line")) and str(record["statement_line"]).casefold() in clause_at(a).casefold()
            if not told and not is_the_line and record.get("measure") != "text" and str(record.get("sheet")) != mapped:
                # 2026-12-22: a cell on a sheet nobody mapped ("Office electricity", -1,260), pinned against the provision it happened to equal, was
                # written as "the impairment charge recorded in the general ledger" with no mark: the tie had confirmed its unit and its period,
                # and nothing asks what the cell is. An equal amount of the same period is not the same item. Python reads the amount; what a
                # cell of a sheet it mapped to no account is, is the agent's reading, and a person is told so.
                row = evidence.row_reads(record)
                out.mark("FROM_ANOTHER_SHEET", "review", f"{record['cite']} is read from {record['where']}, which is not the sheet this section's figures come from: "
                                                         "Python read the amount; that it is the item the sentence says it is, is the agent's reading"
                                                         + (f" ({row})" if row else ""), clause_at(a))
    # -- what the model typed itself, and the dates a handle prints: periods, amounts, percentages, other numbers ----------------------
    cited = records + sources
    pool = " \n ".join(str(x) for r in cited for x in (r.get("text"), r.get("line"), r.get("label"), " ".join(r.get("rows_summed") or [])) if x)
    pool_periods = [_period_key(m) for m in figures.period_mentions(pool)] + [key for _s, _e, key in short_period_forms(pool)]
    pool_amounts = [a["value"] for a in figures.text_amounts(pool)]
    pool_numbers = {m.group(0).replace(",", "").rstrip("0").rstrip(".") if "." in m.group(0) else m.group(0).replace(",", "") for m in _NUMBER.finditer(pool)}
    account_periods: List[str] = []
    if home:
        account_periods = list(getattr((source.contracts or {}).get(home), "periods", None) or [])
    else:
        account_periods = sorted({p for c in (source.contracts or {}).values() for p in (getattr(c, "periods", None) or [])})
    cited_periods = [p for r in cited for p in (r.get("periods") or [])]
    amounts, percents = figures.text_amounts(masked_text), figures.text_percents(masked_text)
    taken: List[Tuple[int, int]] = [(x["start"], x["end"]) for x in amounts + percents]

    def figures_in(a: int, b: int) -> List[Tuple[int, Dict[str, Any]]]:
        """The figures a sentence prints, with where each stands (a handle that prints a date or a name is not one)."""
        return [(x, r) for x, _y, r in placed if a <= x < b and not _words(r)]

    # Every date of the paragraph, however it got there: typed in a form Python reads (the report's own forms, and the short forms of a
    # databook's headers: FY23, 9M24), a year written bare, or printed by a {{REF|period}} handle. A date is a claim about the figures of its
    # sentence whoever printed it: "{{F11}} as at {{F1|period}}" stated the latest balance under the date of the first one, and a bare year
    # ("2023 receivables were {{F11}}") was let through as "a year of the account's own periods".
    dates: List[Dict[str, Any]] = []
    for mention in figures.period_mentions(masked_text):
        dates.append({"start": mention["start"], "end": mention["end"], "key": _period_key(mention), "text": mention["text"], "typed": True})
    for at, upto, key in short_period_forms(masked_text):
        if not any(d["start"] < upto and at < d["end"] for d in dates):
            dates.append({"start": at, "end": upto, "key": key, "text": masked_text[at:upto], "typed": True})
    for m in _NUMBER.finditer(masked_text):
        if re.fullmatch(r"(19|20)\d{2}", m.group(0)) and m.group(0) not in pool_numbers and not any(a < m.end() and m.start() < b for a, b in taken) \
                and not any(d["start"] < m.end() and m.start() < d["end"] for d in dates):
            dates.append({"start": m.start(), "end": m.end(), "key": (int(m.group(0)),), "text": m.group(0), "typed": True, "bare": True})
    taken += [(d["start"], d["end"]) for d in dates]
    dates = [d for d in dates if d["key"] not in pool_periods]              # a date quoted from the text the paragraph cites is that text's
    for x, y, r in placed:
        stated = r.get("period") if "period" in r.get("forms", []) else (r.get("periods") or [None])[0] if "base" in r.get("forms", []) else None
        if stated:
            try:
                key = tuple(int(v) for v in str(stated)[:10].split("-"))
            except ValueError:
                continue
            dates.append({"start": x, "end": y, "key": key, "text": r["printed"], "typed": False})
    for a, b in spans:
        named = sorted((d for d in dates if a <= d["start"] < b), key=lambda d: d["start"])
        if not named:
            continue
        clause = out.rendered[a:b].strip()
        here = figures_in(a, b)
        if not here:                                                         # a sentence with no figure: a date of the account's own is prose
            for d in named:
                if d["typed"] and not _period_matches(d["key"], account_periods + cited_periods):
                    if d.get("bare"):
                        out.mark("UNTRACED_NUMBER", "review", f"{d['text']} is typed in the paragraph and nothing it cites holds it", clause)
                    else:
                        out.mark("UNTRACED_DATE", "review", f"{d['text']} is a date nothing cited holds", clause)
            continue
        here_periods = [p for _x, r in here for p in (r.get("periods") or [])]
        wrong = [d for d in named if not _period_matches(d["key"], here_periods)]
        for d in wrong:
            out.refuse("PERIOD_MISMATCH", f"the sentence \"{clause[:120]}\" names {d['text']} beside figures of "
                                          f"{', '.join(sorted(set(here_periods))) or 'no period'}. {_each_with_its_date(evidence, here, named)}. If {d['text']} is when "
                                          "something happened (a payment, a signing), say that in a sentence of its own with no figure in it; if it is the date of a figure, cite the "
                                          "figure of that date and print its period with its own handle ({{REF|period}})"
                                          + ("; a number that is not a year is written with its separator (2,024)" if d.get("bare") else ""))
        if wrong:
            continue
        singles = [(x, r["periods"][0]) for x, r in here if len(r.get("periods") or []) == 1]
        if len({period for _x, period in singles}) > 1:
            problem = _dates_beside_figures(singles, named, [p for _x, r in here if len(r.get("periods") or []) != 1 for p in (r.get("periods") or [])])
            if problem:
                out.refuse("DATE_NOT_BESIDE_ITS_FIGURE", f"the sentence \"{clause[:120]}\" prints figures of {len({p for _x, p in singles})} dates "
                                                         f"({', '.join(sorted({p for _x, p in singles}))}) and {problem}. "
                                                         f"{_each_with_its_date(evidence, here, named)}. Python does not read the words between "
                                                         "them: write each figure with its own date next to it ({{REF}} as at {{REF|period}}) for every figure "
                                                         "of the sentence, or leave the dates out, or give each date its own sentence")
    # A change is stated between the figures it runs between. "{{F11}} ..., {{D1}} from {{F6}}" set the change of the year before (D1) between
    # the two latest balances: each handle printed a true figure and the sentence was arithmetic that does not hold.
    # ... and with what it is a change from. "{{F11}} as at {{F11|period}}, {{D2|up}} higher than at 30 September 2024" named the balance's own
    # date as the starting point: the date is one of the change's two, so nothing was amiss to Python, and the words said the opposite of the
    # figures. A sentence that prints a change now shows its starting point: the date ({{D2|base}}) or the figure of that date.
    for a, b in spans:
        here_records = [r for _x, r in figures_in(a, b)]
        here_dates = [d for d in dates if a <= d["start"] < b]
        for change in here_records:
            if change.get("dkind") == "movement" and len(change.get("periods") or []) == 2:
                start = change["periods"][0]
                if not any(_period_matches(d["key"], [start]) for d in here_dates) and not any(r.get("periods") == [start] for r in here_records):
                    out.refuse("CHANGE_WITHOUT_ITS_BASE", f"{change['cite']} is the change from {start} to {change['periods'][1]}, and the sentence \"{out.rendered[a:b].strip()[:120]}\" "
                                                          f"shows neither that starting date nor a figure of it: say what it is a change from, with "
                                                          f"{{{{{change['cite']}|base}}}} (it prints the date) or with the figure of that date")
            series = _series_of_change(evidence, change)
            if series is None:
                continue
            for r in here_records:
                if _series(r) == series and r.get("period") not in (change.get("periods") or []):
                    # 2026-12-23: a real model split such a sentence with a comma, three times over: it was told of "the sentence", and not which nor where one ends
                    out.refuse("NOT_ITS_ENDS", f"{change['cite']} is the change from {' to '.join(change.get('periods') or [])}, and the sentence "
                                               f"\"{out.rendered[a:b].strip()[:160]}\" sets it beside {r['cite']} ({r.get('period')}), a figure of the same line at "
                                               "another date. Put a full stop between the two (a comma does not end a sentence), or state the change between the "
                                               "figures the sentence compares (compute, kind movement, gives it a ref)")
    # Lines named beside their account that come to more than the account. A gross balance beside one of its own tenants, or beside the net total with the provision not named, reads
    # as what the total is made of (the hand-over of 671045f, F01: 302 of 553 paragraphs of the stand-in). "Of which" makes the same two lines right, and Python does not read
    # words: it adds, and tells the writer and whoever reads the lineage. No colour, and no refusal. Only of an account whose total the paragraph prints: "receivables of 4.7 million
    # are listed by tenant" sets its line beside nothing.
    totals = {(r.get("account"), r.get("period")) for _x, r in figures_in(0, len(out.rendered)) if r.get("role") == "total"}
    for a, b in spans:
        beside: Dict[Tuple[str, str], Dict[str, Dict[str, Any]]] = {}
        for _x, r in figures_in(a, b):
            if r.get("kind") == "fact" and r.get("role") == "component" and r.get("value") is not None and r.get("period"):
                beside.setdefault((r["account"], r["period"]), {})[r["cite"]] = r
        for (account, period), lines in beside.items():
            if (account, period) not in totals:
                continue
            contract = (source.contracts or {}).get(account)
            total, named = contract.total(period, "authority_adjusted"), sum(float(r["value"]) for r in lines.values())
            if total is None or abs(named) <= abs(total) + max(2.0, 0.005 * abs(total)):
                continue
            against = sorted((f for f in contract.facts if f.get("role") == "component" and f.get("period") == period and float(f.get("value") or 0) * named < 0), key=lambda f: -abs(float(f["value"])))
            other_way = ", ".join(f"{f['line']} ({account}:{f['ref']}) {float(f['value']):,.0f}" for f in against[:3])
            out.mark("MORE_THAN_THE_TOTAL", "info", f"this sentence names {len(lines)} line{'s' if len(lines) > 1 else ''} of {account} ({', '.join(lines)}) that come{'' if len(lines) > 1 else 's'} to "
                                                    f"{named:,.0f} yuan, and the account's total at {period} is {total:,.0f}. " + (f"Going the other way: {other_way}. " if other_way else "")
                                                    + "If one of them is part of another, or a deduction stands between them and the total, say so", out.rendered[a:b].strip(), "")
    # A figure is called by the name the databook gives it, printed by Python next to it. 2026-12-22: "Provision for bad and doubtful debts of
    # {{F15}}" printed the gross receivables under the provision's name, and "甲 70 万、乙 30 万" swapped passed every round of review, because
    # the name was words and Python does not read words. A name is now a handle ({{F15|name}}); what is checked is where it stands.
    for a, b in spans:
        tokens = [r for x, _y, r in sorted(placed, key=lambda item: item[0]) if a <= x < b and not ({"period", "base"} & set(r.get("forms", [])))]
        code, problem, passed_by = _names_beside_figures(session, evidence, home, tokens)
        if code:
            out.refuse(code, f"in \"{out.rendered[a:b].strip()[:120]}\": {problem}")
        for name, figure in passed_by:
            out.mark("NAME_WITHOUT_ITS_FIGURE", "info", f"{name} is printed with no figure of its own, and the figure behind it is {figure}. A reader must not take that figure for both: if the "
                                                        "sentence says something of the amount of the first, print its own figure next to it", out.rendered[a:b].strip(), "")
    # A typed amount or percentage restates a figure its own sentence prints, or quotes the text the paragraph cites. One the paragraph cites
    # somewhere else is not enough: "{{F11}} as at {{F11|period}}. It was CNY3.46 million as at 31 December 2022." typed the latest balance
    # under the date of another.
    for amount in amounts:
        a, b = sentence_of(amount["start"])
        near = [(r, float(r["value"])) for _x, r in figures_in(a, b) if r.get("value") is not None and r.get("measure") == "money"]
        value, tolerance = abs(float(amount["value"])), float(amount.get("tolerance") or 0.5)
        hit = next((r for r, v in near if abs(abs(v) - value) <= max(tolerance, H.printed_precision(v, chinese))), None)
        if hit is None and not any(abs(abs(v) - value) <= max(tolerance, 0.5) for v in pool_amounts):
            far = next((r for r in cited if r.get("value") is not None and r.get("measure") == "money"
                        and abs(abs(float(r["value"])) - value) <= max(tolerance, H.printed_precision(float(r["value"]), chinese))), None)
            if far is not None:
                out.refuse("UNTRACED_FIGURE", f"{amount['written']} is typed in a sentence that prints no figure of that amount ({far['cite']} holds it, and is "
                                              f"cited elsewhere in the paragraph): print it where it is stated, with its handle ({{{{{far['cite']}}}}})")
            else:
                out.refuse("UNTRACED_FIGURE", f"{amount['written']} is typed in the paragraph and nothing it cites holds that amount: print a figure with its handle, "
                                              "or cite the databook text that states it")
        elif hit is not None and (float(hit["value"]) < 0) != (amount.get("sign") == "-") and abs(float(hit["value"])) > 0:
            out.mark("TYPED_SIGN", "review", f"{amount['written']} is typed {'without' if hit['value'] < 0 else 'with'} a minus and {hit['cite']} is "
                                             f"{'below' if hit['value'] < 0 else 'above'} zero: a handle prints the sign itself", clause_at(amount["start"]))
    pool_pcts = [abs(p["value"]) for p in figures.text_percents(pool)]
    for pct in percents:
        a, b = sentence_of(pct["start"])
        near_pcts = [abs(float(r["pct"])) * 100 for _x, r in figures_in(a, b) if r.get("pct") is not None]
        value, tolerance = abs(float(pct["value"])), max(float(pct.get("tolerance") or 0.05), 0.05)
        if not any(abs(v - value) <= tolerance for v in near_pcts + pool_pcts):
            out.refuse("UNTRACED_FIGURE", f"{pct['written']} is typed in the paragraph and nothing its sentence prints holds that percentage: compute it (compute "
                                          "gives a ref to print) or cite the databook text that states it")
    for m in _NUMBER.finditer(masked_text):
        if any(a < m.end() and m.start() < b for a, b in taken):
            continue
        token = m.group(0).replace(",", "")
        token = token.rstrip("0").rstrip(".") if "." in token else token
        if not token or ("." not in token and len(token) <= 2):
            continue                                                         # a small count ("3 tenants", "90 days"): prose, not a measured figure
        if token in pool_numbers:
            continue
        out.mark("UNTRACED_NUMBER", "review", f"{m.group(0)} is typed in the paragraph and nothing it cites holds it", clause_at(m.start()))
    if not out.ok:
        return out
    seen_cites = set()
    for record, how in [(r, "handle") for r in records] + [(s, "source") for s in sources]:
        if (record["cite"], how) not in seen_cites:
            seen_cites.add((record["cite"], how))
            out.cites.append(_cite_entry(record, how))
    return out


def recheck_paragraph(session: Any, section: Section, paragraph: Paragraph) -> List[Dict[str, Any]]:
    """The marks a stored paragraph earns now: it is checked again from its own text, and each cite compared with what it held when the
    paragraph was written. A paragraph that would be refused today is red (the source changed under it)."""
    if paragraph.by == "person":
        return check_person_text(session, section, paragraph.rendered)
    now = check_paragraph(_Unseen(session), section, paragraph.text, reason=paragraph.reason, role=paragraph.role)
    if not now.ok:
        first = now.refusals[0]
        return [{"code": "SOURCE_CHANGED" if first["code"] in ("STALE_REF", "NO_SUCH_REF") else first["code"], "severity": "blocked",
                 "message": f"the paragraph no longer holds against the workbook as it reads now: {first['message']}", "clause": paragraph.rendered, "colour": RED}]
    was = {c["cite"]: c["identity"] for c in paragraph.cites}
    changed = [c["cite"] for c in now.cites if c["cite"] in was and was[c["cite"]] != c["identity"]]
    if not changed and re.sub(r"[*＊]", "", paragraph.rendered) in (now.rendered, *now.earlier) and now.rendered != paragraph.rendered:
        # the evidence is what it was and only the printing changed (2026-12-23: names without the asterisk of the sheet, then handles.compose): the paragraph is
        # printed as it would be today. What a person accepted was the sentence they read. Until e49c431 their acceptance was moved to the new one, which nobody
        # had read, and nothing said so (the review of e49c431, F3): it ends here, and the delivery says why the mark is open again (check_report)
        for entry in getattr(section, "accepted", None) or []:
            if entry.get("paragraph") == paragraph.id and entry.get("text") == paragraph.rendered:
                entry["printed_anew"] = now.rendered
        session.log("printed_anew", section=section.key, paragraph=paragraph.id, was=paragraph.rendered, now=now.rendered)
        paragraph.rendered = now.rendered
    if changed or now.rendered != paragraph.rendered:
        return [{"code": "SOURCE_CHANGED", "severity": "blocked", "message": "the figures behind the paragraph changed since it was written"
                 + (f" ({', '.join(changed)})" if changed else "") + ": it must be written again from the evidence as it is now",
                 "clause": paragraph.rendered, "colour": RED}]
    return now.marks


def check_person_text(session: Any, section: Section, text: str) -> List[Dict[str, Any]]:
    """The marks of a paragraph a person typed. It is theirs and is kept as typed; Python still reads its amounts and percentages against the
    evidence of the section (every figure of the account, or of the statement's accounts for a summary) and marks, for the reviewer, each one
    that nothing there holds, and one typed below zero that is held above it only. Nothing is refused and nothing is rewritten.

    An amount the evidence holds may still be the figure of another date, another line or another account than the sentence says (the hand-over of 671045f,
    H03 to H05): Python does not read the sentence, so it says which figures hold the amount and the reviewer sets them beside it."""
    from ..ai import figures
    source, evidence = session.source, session.evidence
    contracts = source.contracts or {}
    if section.kind == SUMMARY:
        keys = [k for k, s in session.report.sections.items() if s.statement == section.statement and k in contracts]
    else:
        keys = [section.key] if section.key in contracts else []
    values: List[Tuple[float, str]] = []                                     # (the figure, what it is)
    pcts: List[Tuple[float, str]] = []
    for key in keys:
        contract = evidence.contract(key)
        for f in contract.facts:
            if f.get("value") is not None:
                values.append((float(f["value"]), " ".join(x for x in (key, str(f.get("line") or ""), evidence.label(contract, f.get("period"))) if x)))
        for d in contract.derived:
            what = " ".join(x for x in (key, str(d.get("line") or ""), str(d.get("kind") or "").replace("_", " "),
                                        " to ".join(evidence.label(contract, p) for p in d.get("periods") or [])) if x)
            if d.get("value") is not None:
                values.append((float(d["value"]), what))
            if d.get("pct") is not None:
                pcts.append((float(d["pct"]) * 100, what))
    for record in list(evidence.computed.values()) + list(evidence.pins.values()):
        what = f"{record.get('cite') or record.get('ref')} {record.get('period_label') or ''}".strip()
        if record.get("value") is not None and record.get("measure", "money") == "money":
            values.append((float(record["value"]), what))
        if record.get("pct") is not None:
            pcts.append((float(record["pct"]) * 100, what))
    typed = {"code": "TYPED_BY_PERSON", "severity": "info", "message": "typed by a person and kept as typed", "clause": text, "colour": ""}
    marks, held = [typed], []
    spans = sentence_spans(text)

    def clause_at(position: int) -> str:
        a, b = next(((a, b) for a, b in spans if a <= position < b), (0, len(text)))
        return text[a:b].strip()

    for amount in figures.text_amounts(text):
        value, tolerance = abs(float(amount["value"])), float(amount.get("tolerance") or 0.5)
        hits = [(v, what) for v, what in values if abs(abs(v) - value) <= max(tolerance, H.printed_precision(abs(v), evidence.chinese))]
        held.append((amount["written"], hits))
        if hits and value and amount.get("sign") == "-" and not any(v < 0 for v, _what in hits):
            marks.append({"code": "TYPED_SIGN", "severity": "review", "colour": ORANGE, "clause": clause_at(amount["start"]),
                          "message": f"{amount['written']} was typed with a minus by a person, and the evidence holds it above zero ({hits[0][1]})"})
        if not hits:
            marks.append({"code": "UNTRACED_FIGURE", "severity": "review", "colour": ORANGE, "clause": clause_at(amount["start"]),
                          "message": f"{amount['written']} was typed by a person and no figure of the section's evidence holds that amount"})
    for pct in figures.text_percents(text):
        value, tolerance = abs(float(pct["value"])), max(float(pct.get("tolerance") or 0.05), 0.05)
        hits = [(v, what) for v, what in pcts if abs(abs(v) - value) <= tolerance]
        held.append((pct["written"], hits))
        if not hits:
            marks.append({"code": "UNTRACED_FIGURE", "severity": "review", "colour": ORANGE, "clause": clause_at(pct["start"]),
                          "message": f"{pct['written']} was typed by a person and no figure of the section's evidence holds that percentage"})
    said = []
    for written, hits in held:
        names = list(dict.fromkeys(what for _v, what in hits))
        if names:
            said.append(f"{written} is " + " or ".join(names[:3]) + (f" or {len(names) - 3} more" if len(names) > 3 else ""))
    if said:
        typed["message"] += ". In the evidence, " + "; ".join(dict.fromkeys(said)) + ". Python does not read which of them the sentence means"
    return marks


class _Unseen:
    """The session with an evidence ledger that does not ask whether a ref was shown: a recheck compares identities itself."""

    def __init__(self, session: Any):
        self.session = session                                               # the names the deck prints are worked out once, on the session itself
        self.source = session.source
        self.evidence = _UnseenEvidence(session.evidence)


class _UnseenEvidence:
    def __init__(self, evidence: Any):
        self._e = evidence
        self.chinese = evidence.chinese
        self.computed = evidence.computed

    def resolve(self, home: str, account: str, ref: str, *, raw: str = "", need_seen: bool = True) -> Dict[str, Any]:
        return self._e.resolve(home, account, ref, raw=raw, need_seen=False)

    def row_reads(self, record: Dict[str, Any]) -> str:
        return self._e.row_reads(record)

    def label(self, contract: Any, period: Optional[str]) -> str:
        return self._e.label(contract, period)


# -- the report as a whole ---------------------------------------------------------------------------------------------------

def accepted_by_person(section: Section, paragraph: Paragraph, mark: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """The person's acceptance that covers this mark, if there is one: same paragraph, same printed text, same code. A blocked mark cannot be
    accepted, and an acceptance does not follow a paragraph that was written again."""
    if mark.get("severity") != "review":
        return None
    for entry in getattr(section, "accepted", None) or []:
        if entry.get("paragraph") == paragraph.id and entry.get("code") == mark.get("code") and entry.get("text") == paragraph.rendered:
            return entry
    return None


def near_their_remarks(session: Any, section: Section) -> List[Tuple[Paragraph, str]]:
    """Each item paragraph of a QoE or NAV page that closes in nearly the words of the databook's remark, which the page prints before it, with those words. One that is the
    remark itself is not printed, and is not here."""
    from ..pptx.bridge_slides import is_the_remark, near_the_remark, remarks_of
    bridge = (getattr(session.source, "bridges", None) or {}).get(section.statement) if section.kind == BRIDGE else None
    remarks = remarks_of(bridge) if bridge is not None else {}
    found = [(p, near_the_remark(p.rendered, remarks[p.item])) for p in section.paragraphs if p.item in remarks and p.by == "agent" and not is_the_remark(p.rendered, remarks[p.item])]
    return [(p, words) for p, words in found if words]


def close_to_the_remark(item: str, words: str) -> str:
    return (f"the page prints the databook's remark on '{item}' and then \"{words[:160]}\", which is nearly in its words. If it says the same, write only what the remark does not say; "
            "if it says something else, make the difference plain")


def check_report(session: Any) -> Dict[str, Any]:
    """Everything a person should know before the deck goes out, and what the agent could still do about it. Changes nothing but the marks
    of the paragraphs (each is rechecked)."""
    evidence, report = session.evidence, session.report
    stale = evidence.recheck()
    findings: List[Dict[str, Any]] = []

    def add(code: str, severity: str, message: str, section: str = "", fixable: bool = False, sections: Optional[List[str]] = None) -> None:
        findings.append({"code": code, "severity": severity, "section": section, "message": message, "fixable": fixable}
                        | ({"sections": list(sections)} if sections else {}))

    for key, section in report.sections.items():
        for paragraph in section.paragraphs:
            paragraph.marks = recheck_paragraph(session, section, paragraph)
            for mark in paragraph.marks:
                accepted = accepted_by_person(section, paragraph, mark)
                if accepted:
                    # a person read the marked sentence and accepted it as it stands: the mark stays on the paragraph and in the lineage, and the delivery
                    # lists it as accepted, with who and when. Only a person's own action reaches here (product.accept_mark); no tool of the agent does.
                    mark["accepted"] = accepted
                    add("ACCEPTED_BY_PERSON", "info", f"{paragraph.id}: {mark['code']} accepted by {accepted.get('by') or 'a person'} ({accepted.get('at')})"
                        + (f": {accepted['note']}" if accepted.get("note") else "") + f" -- {mark['message']}", key)
                    continue
                add(mark["code"], mark["severity"], f"{paragraph.id}: {mark['message']}", key, fixable=mark["severity"] == "blocked")
                was = next((a for a in getattr(section, "accepted", None) or [] if a.get("printed_anew") == paragraph.rendered
                            and (a.get("paragraph"), a.get("code")) == (paragraph.id, mark["code"])), None)
                if was:
                    add("ACCEPTED_BEFORE_IT_WAS_PRINTED_ANEW", "info", f"{paragraph.id}: {mark['code']} was accepted by {was.get('by') or 'a person'} ({was.get('at')}) for the sentence as it was printed "
                                                                       "then. This version prints it with other words, so the mark is open again", key)
        if not section.dealt_with():
            what = {SUMMARY: "the summary of the page is not written", BRIDGE: "the page has its table and no commentary"}.get(section.kind, "no commentary and no decision to leave it without")
            add("SECTION_NOT_DEALT_WITH", "review", what, key, fixable=True)
        elif section.skipped and not section.paragraphs:
            add("SECTION_LEFT_BY_AGENT", "info", f"left without commentary by the agent: {section.skipped}", key)
        if section.kind == BRIDGE and section.paragraphs and not any(p.role == BAND for p in section.paragraphs):
            add("BRIDGE_BAND_NOT_WRITTEN", "review", "the page has no band (the sentences beside the table)", key, fixable=True)
        for paragraph, words in near_their_remarks(session, section):
            add("CLOSE_TO_THE_REMARK", "review", f"{paragraph.id}: {close_to_the_remark(paragraph.item, words)}", key, fixable=True)
        for item in section.open_items:
            add("OPEN_ITEM", "review", item, key)
        for remark in section.remarks:
            if remark.get("flag"):
                add("PERSON_FLAG", "review", f"a person flagged this section: {str(remark.get('text') or '')[:200]}", key)
    if stale:
        add("EVIDENCE_STALE", "info", f"{len(stale)} computed or pinned figure(s) no longer hold and cannot be cited until made again: {', '.join(stale[:12])}")
    layout = report.layout or {}
    if layout and layout.get("revision") == report.revision:
        for problem in layout.get("problems") or []:
            add(problem.get("code", "LAYOUT"), problem.get("severity", "review"), problem.get("message", ""), problem.get("section", ""), fixable=True,
                sections=problem.get("sections"))
    elif any(s.paragraphs for s in report.sections.values()):
        add("LAYOUT_NOT_PREVIEWED", "info", "the report changed since its last layout preview (or has had none): the export measures it again")
    order = {"blocked": 0, "review": 1, "info": 2}
    findings.sort(key=lambda f: order.get(f["severity"], 3))
    worst = "blocked" if any(f["severity"] == "blocked" for f in findings) else "review_required" if any(f["severity"] == "review" for f in findings) else "ready"
    return {"status": worst, "findings": findings,
            "counts": {s: sum(1 for f in findings if f["severity"] == s) for s in ("blocked", "review", "info")},
            "sections": {k: ("written" if s.paragraphs else "left: " + s.skipped if s.skipped else "not dealt with") for k, s in report.sections.items()}}
