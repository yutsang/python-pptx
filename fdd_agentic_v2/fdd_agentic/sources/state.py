"""One state for a whole databook, read and written by every step: the survey (step 2), the writer (step 3), the key findings (step 4) and a person.

Until 2026-12-05 each step kept its own: the survey a graph.Survey on work.survey, the findings a handful of local variables and a dict in the page's
session state, the writer only what was filed on a contract. Step 4 was handed a line of text per Financials line and started from nothing on Look
again. This is the one working paper they share (PLAN_agent_state.md):

    BookState     the lines of the Financials (LineState), the map of the workbook, the bindings (where a line's figures come from, and the ranges that
                  support it), the hits a search found, the numbers the agent has seen and where, the ratios worked out, the areas and the findings of
                  step 4, and the trail of every step of every phase.
    LineState     graph.Line as it was (the names did not change, so graph.Line and graph.Survey are these classes) plus the line's headline binding,
                  its supporting bindings and the questions for management.
    Binding       a range of a sheet bound to a line: the headline (where the line's balance is read) or a support (a breakdown, an ageing, a movement,
                  terms). Python's own reading is written as bindings too (located_by python), so the agent starts from Python's reading and not
                  from a blank page. What a binding reads is decided by Python (header row, label column, period columns, stage, unit), never by the
                  model: the model points at a range, Python reads the cells.

Plain dataclasses and dicts, so the state is saved with the working session (workspace.to_dict) when agent.explore is on, and dropped with a reason
when the workbook it was read from has changed (source_version).
"""
from __future__ import annotations

from dataclasses import dataclass, field, fields
from typing import Any, Dict, List, Optional

STATE_VERSION = 1

#: statuses of a line: where it stands in the graph
SKIPPED = "skipped"        # a total, a subtotal or a profit line: no commentary of its own
NEW = "new"                # listed, not looked at
LOCATED = "located"        # no matching tab, but the workbook speaks of it elsewhere (hits that carry every word of its name)
NEAR = "near"              # no matching tab and only partial hits ("Other non-current assets" against "Other current assets"): someone has to judge
ALONE = "alone"            # no matching tab and nothing else in the workbook: the Financials is all there is
SUPPORTED = "supported"    # a tab holds it, with detail, a supporting table or a note under it
THIN = "thin"              # a tab holds it and there is only a total

#: who put a binding there
BY_PYTHON, BY_AGENT, BY_PERSON = "python", "agent", "person"
#: what became of it
IN_FORCE = "in_force"      # its facts are evidence (a support), or it is where the line is read (a headline)
PROPOSED = "proposed"      # a headline the agent proposed in place of Python's: recorded, not applied (a person decides)
REJECTED = "rejected"      # refused by a gate, unbound by the agent, or rejected by a person: kept on the trail, never evidence
STALE = "stale"            # the range read differently after a refresh: not used until it is bound again

#: how a support's figures stand against the line's adjusted balance (PLAN §2.3)
TIES, BRIDGED, DIFFERS, NOT_COMPARABLE = "ties", "bridged", "differs", "not_comparable"


def name_candidates(text: Any) -> List[str]:
    """What a model may have meant by `text` as a line's name, casefolded, most literal first: the text itself, each cell of a state row it
    copied whole ("BS | 固定资产 | 5,510.9 | tab: 固定资产"), and the text without its statement in front ("BS 固定资产", "IS · 营业收入")."""
    import re
    whole = str(text or "").strip()
    out = [whole] + [c.strip() for c in re.split(r"[|｜]", whole)]
    out += [re.sub(r"^(?:BS|IS)\s*[·:：\-]?\s*", "", c, flags=re.I) for c in list(out)]
    seen: List[str] = []
    for c in (x.casefold() for x in out):
        if c and c not in seen:
            seen.append(c)
    return seen


def _from(cls: Any, data: Dict[str, Any]) -> Any:
    names = {f.name for f in fields(cls)}
    return cls(**{k: v for k, v in (data or {}).items() if k in names})


@dataclass
class LineState:
    statement: str                      # BS | IS
    name: str                           # as the Financials sheet writes it
    period: str = ""
    value: Optional[float] = None       # the latest balance (元) as the Financials sheet gives it
    tab: str = ""                       # the account the line was matched to, "" when no tab was found
    mapping_key: str = ""
    match: str = ""                     # how it compared with its tab, as the reconciliation says
    status: str = NEW
    attempts: Dict[str, int] = field(default_factory=dict)
    hits: List[Dict[str, Any]] = field(default_factory=list)       # where else the workbook speaks of the line (outside the Financials sheets)
    support: Dict[str, int] = field(default_factory=dict)          # what the matched tab holds: detail_lines, supporting_lines, notes
    gaps: List[str] = field(default_factory=list)                  # what the paragraph will not be able to say, and why
    words: List[str] = field(default_factory=list)                 # what has been searched for on this line (a word is not searched twice)
    kept: List[str] = field(default_factory=list)                  # the N refs of the hits the model chose to file on the tab as notes
    insight: List[str] = field(default_factory=list)               # what the model understood about the line, in its own words (the `note` action)
    looked: int = 0                                                # model steps spent on the line (open, search, keep, note)
    headline: str = ""                                             # the Binding id the line's balance is read from
    supports: List[str] = field(default_factory=list)              # Binding ids of the ranges that support it
    questions: List[str] = field(default_factory=list)             # what to put to management about it
    confirmed: str = ""                                            # who confirmed the headline ("" | agent | person), and so the gate on done

    def to_dict(self) -> Dict[str, Any]:
        return {"statement": self.statement, "name": self.name, "period": self.period, "value": self.value, "tab": self.tab, "match": self.match,
                "status": self.status, "attempts": dict(self.attempts), "hits": list(self.hits), "support": dict(self.support), "gaps": list(self.gaps),
                "kept": list(self.kept), "insight": list(self.insight), "looked": self.looked, "mapping_key": self.mapping_key, "words": list(self.words),
                "headline": self.headline, "supports": list(self.supports), "questions": list(self.questions), "confirmed": self.confirmed}

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "LineState":
        return _from(cls, data)


@dataclass
class Binding:
    id: str
    line: str                           # the Financials line it is for
    role: str = "support"               # headline | support
    kind: str = "other"                 # breakdown | ageing | movement | terms | list | other
    sheet: str = ""
    range: str = ""                     # A1, e.g. "B5:F20"
    header_row: Optional[int] = None    # 0-based rows and columns, as the raw frames and the digest number them
    label_col: Optional[int] = None
    period_cols: Dict[str, int] = field(default_factory=dict)       # period -> column (0-based)
    stage: Optional[str] = None         # the canonical stage of the columns read (inspector.canonical_stage_label), None when the header names none
    unit: float = 1.0                   # what a cell is multiplied by to be yuan
    located_by: str = BY_PYTHON
    status: str = IN_FORCE
    ties: Dict[str, Dict[str, Any]] = field(default_factory=dict)   # period -> {status, gap, against}
    facts: List[str] = field(default_factory=list)                  # the F refs this range was read into (support bindings the agent made)
    why: str = ""                       # the agent's sentence: why this is it
    note: str = ""                      # what the gate said, when it said something
    account: str = ""                   # the contract its facts are filed on (the line's tab)
    title: str = ""
    fingerprint: str = ""               # a hash of what the range read: a refresh that reads it differently marks the binding stale
    region: List[int] = field(default_factory=list)                 # [first row, last row, first col, last col], 0-based, as `range` says in A1

    def to_dict(self) -> Dict[str, Any]:
        return {f.name: getattr(self, f.name) for f in fields(self)}

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "Binding":
        b = _from(cls, data)
        b.period_cols = {str(k): int(v) for k, v in (b.period_cols or {}).items()}
        return b

    def tie_summary(self) -> str:
        """The tie status over its periods, in one word when they agree ("ties"), else period by period."""
        states = [str(t.get("status")) for t in self.ties.values()]
        if not states:
            return ""
        return states[0] if len(set(states)) == 1 else ", ".join(f"{p}: {t.get('status')}" for p, t in self.ties.items())


@dataclass
class BookState:
    # -- the survey (graph.Survey kept these names) --
    lines: List[LineState] = field(default_factory=list)
    trail: List[Dict[str, Any]] = field(default_factory=list)
    steps: int = 0
    stopped: str = ""                  # "" when every line was seen; otherwise why it stopped
    model_calls: int = 0               # the supervising model's replies (supervise)
    pool: Dict[str, Dict[str, Any]] = field(default_factory=dict)  # every hit a search found, by id (H1, H2, ...), whatever became of it
    to_judge: List[str] = field(default_factory=list)              # the ids of hits put before the model and not yet judged
    judging: str = ""                                              # the line the last search was for
    error: str = ""                    # why the supervising model's part ended early, when it did
    opened: Dict[str, str] = field(default_factory=dict)           # a line the model opened -> one line of what it showed, kept for the whole survey
    seen: List[str] = field(default_factory=list)                  # what an open or a read showed, in full; the last few go back to the model
    refused_done: int = 0              # how many times the gate sent the model back from `done`
    # -- the whole book --
    source_version: str = ""
    map: List[Dict[str, Any]] = field(default_factory=list)        # one row per visible sheet (state.book_map)
    bindings: Dict[str, Binding] = field(default_factory=dict)
    numbers: Dict[str, str] = field(default_factory=dict)          # a number seen (rounded to 2 places, as text) -> where it was seen (the findings' check)
    computed: List[str] = field(default_factory=list)              # ratios worked out in step 4
    areas: Dict[str, Dict[str, Any]] = field(default_factory=dict) # the ledger of step 4
    findings: List[Dict[str, Any]] = field(default_factory=list)   # step 4's findings, each with the lines it is about
    inquiry: Dict[str, Any] = field(default_factory=dict)          # step 4's working memory: seen, opened, searched, steps, sent back
    findings_calls: int = 0
    explored: bool = False             # the survey ran with agent.explore (the new tools)
    notes: List[Dict[str, Any]] = field(default_factory=list)      # agent.harness: what the agent wrote down about the workbook (harness.BookNotes edits it in place)

    # -- reading --
    def unmatched(self) -> List[LineState]:
        return [x for x in self.lines if x.status != SKIPPED and not x.tab]

    def line(self, name: str) -> Optional[LineState]:
        """The line by its name. A model also sends a row of the state copied whole ("BS | 固定资产 | 5,510.9 | tab: ...") or the name after its
        statement ("BS 固定资产"): 2026-12-06, the second real run on a Portfolio I book had 21 of its 61 survey steps refused for that."""
        active = {x.name.casefold(): x for x in self.lines if x.status != SKIPPED}
        return next((active[c] for c in name_candidates(name) if c in active), None)

    def line_of_tab(self, tab: str) -> Optional[LineState]:
        return next((x for x in self.lines if x.status != SKIPPED and x.tab == tab), None)

    def bindings_of(self, line: str, *, live: bool = True) -> List[Binding]:
        return [b for b in self.bindings.values() if b.line == line and (not live or b.status in (IN_FORCE, PROPOSED))]

    def headline_of(self, line: LineState) -> Optional[Binding]:
        return self.bindings.get(line.headline) if line.headline else None

    def next_binding_id(self) -> str:
        return f"B{len(self.bindings) + 1}"

    def note_number(self, value: float, where: str) -> None:
        """A number the agent has seen, and where; the first place it was seen is kept."""
        try:
            key = f"{round(float(value), 2):.2f}"
        except (TypeError, ValueError):
            return
        self.numbers.setdefault(key, where)

    def findings_for(self, line: str = "", tab: str = "") -> List[Dict[str, Any]]:
        """Step 4's findings that name this line or its tab."""
        wanted = {x.casefold() for x in (line, tab) if x}
        return [f for f in self.findings if wanted & {str(a).casefold() for a in (f.get("accounts") or []) + (f.get("lines") or [])}]

    # -- saving --
    def to_dict(self) -> Dict[str, Any]:
        return {"version": STATE_VERSION, "source_version": self.source_version, "lines": [x.to_dict() for x in self.lines], "steps": self.steps,
                "stopped": self.stopped, "model_calls": self.model_calls, "error": self.error, "pool": dict(self.pool), "trail": list(self.trail),
                "to_judge": list(self.to_judge), "judging": self.judging, "opened": dict(self.opened), "seen": list(self.seen), "refused_done": self.refused_done,
                "map": list(self.map), "bindings": {k: b.to_dict() for k, b in self.bindings.items()}, "numbers": dict(self.numbers),
                "computed": list(self.computed), "areas": dict(self.areas), "findings": list(self.findings), "inquiry": dict(self.inquiry),
                "findings_calls": self.findings_calls, "explored": self.explored, **({"notes": [dict(n) for n in self.notes]} if self.notes else {})}

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "BookState":
        plain = {k: v for k, v in (data or {}).items() if k not in ("lines", "bindings", "version")}
        state = _from(cls, plain)
        state.lines = [LineState.from_dict(x) for x in (data or {}).get("lines") or []]
        state.bindings = {k: Binding.from_dict(v) for k, v in ((data or {}).get("bindings") or {}).items()}
        return state


# -- built from Python's first reading (free, no model) -------------------------------------------------------------

def book_map(source: Any) -> List[Dict[str, Any]]:
    """The workbook's map: one row per visible sheet, from the digest production already built (kind, title, size, blocks with three numbers or more,
    who reads it). Hidden sheets are left out: nothing on them is evidence."""
    from ..workbook.digest import visible_sheets
    rows: List[Dict[str, Any]] = []
    for name, sheet in visible_sheets(getattr(source, "digest", None)).items():
        blocks = [b for b in sheet.get("blocks") or [] if int(b.get("numeric") or 0) >= 3]
        cov = sheet.get("coverage") or {}
        rows.append({"sheet": name, "kind": sheet.get("kind") or "", "status": sheet.get("status") or "", "title": str(sheet.get("title") or "")[:80],
                     "shape": list(sheet.get("shape") or []), "blocks": len(blocks), "numbers": int(cov.get("numeric_nonzero") or 0),
                     "accounts": list(sheet.get("accounts") or []), "units": list(sheet.get("unit_markers") or [])[:3], "lines": []})
    return rows


def build(source: Any) -> BookState:
    """Python's first reading as a state: the free pass of the survey over the Financials lines (graph.run_survey), the map of the workbook, and,
    when explore is available, Python's bindings (explore.python_bindings). No model."""
    from . import explore as X
    from . import survey as G
    survey = G.run_survey(source)
    state = survey if isinstance(survey, BookState) else BookState(**{f.name: getattr(survey, f.name) for f in fields(BookState) if hasattr(survey, f.name)})
    state.lines = [x if isinstance(x, LineState) else LineState(**{f.name: getattr(x, f.name) for f in fields(LineState) if hasattr(x, f.name)})
                   for x in state.lines]
    state.source_version = str(getattr(source, "source_version", "") or "")
    state.map = book_map(source)
    bind = getattr(X, "python_bindings", None)
    if bind is not None:
        bind(source, state)
    return state


def attach(source: Any, *, rebuild: bool = False) -> BookState:
    """The session's state: the one it carries when it was read from this workbook as it is now, else a new one from Python's reading."""
    state = getattr(source, "book_state", None)
    version = str(getattr(source, "source_version", "") or "")
    if rebuild or state is None or (state.source_version and state.source_version != version):
        state = build(source)
        try:
            source.book_state = state
        except Exception:                                                    # noqa: BLE001 -- a session that takes no attribute gets a state each time
            pass
    return state


def adopt(source: Any, state: BookState) -> BookState:
    """Make `state` the session's (a survey just run, a state restored from a saved session)."""
    if not state.source_version:
        state.source_version = str(getattr(source, "source_version", "") or "")
    if not state.map:
        state.map = book_map(source)
    try:
        source.book_state = state
    except Exception:                                                        # noqa: BLE001
        pass
    return state


def restore(source: Any, data: Optional[Dict[str, Any]]) -> Optional[str]:
    """Put a saved state back on the session. Returns why it was dropped (the workbook changed since), or None when it was restored or there was none."""
    if not data:
        return None
    saved = str(data.get("source_version") or "")
    now = str(getattr(source, "source_version", "") or "")
    if saved and now and saved != now:
        return f"the saved state was read from source version {saved} and the workbook now reads {now}: dropped, the survey starts again from Python's reading"
    adopt(source, BookState.from_dict(data))
    return None


def line_state_text(state: Optional[BookState], account: str) -> str:
    """The LINE STATE the writer is shown with agent.explore (PLAN S5): where the account's line is read, the ranges bound to it with their basis and
    tie and what each allows, what the survey understood, what to ask management, and step 4's findings on it. Not evidence: what may be cited is
    in EVIDENCE; this says how the bound tables may be written and what the agent learnt."""
    if state is None:
        return ""
    line = state.line_of_tab(account)
    if line is None:
        return ""
    from ..ai.evidence_contract import LOCATED_WRITE_RULE
    out = []
    head = state.headline_of(line)
    if head is not None:
        out.append(f"  headline: {head.sheet}!{head.range} ({head.stage or 'no stage'}), read by {head.located_by}"
                   + (f", confirmed by {line.confirmed}" if line.confirmed and line.confirmed != "proposed" else ""))
    for b in state.bindings_of(line.name):
        if b.id == line.headline:
            continue
        if b.status == PROPOSED:
            out.append(f"  proposed headline (not applied; a person decides): {b.sheet}!{b.range} ({b.stage or 'no stage'})" + (f" - {b.why}" if b.why else ""))
            continue
        ties = sorted({str(t.get("status")) for t in b.ties.values()})
        out.append(f"  support {b.id}: {b.sheet}!{b.range} ({b.stage or 'no stage'}, {b.kind}, by {b.located_by}) {', '.join(ties) or 'no tie'}"
                   + "".join(f"\n      {LOCATED_WRITE_RULE[t]}" for t in ties if t in LOCATED_WRITE_RULE) + (f"\n      why: {b.why}" if b.why else ""))
    if line.insight:
        out.append("  the survey understood: " + " / ".join(line.insight))
    if line.questions:
        out.append("  to ask management: " + " / ".join(line.questions))
    found = state.findings_for(line=line.name, tab=account)
    if found:
        out.append("  key findings on it: " + " / ".join(str(f.get("title")) for f in found[:4]))
    if not out:
        return ""
    return ("LINE STATE (the databook's working paper on this line; not evidence: cite only EVIDENCE's refs, and write a bound table as its rule says):\n"
            + "\n".join(out))
