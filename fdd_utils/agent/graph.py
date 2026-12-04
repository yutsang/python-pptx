"""A survey that starts from the Financials, as a state graph with a supervisor and gates.

The Financials sheet is the spine of a report: every balance-sheet and income-statement line in it is a thing the buyer is told about. The
agent used to start from the other end, from the schedule tabs Python had already matched to accounts, so a line with no matching tab was
simply absent (a balance, "no schedule tab was found; the deck has no commentary for it"). This module starts from the lines.

    STATE        one Line per Financials line (what it is, its latest balance, the tab it was matched to, what has been done to it, where else
                 the workbook speaks of it, what is missing) and the trail of every step taken.
    NODES        inventory  list the lines (Python, from the reconciliation of Financials against the tabs).
                 locate     a line with no tab: search the whole workbook for it, by its name and then by the names it goes by.
                 support    a line with a tab: what the tab holds under it (detail lines, supporting tables, notes).
    GATES        after each node a check on the state decides the next move: go on, go back to the same node with something else to try
                 (locate again with the aliases), or stop and leave it to a person.
    SUPERVISOR   reads the state and chooses the next (line, node); the unmatched lines first, because that is where the report has a hole.
                 It never repeats a node on a line unless a gate sent it back, and it stops at a step ceiling.

The state calls the tools (search_notes, the contracts the session already holds); a model is not asked anything in this slice. What a model
will be asked is where a gate finds several candidates and cannot choose, and to write; both go through the same state, so what the agent
looked at and why is on the trail for the person to read. Nothing here changes what the writer is shown: run on its own, it only reads.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

NODE_INVENTORY, NODE_LOCATE, NODE_SUPPORT = "inventory", "locate", "support"

#: statuses of a line: where it stands in the graph
SKIPPED = "skipped"        # a total, a subtotal or a profit line: no commentary of its own
NEW = "new"                # listed, not looked at
LOCATED = "located"        # no matching tab, but the workbook speaks of it elsewhere (hits that carry every word of its name)
NEAR = "near"              # no matching tab and only partial hits ("Other non-current assets" against "Other current assets"): someone has to judge
ALONE = "alone"            # no matching tab and nothing else in the workbook: the Financials is all there is
SUPPORTED = "supported"    # a tab holds it, with detail, a supporting table or a note under it
THIN = "thin"              # a tab holds it and there is only a total

MAX_LOCATE_ATTEMPTS = 2    # the name, then the names it goes by
MAX_ALIASES = 4
NOT_FOUND = "Not Found"


@dataclass
class Line:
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

    def to_dict(self) -> Dict[str, Any]:
        return {"statement": self.statement, "name": self.name, "period": self.period, "value": self.value, "tab": self.tab, "match": self.match,
                "status": self.status, "attempts": dict(self.attempts), "hits": list(self.hits), "support": dict(self.support), "gaps": list(self.gaps)}


@dataclass
class Gate:
    ok: bool
    goto: str          # "next": go on | "again": the same node once more | "person": leave it to a person
    why: str


@dataclass
class Survey:
    lines: List[Line] = field(default_factory=list)
    trail: List[Dict[str, Any]] = field(default_factory=list)
    steps: int = 0
    stopped: str = ""                  # "" when every line was seen; otherwise why it stopped

    def unmatched(self) -> List[Line]:
        return [x for x in self.lines if x.status != SKIPPED and not x.tab]

    def to_dict(self) -> Dict[str, Any]:
        return {"lines": [x.to_dict() for x in self.lines], "steps": self.steps, "stopped": self.stopped, "trail": list(self.trail)}


# -- nodes: the state does these, with the tools it already has --------------------------------------------------

def _clean(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _number(value: Any) -> Optional[float]:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def inventory(source: Any) -> List[Line]:
    """The Financials lines, from the reconciliation of the Financials against the tabs: one per row, totals marked skipped."""
    lines: List[Line] = []
    for position, frame in enumerate(getattr(source, "reconciliation", None) or ()):
        if frame is None or getattr(frame, "empty", True) or "Financials_Account" not in frame.columns:
            continue
        for _, row in frame.iterrows():
            name = _clean(row.get("Financials_Account"))
            if not name:
                continue
            tab = _clean(row.get("Tab_Account"))
            skipped = _clean(row.get("Mapping_Status")) == "Skipped" or tab == "-"
            lines.append(Line(statement="IS" if position == 1 else "BS", name=name, period=_clean(row.get("Date")), value=_number(row.get("Financials_Value")),
                              tab="" if skipped or tab == NOT_FOUND else tab, mapping_key=_clean(row.get("Mapping_Key")), match=_clean(row.get("Match")),
                              status=SKIPPED if skipped else NEW))
    return lines


def _search(source: Any, query: str) -> List[Dict[str, Any]]:
    """Every cell of the visible sheets that speaks of the words (tools.search_notes). Filed on no account."""
    from . import tools as T
    result = T.call_tool(source, "search_notes", {"query": query, "max_hits": 12})
    return list((result.data or {}).get("hits") or []) if result.ok else []


def _outside_financials(source: Any, hits: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """The hits that are not on a Financials sheet: a line is of course on the Financials, and that is not where its support is."""
    own = str(getattr(source, "financials_sheet", "") or "").casefold()
    return [h for h in hits if "financials" not in str(h.get("sheet") or "").casefold() and str(h.get("sheet") or "").casefold() != own]


def _aliases(source: Any, line: Line) -> List[str]:
    config = (getattr(source, "mappings", None) or {}).get(line.mapping_key) or {}
    seen: List[str] = []
    for alias in [line.mapping_key] + list(config.get("aliases") or []):
        alias = _clean(alias)
        if alias and alias.casefold() != line.name.casefold() and alias not in seen:
            seen.append(alias)
    return seen[:MAX_ALIASES]


def locate(source: Any, line: Line) -> str:
    """A line with no tab: look for it in the whole workbook. The first try is its name, the second the names it goes by."""
    line.attempts[NODE_LOCATE] = line.attempts.get(NODE_LOCATE, 0) + 1
    queries = [line.name] if line.attempts[NODE_LOCATE] == 1 else _aliases(source, line)
    found: List[Dict[str, Any]] = []
    for q in queries:
        for hit in _outside_financials(source, _search(source, q)):
            if hit.get("location") not in {h.get("location") for h in line.hits + found}:
                found.append({k: hit.get(k) for k in ("sheet", "address", "location", "row_label", "text", "match")} | {"query": q})
    line.hits.extend(found)
    return "searched " + (", ".join(repr(q) for q in queries) or "no other name")


def support(source: Any, line: Line) -> str:
    """A line with a tab: what the tab holds under it. Read from the contract the session already built; nothing is read again."""
    line.attempts[NODE_SUPPORT] = line.attempts.get(NODE_SUPPORT, 0) + 1
    contract = (getattr(source, "contracts", None) or {}).get(line.tab)
    if contract is None:
        line.support = {"detail_lines": 0, "supporting_lines": 0, "notes": 0}
        return f"no contract for {line.tab!r}"
    basis: Dict[str, int] = {}
    for fact in contract.facts:
        basis[str(fact.get("basis") or "")] = basis.get(str(fact.get("basis") or ""), 0) + 1
    line.support = {"detail_lines": basis.get("raw_schedule", 0), "supporting_lines": basis.get("supporting_table", 0), "notes": len(contract.notes)}
    return f"read {line.tab!r}: {line.support['detail_lines']} schedule lines, {line.support['supporting_lines']} supporting, {line.support['notes']} notes"


# -- gates: a check on the state after a node decides what happens next ------------------------------------------

def gate_inventory(survey: Survey) -> Gate:
    if not any(x.status != SKIPPED for x in survey.lines):
        return Gate(False, "person", "the Financials holds no line to report on (no reconciliation of it against the tabs was made)")
    return Gate(True, "next", f"{sum(1 for x in survey.lines if x.status != SKIPPED)} lines to report on")


def gate_locate(line: Line, other_names: bool = False) -> Gate:
    strong = [h for h in line.hits if (h.get("match") or 0) >= 1.0]
    if strong:
        line.status = LOCATED
        return Gate(True, "next", f"the workbook speaks of it in {len({h['sheet'] for h in strong})} other sheet(s)")
    if line.attempts.get(NODE_LOCATE, 0) < MAX_LOCATE_ATTEMPTS and other_names:
        return Gate(False, "again", "nothing that carries every word of its name; try the names it goes by")
    if line.hits:
        line.status = NEAR
        line.gaps.append("only partial matches in the workbook (" + "; ".join(sorted({str(h.get('location')) for h in line.hits})[:3]) + "): whether one of them is this line is for a person to say")
        return Gate(True, "next", f"{len(line.hits)} partial hit(s) only")
    line.status = ALONE
    line.gaps.append("no schedule and no note in the workbook: the Financials is all there is, so the paragraph can give the balance and its change and not the reason")
    return Gate(True, "next", "nothing else in the workbook")


def gate_support(line: Line) -> Gate:
    s = line.support
    if s.get("detail_lines", 0) <= 2 and not s.get("supporting_lines") and not s.get("notes"):
        line.status = THIN
        line.gaps.append("the tab gives a total and little else: no composition, no note, so nothing to say about what the balance is made of")
        return Gate(True, "next", "only a total")
    line.status = SUPPORTED
    return Gate(True, "next", "detail or notes under it")


# -- the supervisor ------------------------------------------------------------------------------------------------

def supervisor(survey: Survey) -> Optional[Tuple[Line, str]]:
    """The next (line, node) from the state: unmatched lines first (where the report has a hole), then matched ones; None when every line has been
    seen. A line that a gate sent back (status still NEW after a try) is chosen again; one that has a final status is not."""
    pending = [x for x in survey.lines if x.status == NEW]
    for line in pending:
        if not line.tab:
            return line, NODE_LOCATE
    for line in pending:
        if line.tab and not line.attempts.get(NODE_SUPPORT):
            return line, NODE_SUPPORT
    return None


def run_survey(source: Any, *, max_steps: Optional[int] = None, progress: Any = None) -> Survey:
    """Run the graph over the session's Financials until the supervisor has nothing left or the step ceiling is reached. Free: no model call."""
    survey = Survey(lines=inventory(source))
    survey.trail.append({"step": 0, "node": NODE_INVENTORY, "line": "", "did": f"listed {len(survey.lines)} rows of the Financials", "gate": ""})
    first = gate_inventory(survey)
    survey.trail[-1]["gate"] = first.why
    if not first.ok:
        survey.stopped = first.why
        return survey
    ceiling = max_steps if max_steps is not None else 3 * max(len(survey.lines), 1)
    while True:
        chosen = supervisor(survey)
        if chosen is None:
            break
        if survey.steps >= ceiling:
            survey.stopped = f"stopped at the ceiling of {ceiling} steps with {sum(1 for x in survey.lines if x.status == NEW)} line(s) not seen"
            break
        line, node = chosen
        survey.steps += 1
        did = locate(source, line) if node == NODE_LOCATE else support(source, line)
        gate = gate_locate(line, bool(_aliases(source, line))) if node == NODE_LOCATE else gate_support(line)
        survey.trail.append({"step": survey.steps, "node": node, "line": line.name, "did": did, "found": len(line.hits) if node == NODE_LOCATE else None,
                             "gate": gate.why, "goto": gate.goto, "status": line.status})
        if progress is not None:
            progress(survey.steps, ceiling, line.name)
    return survey
