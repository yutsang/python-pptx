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

The state calls the tools (search_notes, read_source_block, the contracts the session already holds). run_survey is the free pass and asks no
model anything. supervise adds the model: it reads the state and chooses the next step (search, read, done) and the state checks what it was
asked and puts the result back in the state and on the trail, so what the agent looked at and why is there for the person to read. A search on
a line with a tab files what it finds on that line as notes, which is the one way this changes what the writer is shown.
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
    words: List[str] = field(default_factory=list)                 # what has been searched for on this line (a word is not searched twice)
    kept: List[str] = field(default_factory=list)                  # the N refs of the hits the model chose to file on the tab as notes
    insight: List[str] = field(default_factory=list)               # what the model understood about the line, in its own words (the `note` action): knowledge, not a count
    looked: int = 0                                                # model steps spent on the line (open, search, keep, note): a line with none was never looked at

    def to_dict(self) -> Dict[str, Any]:
        return {"statement": self.statement, "name": self.name, "period": self.period, "value": self.value, "tab": self.tab, "match": self.match,
                "status": self.status, "attempts": dict(self.attempts), "hits": list(self.hits), "support": dict(self.support), "gaps": list(self.gaps),
                "kept": list(self.kept), "insight": list(self.insight), "looked": self.looked}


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
    model_calls: int = 0               # the supervising model's replies (supervise)
    pool: Dict[str, Dict[str, Any]] = field(default_factory=dict)  # every hit a search found, by id (H1, H2, ...), whatever became of it
    to_judge: List[str] = field(default_factory=list)              # the ids of the last search's hits, until the model keeps some or goes on
    judging: str = ""                                              # the line the last search was for
    error: str = ""                    # why the supervising model's part ended early, when it did
    opened: Dict[str, str] = field(default_factory=dict)           # a line the model opened -> one line of what it showed, kept for the whole survey
    seen: List[str] = field(default_factory=list)                  # what an open or a read showed, in full; the last few go back to the model
    refused_done: int = 0              # how many times the gate sent the model back from `done`

    def unmatched(self) -> List[Line]:
        return [x for x in self.lines if x.status != SKIPPED and not x.tab]

    def to_dict(self) -> Dict[str, Any]:
        return {"lines": [x.to_dict() for x in self.lines], "steps": self.steps, "stopped": self.stopped, "model_calls": self.model_calls, "error": self.error,
                "pool": dict(self.pool), "trail": list(self.trail)}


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
    result = T.call_tool(source, "search_notes", {"query": query, "max_hits": 12, "skip_financials": True})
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


# -- the model supervises: it reads the state and chooses the next steps ---------------------------------------------

SUPERVISOR_SYSTEM = (
    "You supervise a buy-side financial due diligence survey of ONE workbook, before the paragraphs of the report are written.\n"
    "STATE lists every line of the Financials: its statement, its latest balance (万元), the tab it was matched to, a glance at what the tab shows\n"
    "(its total in the last periods and its largest lines), what the tab holds (schedule lines, supporting tables, notes), what is missing, what\n"
    "has been searched, and what you noted about it. Python has already read the matched tabs.\n"
    "Think as the buyer's adviser does and read the glances before you search: where one line is most of a total, where a balance moved a lot, where a\n"
    "tab is thin, where a line has no tab. The things to look for are the ones a buyer prices or asks about: debt and debt-like items, the quality of\n"
    "receivables, what the net assets would be after adjustments, related parties, restrictions, pledges and guarantees, commitments, the reason\n"
    "for a movement, a policy. The words to search for are the workbook's own (账龄, 质押, 关联方 in a Chinese book).\n"
    "Each reply carries up to six steps, in a list, in the order you want them done: {\"actions\": [ ... ]}. A step is ONE of:\n"
    "  OPEN    a line: its balance by period, its main lines, its notes, what the report says about it now. Use it before you search on a line you\n"
    "          have not seen into.\n"
    "  SEARCH  the whole workbook for words a cell would contain; up to six alternative words, separated by commas, each searched on its own.\n"
    "          Name the line it is for. The hits come back to you in the next reply as HITS TO JUDGE, each with an id; nothing is filed yet.\n"
    "  KEEP    the ids of the HITS TO JUDGE that really bear on their line (a word can sit in a cell about something else: 保证 in 租赁保证金 is\n"
    "          not a guarantee on a loan). Only what you keep is filed on the line's tab as notes the writer may cite and must address. Send an\n"
    "          empty list when none of them does. Hits you do not judge in the reply after you see them are dropped.\n"
    "  READ    the cells around a row of a sheet (a sheet name and a row number you have seen in a hit), to see what a hit is part of.\n"
    "  NOTE    a line and what you understood about it, in a sentence (\"97% of liabilities, so the funding of the whole entity; N2 says it is\n"
    "          due to the shareholder\"), or why it needs nothing. This is your working paper: the key-findings step reads it, and so does the writer when it writes as the buyer's adviser.\n"
    "  DONE    when another look would not change what the buyer is told.\n"
    "You have many steps (STEPS LEFT counts replies). Spend them where the money is: the large balances, debt, related parties, adjustments, a\n"
    "line whose glance looks odd; a small line that looks ordinary needs no step. You are not asked to search every line. A word already searched\n"
    "on a line is not searched again. A step costs money.\n"
    'Reply with exactly one JSON object: {"actions": [{"action": "open" | "search" | "keep" | "read" | "note" | "done", "line": "<name exactly as in STATE>", '
    '"query": "<words>", "hits": ["H3", "H5"], "sheet": "<sheet>", "row": <n>, "note": "<what you understood>", "why": "<a few words>"}, ...]}. '
    "Leave out what a step does not use."
)
ACTIONS = ("open", "search", "keep", "read", "note", "done")
MAX_ACTIONS_PER_REPLY = 6
MAX_WORDS_PER_SEARCH = 6
MAX_KEPT_PER_LINE = 8
MAX_JUDGED = 12                 # hits one search puts before the model
MAX_JUDGED_TOTAL = 30           # hits one reply's searches put before the model
MAX_INSIGHTS_PER_LINE = 3
MAX_SEEN_SHOWN = 3              # the last opens and reads that go back to the model in full; each open is kept as a line for the whole survey
MATERIAL_LINES = 8              # the largest lines: `done` is sent back once while one of them has not been looked at
MAX_REFUSALS = 2
WORD_SPLIT = r"[\s,;，；、/|]+"


def _active(x: Line) -> bool:
    return x.status != SKIPPED


def _unlooked_material(survey: Survey) -> List[Line]:
    """The largest lines (by balance) that no step has been spent on and that carry no note: the gate on `done`."""
    ranked = sorted((x for x in survey.lines if _active(x) and x.value is not None), key=lambda x: abs(x.value or 0.0), reverse=True)[:MATERIAL_LINES]
    return [x for x in ranked if not x.looked and not x.insight]


def _state_text(survey: Survey, steps_left: int, glances: Optional[Dict[str, str]] = None) -> str:
    rows = []
    for x in survey.lines:
        if not _active(x):
            continue
        value = "" if x.value is None else f"{x.value / 10000:,.1f}"
        holds = (f"{x.support.get('detail_lines', 0)} schedule, {x.support.get('supporting_lines', 0)} supporting, {x.support.get('notes', 0)} notes"
                 if x.tab else f"no tab, {len(x.hits)} hit(s) elsewhere")
        rows.append(f"{x.statement} | {x.name} | {value} | tab: {x.tab or '-'} | {holds} | {x.status}"
                    + (f" | glance: {glances[x.tab]}" if glances and x.tab in glances else "")
                    + (f" | searched: {', '.join(x.words[:8])}" if x.words else "")
                    + (f" | kept {len(x.kept)}" if x.kept else "")
                    + (f" | missing: {x.gaps[0][:90]}" if x.gaps else "")
                    + (f" | you noted: {' / '.join(x.insight)[:260]}" if x.insight else ""))
    recent = [t for t in survey.trail if t.get("node") in ("open", "search", "keep", "read", "note", "done")][-14:]
    seen = [f"step {t['step']} {t['node']} {t['line'] or ''} {t['did']}: {t.get('gate')}" for t in recent]
    opened = ("\n\nOPENED SO FAR (one line each):\n" + "\n".join(f"{k}: {v}" for k, v in survey.opened.items())) if survey.opened else ""
    shown = ("\n\nWHAT THE LAST OPENS AND READS SHOWED:\n" + "\n\n".join(survey.seen[-MAX_SEEN_SHOWN:])) if survey.seen else ""
    judge = ""
    if survey.to_judge:
        judge = ("\n\nHITS TO JUDGE (keep the ids that bear on the line each was found for):\n"
                 + "\n".join(f"{i} | for {survey.pool[i].get('line') or 'no line in particular'} | {survey.pool[i].get('location')} | {str(survey.pool[i].get('text') or '')[:110]}"
                             for i in survey.to_judge))
    return ("STATE (statement | line | balance 万元 | tab | what the tab holds | status | glance):\n" + "\n".join(rows) + opened
            + f"\n\nSTEPS LEFT: {steps_left}\n" + ("RECENT STEPS:\n" + "\n".join(seen) if seen else "RECENT STEPS: none yet") + shown + judge)


def _parse_actions(text: str, allowed: Tuple[str, ...] = ACTIONS, limit: int = MAX_ACTIONS_PER_REPLY) -> Optional[List[Dict[str, Any]]]:
    """The steps of a reply: {"actions": [...]}, a bare list, or one step as an object. None when nothing in it is a step."""
    import json
    import re
    text = str(text or "")
    data: Any = None
    for pattern in (r"\{.*\}", r"\[.*\]"):
        m = re.search(pattern, text, re.S)
        if not m:
            continue
        try:
            data = json.loads(m.group(0))
        except ValueError:
            continue
        break
    if isinstance(data, dict):
        items = data.get("actions") if isinstance(data.get("actions"), list) else [data]
    elif isinstance(data, list):
        items = data
    else:
        return None
    steps = [x for x in items if isinstance(x, dict) and str(x.get("action") or "").lower() in allowed]
    return steps[:limit] or None


def _parse_action(text: str) -> Optional[Dict[str, Any]]:
    """The first step of a reply (kept for what read one step at a time)."""
    steps = _parse_actions(text)
    return steps[0] if steps else None


def _line_named(survey: Survey, name: str) -> Optional[Line]:
    wanted = _clean(name).casefold()
    return next((x for x in survey.lines if _active(x) and x.name.casefold() == wanted), None)


def _do_search(source: Any, survey: Survey, line: Optional[Line], query: str, why: str) -> Dict[str, Any]:
    """The state runs the search the model chose, one word at a time (search_notes wants most of a query's words in ONE cell, so four alternatives
    found nothing the first time). A word searched on the line before is not searched again. Nothing is filed: the hits go to the model as HITS TO
    JUDGE, because a word sits in cells about other things (the first run filed 15 hits on a loan, among them tenants' deposits)."""
    import re
    from . import tools as T
    words = [w for w in re.split(WORD_SPLIT, query) if w][:MAX_WORDS_PER_SEARCH]
    fresh = [w for w in words if line is None or w.casefold() not in {x.casefold() for x in line.words}]
    if not fresh:
        return {"node": "search", "line": line.name if line else "", "did": query, "gate": "every word searched on this line before: ignored", "seen": ""}
    if line is not None:
        line.attempts["search"] = line.attempts.get("search", 0) + 1
        line.words.extend(fresh)
        line.looked += 1
    found: List[str] = []
    counts: List[str] = []
    failed = ""
    for word in fresh:
        result = T.call_tool(source, "search_notes", {"query": word, "max_hits": 5, "skip_financials": True})
        if not result.ok:
            failed = (result.error or {}).get("message", "")[:80]
            counts.append(f"{word}: failed")
            continue
        hits = list((result.data or {}).get("hits") or [])
        counts.append(f"{word}: {len(hits)}")
        located = {survey.pool[i].get("location") for i in found}
        for hit in hits:
            if hit.get("location") in located:
                continue
            key = f"H{len(survey.pool) + 1}"
            survey.pool[key] = {k: hit.get(k) for k in ("sheet", "address", "location", "row_label", "text", "match")} | {"query": word, "line": line.name if line else ""}
            found.append(key)
            located.add(hit.get("location"))
    room = max(0, MAX_JUDGED_TOTAL - len(survey.to_judge))
    added = found[:min(MAX_JUDGED, room)]
    survey.to_judge.extend(added)
    survey.judging = line.name if line else ""
    if line is not None:
        line.hits.extend(survey.pool[i] for i in added)
    gate = ", ".join(counts) + f" -> {len(added)} hit(s) to judge" + (f" (a search failed: {failed})" if failed else "")
    return {"node": "search", "line": line.name if line else "", "did": f"{query!r}" + (f" ({why[:50]})" if why else ""), "found": len(added), "gate": gate,
            "seen": " / ".join(f"{survey.pool[i].get('location')}: {str(survey.pool[i].get('text') or '')[:60]}" for i in added[:3])}


def _file_as_notes(source: Any, line: Line, hits: List[Dict[str, Any]]) -> List[str]:
    """File the hits the model kept on the line's tab as notes (N refs) the writer can cite: the same note search_notes makes when it is given an account."""
    from .investigate import MAX_NOTES_PER_ACCOUNT
    contract = (getattr(source, "contracts", None) or {}).get(line.tab)
    refs: List[str] = []
    if contract is None:
        return refs
    for hit in hits:
        existing = next((n for n in contract.notes if (n.get("sheet"), n.get("address")) == (hit.get("sheet"), hit.get("address"))), None)
        if existing is None and len(contract.notes) < MAX_NOTES_PER_ACCOUNT + 20:
            number = len(contract.notes) + 1
            existing = {"id": f"{line.tab}|note|{number}", "kind": "searched_remark", "text": str(hit.get("text") or "")[:400], "period": None,
                        "sheet": hit.get("sheet"), "address": hit.get("address"), "origin": "search", "query": str(hit.get("query") or "")[:80], "ref": f"N{number}"}
            contract.notes.append(existing)
        if existing is not None:
            refs.append(existing["ref"])
    return refs


def _do_keep(source: Any, survey: Survey, line: Optional[Line], ids: List[str], why: str, allowed: Optional[set] = None) -> Dict[str, Any]:
    """The state files what the model kept. Only ids of hits it was shown count (`allowed`: the ones put before it in the last reply, not the ones this
    reply's own searches found); a hit is filed on the line it was found for when the step names none."""
    allowed = set(survey.to_judge) if allowed is None else allowed
    asked = [i for i in dict.fromkeys(str(x) for x in ids) if i in survey.pool and i in allowed]
    if line is None and asked:
        line = _line_named(survey, str(survey.pool[asked[0]].get("line") or ""))
    if line is None:
        return {"node": "keep", "line": "", "did": "", "gate": "no such line in STATE: ignored", "seen": ""}
    chosen = asked[:max(0, MAX_KEPT_PER_LINE - len(line.kept))]
    refs = _file_as_notes(source, line, [survey.pool[i] for i in chosen]) if line.tab else []
    line.kept.extend(r for r in refs if r not in line.kept)
    line.looked += 1
    shown = [i for i in (allowed or set()) if (survey.pool.get(i) or {}).get("line") in ("", line.name)]
    dropped = max(0, len(shown) - len(chosen))
    gate = (f"kept {len(chosen)}, filed on {line.tab} as {', '.join(refs)}" if refs else f"kept {len(chosen)} in the state (no tab to file them on)" if chosen else "kept none") + f"; {dropped} not kept"
    return {"node": "keep", "line": line.name, "did": ", ".join(chosen) + (f" ({why[:50]})" if why else ""), "found": len(chosen), "gate": gate,
            "seen": " / ".join(str(survey.pool[i].get("text") or "")[:50] for i in chosen[:3])}


def _do_read(source: Any, sheet: str, row: int, why: str) -> Dict[str, Any]:
    from . import tools as T
    result = T.call_tool(source, "read_source_block", {"sheet": sheet, "row": row, "rows_before": 1, "rows_after": 6, "max_cols": 10})
    if not result.ok:
        return {"node": "read", "line": "", "did": f"{sheet}!{row}", "gate": f"could not read: {(result.error or {}).get('message', '')[:80]}", "seen": ""}
    rows = (result.data or {}).get("rows") or []
    seen = " / ".join(f"r{r.get('row')}: " + ", ".join(f"{k}={str(v)[:24]}" for k, v in list((r.get("cells") or {}).items())[:6]) for r in rows[:7])
    return {"node": "read", "line": "", "did": f"{sheet}!{row}" + (f" ({why[:50]})" if why else ""), "gate": f"{len(rows)} row(s)", "seen": seen[:600]}


def _do_open(source: Any, survey: Survey, line: Optional[Line], why: str) -> Dict[str, Any]:
    """Open a line: the digest of its tab (balance by period, main lines, notes, what the report says now); for a line with no tab, what the workbook
    said about it elsewhere. The digest goes back to the model for a few replies; one line of it stays in OPENED SO FAR for the whole survey."""
    if line is None:
        return {"node": "open", "line": "", "did": "", "gate": "no such line in STATE: ignored", "seen": ""}
    from . import findings as FD
    line.looked += 1
    if not line.tab:
        text = f"{line.name}: no tab. " + ("elsewhere in the workbook: " + "; ".join(f"{h.get('location')}: {str(h.get('text') or '')[:80]}" for h in line.hits[:5]) if line.hits else "nothing elsewhere in the workbook")
        survey.seen.append("OPEN " + text)
        survey.opened[line.name] = text[:200]
        return {"node": "open", "line": line.name, "did": why[:60], "gate": "no tab: " + (f"{len(line.hits)} hit(s) elsewhere" if line.hits else "nothing elsewhere"), "seen": ""}
    text, _ = FD._account_digest(source, line.tab)
    survey.seen.append("OPEN " + (text or f"{line.tab}: nothing to show"))
    survey.opened[line.name] = FD.glance(source, line.tab) or "nothing to show"
    return {"node": "open", "line": line.name, "did": why[:60], "gate": "opened " + line.tab, "seen": survey.opened[line.name][:140]}


def _publish_insights(source: Any, survey: Survey) -> None:
    """What the model understood about a line goes on the session, by the line's tab, for the writer to be shown (a writer that writes as the buyer's
    adviser) and for step 4. It is a reading to look from, not evidence: nothing in it is a ref."""
    try:
        source.survey_insights = {x.tab: list(x.insight) for x in survey.lines if x.tab and x.insight}
    except Exception:                                                        # noqa: BLE001 -- a session that takes no attribute simply does not carry them
        pass


def _do_note(line: Optional[Line], note: str) -> Dict[str, Any]:
    if line is None or not note:
        return {"node": "note", "line": line.name if line else "", "did": "", "gate": "no line or no words: ignored", "seen": ""}
    line.looked += 1
    if len(line.insight) >= MAX_INSIGHTS_PER_LINE:
        line.insight.pop(0)
    line.insight.append(note[:260])
    return {"node": "note", "line": line.name, "did": note[:90], "gate": "noted on the line", "seen": note[:140]}


def supervise(source: Any, router: Any, *, role: str = "escalation", max_steps: int = 32, progress: Any = None) -> Survey:
    """The free pass first (inventory, locate, support), then a model reads the state and chooses the steps until it says done, the replies are used
    up (max_steps counts replies; each carries up to six steps), or its replies cannot be read twice in a row. After each step the state checks what
    it was asked (a line that exists, a word not searched on the line before, only ids it was shown) and puts the result in the state and on the
    trail, where the model sees it at the next reply. Two gates: `done` is sent back (at most twice) while one of the largest lines has had no step
    and no note, and a hit the model does not judge in the reply after it was shown is dropped. A reply is one model call: the state is a few
    thousand tokens in, the steps a few hundred out."""
    from . import findings as FD
    survey = run_survey(source)
    if survey.stopped:
        return survey
    role = role if role in getattr(router, "roles", ()) else "primary"
    glances = {x.tab: FD.glance(source, x.tab) for x in survey.lines if _active(x) and x.tab}
    glances = {k: v for k, v in glances.items() if v}
    unreadable = 0
    for _ in range(max(1, int(max_steps))):
        try:
            reply = router.call_as(role, SUPERVISOR_SYSTEM, _state_text(survey, max_steps - survey.model_calls, glances), 1200, "survey")
        except Exception as exc:                                            # noqa: BLE001 -- a budget that ran out or a model that did not answer ends the survey, not the run
            survey.error = f"{type(exc).__name__}: {str(exc)[:160]}"
            break
        survey.model_calls += 1
        actions = _parse_actions((reply or {}).get("content"))
        if actions is None:
            unreadable += 1
            survey.trail.append({"step": survey.steps, "node": "model", "line": "", "did": "a reply that is not made of search, open, keep, read, note, done", "gate": "ignored"})
            if unreadable >= 2:
                survey.error = "the model's reply could not be read twice in a row"
                break
            continue
        unreadable = 0
        shown_before = set(survey.to_judge)                             # what the model could see when it wrote this reply
        finished = False
        for action in actions:
            kind, why = str(action["action"]).lower(), _clean(action.get("why"))
            if kind == "done":
                late = _unlooked_material(survey)
                if late and survey.refused_done < MAX_REFUSALS and survey.model_calls < max_steps:
                    survey.refused_done += 1
                    survey.trail.append({"step": survey.steps, "node": "done", "line": "", "did": why[:80],
                                         "gate": "sent back: " + ", ".join(x.name for x in late) + " (large lines nobody has looked at or noted)"})
                    continue
                survey.trail.append({"step": survey.steps, "node": "done", "line": "", "did": why[:80], "gate": "the model is satisfied"})
                finished = True
                break
            survey.steps += 1
            name = _clean(action.get("line"))
            line = _line_named(survey, name) if name else None
            if kind == "read":
                try:
                    row = int(action.get("row") or 0)
                except (TypeError, ValueError):
                    row = 0
                event = _do_read(source, _clean(action.get("sheet")), row, why) if _clean(action.get("sheet")) and row >= 1 else \
                    {"node": "read", "line": "", "did": "no sheet or row", "gate": "ignored", "seen": ""}
                if event.get("seen"):
                    survey.seen.append(f"READ {event['did']}: {event['seen']}")
            elif kind == "open":
                event = _do_open(source, survey, line, why) if line is not None else {"node": "open", "line": name, "did": "", "gate": "no such line in STATE: ignored", "seen": ""}
            elif kind == "note":
                event = _do_note(line, _clean(action.get("note") or action.get("why")))
                _publish_insights(source, survey)
            elif kind == "keep":
                ids = action.get("hits") if isinstance(action.get("hits"), list) else []
                event = _do_keep(source, survey, line, ids, why, shown_before)
            else:
                query = _clean(action.get("query"))[:80]
                if name and line is None:
                    event = {"node": "search", "line": name, "did": query, "gate": "no such line in STATE: ignored", "seen": ""}
                elif not query:
                    event = {"node": "search", "line": name, "did": "", "gate": "no query: ignored", "seen": ""}
                else:
                    event = _do_search(source, survey, line, query, why)
            survey.trail.append({"step": survey.steps, **event})
        survey.to_judge = [i for i in survey.to_judge if i not in shown_before]      # what was shown and not judged is dropped; this reply's own hits are for the next
        if progress is not None:
            progress(survey.model_calls, max_steps, (survey.trail[-1].get("line") or survey.trail[-1]["node"]) if survey.trail else "")
        if finished:
            break
    return survey
