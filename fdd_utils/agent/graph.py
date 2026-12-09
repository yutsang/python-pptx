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

from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence, Tuple

NODE_INVENTORY, NODE_LOCATE, NODE_SUPPORT = "inventory", "locate", "support"

# The state lives in state.py since 2026-12-05 (one state for steps 2, 3 and 4). Line and Survey are its LineState and BookState under the names this
# module and its callers always used, so a graph.Line is a state.LineState and a graph.Survey is the whole book's state.
from .state import ALONE, LOCATED, NEAR, NEW, SKIPPED, SUPPORTED, THIN  # noqa: E402,F401  (re-exported)
from .state import BookState as Survey  # noqa: E402
from .state import LineState as Line  # noqa: E402

MAX_LOCATE_ATTEMPTS = 2    # the name, then the names it goes by
MAX_ALIASES = 4
NOT_FOUND = "Not Found"


@dataclass
class Gate:
    ok: bool
    goto: str          # "next": go on | "again": the same node once more | "person": leave it to a person
    why: str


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


def _salvage(text: str) -> List[Any]:
    """The steps of a reply whose JSON does not hold together: every {"action": ...} object in it that reads on its own, in order. 2026-12-06,
    the first real runs with agent.explore: replies were cut (at a role's max_output of 1500) when the model began to write its findings, and one
    could not be read although it held a whole finding before the cut; a step whose own JSON is broken (a figure written as an expression, an
    unescaped quote) is skipped and the steps after it are kept."""
    import json
    import re
    decoder = json.JSONDecoder()
    items: List[Any] = []
    end = 0
    for m in re.finditer(r'\{\s*"action"\s*:', text):
        if m.start() < end:                                                  # inside a step already read
            continue
        try:
            obj, stop = decoder.raw_decode(text, m.start())
        except ValueError:
            continue
        items.append(obj)
        end = stop
    return items


def _read_reply(text: str, allowed: Tuple[str, ...] = ACTIONS, limit: int = MAX_ACTIONS_PER_REPLY, repair: bool = False) -> Tuple[Optional[List[Dict[str, Any]]], str]:
    """(the steps of a reply, what was wrong with it): "" when it read whole, "cut" when only the steps before a cut were read (_salvage), "unreadable"
    when nothing in it is a step. A model's thinking written into the answer (<think>...</think>) is left out first: its braces would be taken for
    the reply's."""
    items, note = _reply_items(text, repair)
    if items is None:
        return None, "unreadable"
    steps = [x for x in items if isinstance(x, dict) and str(x.get("action") or "").lower() in allowed][:limit]
    return (steps, note) if steps else (None, "unreadable")


def _json_numbers(text: str) -> str:
    """A number written with thousands separators where JSON wants a number ('"value": 8,426.1,') without them. 2026-12-07, the seventh run: a
    whole reply of three findings was read as cut off for one such value, and the model was told to write less."""
    import re
    return re.sub(r'(:\s*-?)(\d{1,3}(?:,\d{3})+(?:\.\d+)?)(?=\s*[,}\]\n])', lambda m: m.group(1) + m.group(2).replace(",", ""), text)


def _reply_items(text: str, repair: bool = False) -> Tuple[Optional[List[Any]], str]:
    """Every item of a reply, whatever its action, and "" or "cut" as _read_reply says; None when nothing in it is read. Step 4 says what it did
    not take (2026-12-06, the sixth run: no finding, and replies whose steps were set aside without a word)."""
    import json
    import re
    text = re.sub(r"<think>.*?(</think>|$)", "", str(text or ""), flags=re.S)
    data: Any = None
    for pattern in (r"\{.*\}", r"\[.*\]"):
        m = re.search(pattern, text, re.S)
        if not m:
            continue
        try:
            data = json.loads(m.group(0))
        except ValueError:
            if not repair:
                continue
            try:                                    # with agent.explore: numbers written with thousands separators
                data = json.loads(_json_numbers(m.group(0)))
            except ValueError:
                continue
        break
    note = ""
    if data is None:
        salvaged = _salvage(text)
        data, note = (salvaged, "cut") if salvaged else (None, "")
    if isinstance(data, dict):
        return (data.get("actions") if isinstance(data.get("actions"), list) else [data]), note
    if isinstance(data, list):
        return data, note
    return None, "unreadable"


def _parse_actions(text: str, allowed: Tuple[str, ...] = ACTIONS, limit: int = MAX_ACTIONS_PER_REPLY) -> Optional[List[Dict[str, Any]]]:
    """The steps of a reply: {"actions": [...]}, a bare list, or one step as an object. None when nothing in it is a step (_read_reply)."""
    return _read_reply(text, allowed, limit)[0]


def _reply_problem(reply: Any, note: str, ceiling: int) -> str:
    """What the model is told, and the trail keeps, about a reply that was cut or could not be read: its length, its tokens against the ceiling,
    how it began and ended (2026-12-06: the first real run kept nothing of the replies it could not read)."""
    text = str((reply or {}).get("content") or "")
    ceiling = int((reply or {}).get("ceiling") or ceiling)                 # what the router allowed (a role's max_output can be lower than the ask)
    tokens = (reply or {}).get("completion_tokens")
    size = f"{len(text)} characters" + (f", {tokens} of {ceiling} tokens" if tokens is not None else f" (ceiling {ceiling} tokens)")
    head, tail = " ".join(text[:160].split()), " ".join(text[-120:].split())
    ended = text.rstrip().endswith(("}", "]", "```"))
    if note == "cut" and ended:
        # 2026-12-07, the seventh run: a whole reply, under its ceiling, was called cut for one value written 8,426.1
        return (f"your last reply was not valid JSON ({size}; it ended {tail!r}); only the steps that could be read were done. Write numbers "
                "without thousands separators and quote every text")
    if note == "cut":
        return f"your last reply was cut off ({size}); only the steps before the cut were done. Send fewer steps and shorter text"
    return (f"your last reply could not be read ({size}; it began {head!r} and ended {tail!r}). Reply with the JSON object only, fewer steps, "
            "shorter text")


def _parse_action(text: str) -> Optional[Dict[str, Any]]:
    """The first step of a reply (kept for what read one step at a time)."""
    steps = _parse_actions(text)
    return steps[0] if steps else None


def _line_named(survey: Survey, name: str) -> Optional[Line]:
    return survey.line(_clean(name))            # a row of STATE copied whole, or "BS 固定资产", finds the line too (state.name_candidates)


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
    if note[:260] in line.insight:                                         # 2026-12-06: the first real run noted the same words twice on a line
        return {"node": "note", "line": line.name, "did": note[:90], "gate": "already noted on the line", "seen": ""}
    if len(line.insight) >= MAX_INSIGHTS_PER_LINE:
        line.insight.pop(0)
    line.insight.append(note[:260])
    return {"node": "note", "line": line.name, "did": note[:90], "gate": "noted on the line", "seen": note[:140]}


def supervise(source: Any, router: Any, *, role: str = "escalation", max_steps: int = 32, progress: Any = None, explore: bool = False,
              on_step: Any = None) -> Survey:
    """The free pass first (inventory, locate, support), then a model reads the state and chooses the steps until it says done, the replies are used
    up (max_steps counts replies; each carries up to six steps), or its replies cannot be read twice in a row. After each step the state checks what
    it was asked (a line that exists, a word not searched on the line before, only ids it was shown) and puts the result in the state and on the
    trail, where the model sees it at the next reply. Two gates: `done` is sent back (at most twice) while one of the largest lines has had no step
    and no note, and a hit the model does not judge in the reply after it was shown is dropped. A reply is one model call: the state is a few
    thousand tokens in, the steps a few hundred out. With `explore` (agent.explore) the survey is explore_survey: the session's one state and the
    agent's own hands on the workbook."""
    if explore:
        return explore_survey(source, router, role=role, max_steps=max_steps, progress=progress, on_step=on_step)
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


# -- agent.explore: the survey with the agent's own hands on the workbook (PLAN_agent_state.md S4) ----------------------------

#: the policy every exploring prompt carries (PLAN §2.3); findings.py shows it too
BASIS_POLICY = (
    "BASIS. The headline figure of a line is the indicative adjusted one (示意性调整后 / Indicative adjusted), unless the tab has no such stage. A supporting\n"
    "range may be on another basis (management accounts, audited, another date, another unit, another sheet): that is normal, not an error. Bind it all the\n"
    "same and say what it is; Python tells you whether it ties to the adjusted balance, differs by the adjustment (bridged), or differs. A range that\n"
    "differs can still be used, but the writer must state its basis and may not present it as the make-up of the adjusted balance.\n"
)

#: the ceiling of a survey reply with agent.explore: 1500 (as the old survey's 1200) and a reply of six steps with their reasons, or a model that
#: thinks inside its answer, can be cut off (2026-12-06, the first real run); a reply is billed for what it writes, not for the ceiling
EXPLORE_REPLY_TOKENS = 3000

EXPLORE_SYSTEM = (
    "You supervise a buy-side financial due diligence survey of ONE workbook, before the paragraphs of the report are written. You have the workbook open:\n"
    "you find where each line's figures are, and the ranges that explain them, and you bind them to the line. You never type a figure: you point at a\n"
    "place, Python reads the cells.\n"
    "STATE lists every line of the Financials: its balance (万元), its tab, its HEADLINE (the range Python reads it from, its stage, and whether it was\n"
    "confirmed), its SUPPORTS (bound ranges, each with how it ties), what you noted. MAP lists the visible sheets. LINE IN FOCUS gives the line you\n"
    "worked on last in full.\n" + BASIS_POLICY +
    "Each reply carries up to six steps, in order: {\"actions\": [ ... ]}. A step is ONE of:\n"
    "  grep     {\"action\": \"grep\", \"number\": \"1,234.5\", \"unit\": \"万元\"} or {\"action\": \"grep\", \"query\": \"账龄\"}, optionally \"sheet\": where a figure or a word\n"
    "           is in the workbook (not the Financials). A number hit says its cell, its row label, and the STAGE and period of its column.\n"
    "  stages   {\"action\": \"stages\", \"sheet\": \"...\"}: which columns of a sheet are which stage and which period.\n"
    "  read     {\"action\": \"read\", \"sheet\": \"...\", \"range\": \"T5:W40\"} or \"row\": n: the cells, every column.\n"
    "  bind     {\"action\": \"bind\", \"line\": \"<line>\", \"sheet\": \"...\", \"range\": \"B4:K20\", \"role\": \"support\" | \"headline\", \"kind\": \"breakdown\" | \"ageing\" |\n"
    "           \"movement\" | \"terms\" | \"list\" | \"other\", \"why\": \"...\"}: the whole table, with its header row and its label column. A support becomes evidence\n"
    "           the writer may cite. A headline other than the one in STATE is only proposed to a person.\n"
    "  lookup   {\"action\": \"lookup\", \"sheet\": \"...\", \"where\": {\"<column>\": \"<value>\", ...}, \"sum\": \"<column>\", \"by\": \"<column>\", \"line\": \"<line>\"}:\n"
    "           a long table no range can bind (one row per company, year and account, as a trial balance of a whole portfolio): the rows whose cells\n"
    "           hold every value (\"=value\" for the whole cell), the sum column totalled by the by column, and how it compares with the line. A column\n"
    "           is its letter or its header. A ledger repeats a parent account's amount in its sub-accounts: keep one level (a leaf flag, a code\n"
    "           length). Note what it shows: nothing is bound.\n"
    "  confirm  {\"action\": \"confirm\", \"line\": \"<line>\"}: you looked, and the HEADLINE in STATE is the right range.\n"
    "  unbind   {\"action\": \"unbind\", \"id\": \"B7\"}: take back a range you bound.\n"
    "  open     {\"action\": \"open\", \"line\": \"<line>\"}: Python's reading of the line's tab (balance by period, main lines, notes).\n"
    "  search / keep: words in text cells, then keep the hits that bear on a line (filed as notes), as before.\n"
    "  note     {\"action\": \"note\", \"line\": \"<line>\", \"note\": \"what you understood\"}   question {\"action\": \"question\", \"line\": \"<line>\", \"question\": \"...\"}\n"
    "  done     when another look would not change what the buyer is told. You may not finish while one of the largest lines has a headline nobody\n"
    "           confirmed.\n"
    "Spend steps where the money is: the large balances, debt, related parties, adjustments, a line whose tab is thin or that has no tab.\n"
    "Only what you bind, confirm, note or question is kept for the report; what grep, stages, read and open show you is gone after a few replies.\n"
    "Commit as you go: when a read shows you the right range, bind or confirm it in the same reply.\n"
    'Reply with exactly one JSON object: {"actions": [...]}.'
)
EXPLORE_ACTIONS = ("map", "grep", "stages", "read", "bind", "confirm", "unbind", "open", "search", "keep", "note", "question", "done", "lookup")
#: agent.harness (harness.py): the book's notes, recall over the session's own work, and the playbooks, as steps of the survey and of step 4
HARNESS_ACTIONS = ("remember", "forget", "recall", "playbook")
HARNESS_STEP_PART = {"remember": "notes", "forget": "notes", "recall": "recall", "playbook": "playbooks"}


def harness_actions(source: Any) -> Tuple[str, ...]:
    """The harness steps this session has on (none when agent.harness is off)."""
    from . import harness as H
    return tuple(a for a in HARNESS_ACTIONS if H.on(source, HARNESS_STEP_PART[a]))


def harness_addendum(source: Any) -> str:
    """What the survey and step 4 are told about the harness steps, and the playbooks by name; empty when the harness is off."""
    from . import harness as H
    from . import playbooks as P
    have = harness_actions(source)
    if not have and not H.on(source, "triage"):
        return ""
    text = "\nWorking habits (agent.harness), as steps like the others:\n"
    if H.on(source, "triage"):
        text += ("  Where to spend your replies: a headline whose tie Python shows as agreeing in every period needs no confirmation from you. The lines under TO ANSWER FOR\n"
                 "  are the ones Python could not settle (a headline that differs in a period, or was never compared; no tab found). Open the range, grep for what\n"
                 "  explains the gap, bind the range that does, note what you understood, ask what management must answer. You decide the order.\n")
    if "remember" in have:
        text += ("  remember {\"action\": \"remember\", \"text\": \"the ageing is in T5:W20 of the AR tab, in 千元\", \"scope\": \"<line>\"}: a lead about this workbook "
                 f"for yourself ({H.MAX_NOTE_CHARS} characters; {H.MAX_NOTES_CHARS:,} in all). BOOK NOTES shows them in every reply, in the chat and in step 4. The report does not\n"
                 "           show them and a figure in one must be read again before it is used. A note is what the workbook shows (where, in what unit, what ties to what),\n"
                 "           never a plan or where you are in the work: 'confirmed, next check X' is refused. A note over the cap is refused: forget or merge first.\n"
                 "  forget   {\"action\": \"forget\", \"id\": \"M2\"}\n")
    if "recall" in have:
        text += "  recall   {\"action\": \"recall\", \"query\": \"账龄\"}: your own earlier work in this session that holds the words (notes, findings, steps, chat turns).\n"
    if "playbook" in have and P.names():
        text += ("  playbook {\"action\": \"playbook\", \"name\": \"<name>\"}: how a person reads this kind of tab; read it before you read a tab of that kind.\n"
                 "           PLAYBOOKS:\n" + P.index() + "\n")
    return text


def harness_state_text(source: Any, survey: Any) -> str:
    """BOOK NOTES for the state of a survey reply, and a pointer to a playbook for the line in focus; empty when there is nothing to show."""
    from . import harness as H
    if not H.on(source, "notes"):
        return ""
    text = H.BookNotes(survey.notes).render()
    return ("\n\n" + text) if text else ""


def harness_step(source: Any, survey: Any, action: Dict[str, Any], by: str, sink: Optional[List[str]] = None) -> Dict[str, Any]:
    """One remember, forget, recall or playbook step: {"node","line","did","gate","seen"} as the other steps return it. What recall and playbook
    show goes to the next state (survey.seen); a step refused starts its gate with "ignored" (it adds nothing, so a stall can be told)."""
    from . import harness as H
    kind = str(action["action"]).lower()
    args = {"remember": {"text": action.get("text") or action.get("note"), "scope": action.get("scope") or action.get("line")},
            "forget": {"id": action.get("id")}, "recall": {"query": action.get("query")}, "playbook": {"name": action.get("name")}}[kind]
    provider = getattr(source, "history_source", None)
    out = H.run(source, kind, args, history=provider() if callable(provider) else None, by=by, book=survey)
    text = str(out.get("text") or "")
    if kind in ("recall", "playbook") and out.get("ok"):
        (survey.seen if sink is None else sink).append(text)               # step 4 keeps what it saw in its own list
    did = str(args.get("text") or args.get("id") or args.get("query") or args.get("name") or "")[:90]
    return {"node": kind, "line": _clean(args.get("scope")) if kind == "remember" else "", "did": did,
            "gate": ("" if out.get("ok") else "ignored: ") + text.split("\n", 1)[0][:200], "seen": text[:300] if kind in ("recall", "playbook") else ""}


def playbook_hint(source: Any, tab: str) -> str:
    """After a tab is opened: the playbook that matches it, by name, so the agent can ask for it (progressive disclosure: the body is not sent)."""
    from . import harness as H
    from . import playbooks as P
    if not H.on(source, "playbooks") or not tab:
        return ""
    books = P.for_account(tab)[:1]
    return f"A PLAYBOOK applies to {tab}: {books[0].name}. Ask for it with the playbook step before you read the tab." if books else ""


def _binding_text(b: Any) -> str:
    return f"{b.id} {b.sheet}!{b.range} {b.stage or 'no stage'} [{b.status}{', ' + b.tie_summary() if b.tie_summary() else ''}]"


def _to_answer_for(survey: Survey, steps_left: int, triage: bool = False) -> str:
    """What the done gate will ask for, said before it is asked, and at the last replies what is lost if nothing is committed. 2026-12-06, the first
    real run: 32 replies and about a hundred steps of grep, read and open, and not one range bound, headline confirmed, note or question kept."""
    late = _unconfirmed_material(survey, triage)
    if triage:
        text = ("\n\nTO ANSWER FOR BEFORE done (where Python's own reading does not settle the line; a headline that ties in every period needs nothing from you): "
                + "; ".join(f"{x.name} ({_unsettled_why(survey, x)})" for x in late)) if late else ""
    else:
        text = ("\n\nTO ANSWER FOR BEFORE done (large lines whose headline nobody confirmed, or with no tab and no look): " + ", ".join(x.name for x in late)) if late else ""
    if steps_left <= 3:
        text += ("\nTHE LAST REPLIES: what you grepped and read is not kept. Confirm or bind for the lines above, note what you understood, ask what "
                 "management must answer, then done.")
    return text


#: with agent.explore, replies in a row that did nothing new (every step a repeat, a note or question already kept, a refusal of a done) that end
#: the survey and step 4 (2026-12-06: the fifth run's last replies repeated one step ten times running)
STALLED_REPLIES = 2


def _step_key(action: Dict[str, Any]) -> str:
    """A step as what it asks for, whatever the model said about why: two steps with the same key show the same thing."""
    import json
    return json.dumps({str(k): (" ".join(str(v).split()).casefold() if isinstance(v, str) else v) for k, v in action.items()
                       if k not in ("why", "note", "question")}, sort_keys=True, ensure_ascii=False, default=str)


def _explore_state_text(survey: Survey, steps_left: int, glances: Dict[str, str], focus: str, repeated: Sequence[str] = (), extra: str = "",
                        triage: bool = False) -> str:
    rows = []
    for x in survey.lines:
        if not _active(x):
            continue
        value = "" if x.value is None else f"{x.value / 10000:,.1f}"
        head = survey.headline_of(x)
        supports = [survey.bindings[i] for i in x.supports if i in survey.bindings]
        rows.append(f"{x.statement} | {x.name} | {value} | tab: {x.tab or '-'}"
                    + (f" | headline: {head.sheet}!{head.range} {head.stage or ''} ({'confirmed by ' + x.confirmed if x.confirmed else 'NOT CONFIRMED'})" if head else " | no headline")
                    + (f" | supports: {', '.join(f'{b.id} {b.tie_summary()}' for b in supports)}" if supports else "")
                    + (f" | glance: {glances[x.tab]}" if x.tab in glances else "")
                    + (f" | noted: {' / '.join(x.insight)[:160]}" if x.insight else "")
                    + (f" | missing: {x.gaps[0][:80]}" if x.gaps else ""))
    sheets = [f"{m['sheet']} | {m['kind'] or '-'} | {m['status']} | blocks {m['blocks']} | numbers {m['numbers']}" + (f" | lines: {', '.join(m['lines'])[:60]}" if m.get("lines") else "")
              for m in survey.map]
    line = survey.line(focus) if focus else None
    focus_text = ""
    if line is not None:
        bound = survey.bindings_of(line.name, live=False)
        focus_text = (f"\n\nLINE IN FOCUS: {line.name} ({line.statement}, tab {line.tab or '-'}, {line.status})\n"
                      + "\n".join(f"  {_binding_text(b)} {b.role} by {b.located_by}" + (f" - {b.note}" if b.note else "")
                                  + "".join(f"\n      {p}: {t.get('status')}" + (f", gap {t.get('gap'):,.0f}" if t.get("gap") else "") for p, t in b.ties.items())
                                  for b in bound)
                      + (f"\n  noted: {' / '.join(line.insight)}" if line.insight else "") + (f"\n  questions: {' / '.join(line.questions)}" if line.questions else "")
                      + (f"\n  missing: {'; '.join(line.gaps)}" if line.gaps else ""))
    recent = [t for t in survey.trail if t.get("node") not in (NODE_INVENTORY, NODE_LOCATE, NODE_SUPPORT)][-14:]
    seen = [f"step {t['step']} {t['node']} {t.get('line') or ''} {str(t.get('did') or '')[:60]}: {str(t.get('gate') or '')[:420 if t['node'] == 'model' else 160]}"
            for t in recent]
    judge = ""
    if survey.to_judge:
        judge = ("\n\nHITS TO JUDGE (keep the ids that bear on the line each was found for):\n"
                 + "\n".join(f"{i} | for {survey.pool[i].get('line') or '-'} | {survey.pool[i].get('location')} | {str(survey.pool[i].get('text') or '')[:110]}" for i in survey.to_judge))
    shown = ("\n\nWHAT THE LAST STEPS SHOWED:\n" + "\n\n".join(survey.seen[-4:])) if survey.seen else ""
    return ("STATE (statement | line | balance 万元 | tab | headline | supports | glance):\n" + "\n".join(rows)
            + "\n\nMAP (sheet | kind | read for | blocks | numbers):\n" + "\n".join(sheets) + focus_text + extra
            + _to_answer_for(survey, steps_left, triage)
            + f"\n\nSTEPS LEFT: {steps_left}\n" + ("RECENT STEPS:\n" + "\n".join(seen) if seen else "RECENT STEPS: none yet") + shown + judge
            + (f"\n\nYOUR LAST REPLY REPEATED {len(repeated)} STEP(S) ALREADY DONE (not run again; they show nothing new): " + "; ".join(repeated)
               + ". Do something not done yet: another line, another sheet, bind, confirm, note, question or done." if repeated else ""))


def _settled(b: Any) -> bool:
    """A binding Python's own tie settles: it was compared in some period and agreed (ties or bridged) in every period it was compared."""
    states = [str(t.get("status")) for t in (getattr(b, "ties", None) or {}).values()]
    return bool(states) and all(x in ("ties", "bridged") for x in states)


def _unsettled_why(survey: Survey, x: Line) -> str:
    head = survey.headline_of(x)
    if head is None:
        return "no tab found" if not x.tab else "no headline range"
    states = sorted({str(t.get("status")) for t in (head.ties or {}).values()})
    return f"headline {head.sheet}!{head.range}: " + (", ".join(states) if states else "never compared with the Financials")


def _unconfirmed_material(survey: Survey, triage: bool = False) -> List[Line]:
    """The largest lines whose headline nobody confirmed (or, with no tab, that nobody looked at): the gate on `done` when exploring.

    With triage (agent.harness, 2026-12-09: the first real run spent eight replies confirming headlines that Python's own tie had settled, and the lines
    that did not tie got the replies that were left) the gate is on what Python could not settle: a headline that differs in some period or was never
    compared, wherever the line stands in size, and the large lines with no tab and no look. A headline that ties in every period is not asked of the agent."""
    active = sorted((x for x in survey.lines if _active(x) and x.value is not None), key=lambda x: abs(x.value or 0.0), reverse=True)
    if triage:
        out = [x for x in active if x.headline and not x.confirmed and not _settled(survey.headline_of(x))]
        out += [x for x in active[:MATERIAL_LINES] if not x.headline and not x.looked and not x.insight]
        return out[:MATERIAL_LINES]
    return [x for x in active[:MATERIAL_LINES] if (x.headline and not x.confirmed) or (not x.headline and not x.looked and not x.insight)]


def _tool_text(name: str, args: Dict[str, Any], result: Any) -> str:
    """What a tool showed, as the model reads it in the next reply."""
    if not result.ok:
        return f"{name.upper()} refused: {result.error.get('code')}: {result.error.get('message')}"
    d = result.data or {}
    if name == "grep":
        hits = d.get("hits") or []
        head = f"GREP {args.get('number') or args.get('query')!r}" + (f" ({args.get('unit')})" if args.get("unit") else "") + f": {d.get('total', 0)} hit(s)"
        return head + "".join(f"\n  {h['sheet']}!{h['cell']} {h.get('stage') or '-'} {h.get('period') or ''} row '{h.get('row_label', '')[:30]}' "
                              + (f"value {h.get('value')} (x{h.get('scale'):g})" if h["kind"] == "number" else f"'{str(h.get('text'))[:60]}'") + f" block {h.get('block')}"
                              for h in hits[:10])
    if name == "stages":
        return f"STAGES {d.get('sheet')}:" + "".join(f"\n  {b['header']}: " + "; ".join(f"{st} {','.join(c['letter'] + ' ' + c['period'] for c in b['columns'] if c['stage'] == st)}" for st in b["stages"])
                                                for b in d.get("blocks") or []) + ("" if d.get("blocks") else " no stage row")
    if name == "read":
        rows = d.get("rows") or []
        return f"READ {d.get('sheet')}!{d.get('range')} (columns {d.get('columns')}){' ' + d['cut'] if d.get('cut') else ''}:" + "".join(
            "\n  r{}: {}".format(r["row"], ", ".join(f"{k}={str(v)[:22]}" for k, v in r["cells"].items())[:300]) for r in rows[:30])
    if name == "bind":
        if d.get("confirmed"):
            return f"BIND {args.get('line')}: the range is the headline Python reads; confirmed"
        if d.get("ok") is False:
            return f"BIND {args.get('line')} {args.get('sheet')}!{args.get('range')} SENT BACK: {d.get('sent_back')}. " + _tool_text("stages", {}, SimpleResult(d.get("stages") or {}))
        b = d.get("binding") or {}
        return (f"BIND {b.get('line')} {b.get('sheet')}!{b.get('range')} as {b.get('role')}: {b.get('status')}, stage {b.get('stage') or 'not stated'}, "
                "ties: " + ", ".join(str(p) + " " + str(t.get("status")) for p, t in (b.get("ties") or {}).items()) + f", {len(d.get('facts') or [])} fact(s) filed"
                + (f"; {b.get('note')}" if b.get("note") else ""))
    if name == "map":
        return f"MAP: {len(d.get('sheets') or [])} visible sheets (they are in MAP), {d.get('hidden_sheets_not_read', 0)} hidden not read"
    if name == "lookup":
        total, tie = d.get("sum") or {}, d.get("tie") or {}
        return (f"LOOKUP {d.get('sheet')} (header row {d.get('header_row') or 'not found'}) where "
                + ", ".join(f"{k} ~ {v}" for k, v in (d.get("where") or {}).items()) + f": {d.get('matched', 0)} row(s)"
                + "".join(f"\n  {k} holds: " + "; ".join(f"{v} ({n})" for v, n in vals.items()) for k, vals in (d.get("distinct") or {}).items())
                + "".join(f"\n  no row: {k} holds e.g. " + "; ".join(str(v)[:30] for v in vals) for k, vals in (d.get("values") or {}).items())
                + (f"\n  sum of {total['column']}: {total['total']:,.2f} ({total['total_wan']:,.1f}万)" if total else "")
                + ("; by " + ", ".join(f"{k} {g['total']:,.2f} ({g['total_wan']:,.1f}万, {g['rows']} row(s))" for k, g in list(total["by"].items())[:12]) if total.get("by") else "")
                + (f"\n  line {tie['line']} at {tie['period']} {tie['balance_wan']:,.1f}万: {tie['against']} {tie['status']}"
                   + (f" (gap {tie['gap_wan']:,.1f}万)" if tie.get("gap_wan") else "") + (", opposite sign" if tie.get("sign") == "opposite" else "") if tie else "")
                + "".join("\n  r{}: {}".format(r["row"], ", ".join(f"{k}={str(v)[:24]}" for k, v in r["cells"].items())[:240]) for r in (d.get("rows") or [])[:LOOKUP_SHOWN])
                + (f"\n  ({d['cut']})" if d.get("cut") else ""))
    return f"{name.upper()}: " + str(d)[:200]


#: matched rows of a lookup the model is shown (the totals count every row)
LOOKUP_SHOWN = 8


class SimpleResult:
    def __init__(self, data: Dict[str, Any]):
        self.ok, self.data, self.error = True, data, None


def _explore_step(source: Any, survey: Survey, action: Dict[str, Any], shown_before: set) -> Dict[str, Any]:
    """One step of the exploring survey. The tools run through tools.call_tool (a refusal is a result the model reads); the rest is the state's."""
    from . import tools as T
    kind, why = str(action["action"]).lower(), _clean(action.get("why"))
    if kind in HARNESS_ACTIONS:
        return harness_step(source, survey, action, "survey")
    name = _clean(action.get("line"))
    line = _line_named(survey, name) if name else None
    if kind in ("map", "grep", "stages", "read", "bind", "unbind", "lookup"):
        args = {k: action[k] for k in {"map": (), "grep": ("query", "number", "unit", "sheet", "max_hits"), "stages": ("sheet",),
                                       "read": ("sheet", "range", "row", "around", "block"), "bind": ("line", "sheet", "range", "role", "kind", "why"),
                                       "unbind": ("id",), "lookup": ("sheet", "where", "sum", "by", "line")}[kind] if action.get(k) not in (None, "")}
        if "number" in args:
            args["number"] = str(args["number"])
        for k in ("row", "around", "block", "max_hits"):
            if k in args:
                try:
                    args[k] = int(args[k])
                except (TypeError, ValueError):
                    args.pop(k)
        result = T.call_tool(source, kind, args)
        text = _tool_text(kind, args, result)
        survey.seen.append(text)
        if line is not None:
            line.looked += 1
        gate = text.split("\n", 1)[0][:200]
        return {"node": kind, "line": line.name if line else name, "did": ", ".join(f"{k}={v}" for k, v in args.items() if k != "why")[:90] + (f" ({why[:40]})" if why else ""),
                "gate": gate, "seen": text[:300]}
    if kind == "confirm":
        if line is None or not line.headline:
            return {"node": "confirm", "line": name, "did": "", "gate": "no such line, or it has no headline to confirm: ignored", "seen": ""}
        if line.confirmed:
            return {"node": "confirm", "line": line.name, "did": why[:60], "gate": f"headline {line.headline} was confirmed already ({line.confirmed}): nothing new", "seen": ""}
        line.confirmed, line.looked = "agent", line.looked + 1
        return {"node": "confirm", "line": line.name, "did": why[:60], "gate": f"headline {line.headline} confirmed", "seen": ""}
    if kind == "question":
        q = _clean(action.get("question") or action.get("why"))
        if line is None or not q:
            return {"node": "question", "line": name, "did": "", "gate": "no line or no question: ignored", "seen": ""}
        if " ".join(q[:240].split()).casefold() in {" ".join(x.split()).casefold() for x in line.questions}:     # the fifth run asked one five times
            return {"node": "question", "line": line.name, "did": q[:90], "gate": "already asked on the line: nothing new", "seen": ""}
        line.questions.append(q[:240])
        line.looked += 1
        return {"node": "question", "line": line.name, "did": q[:90], "gate": "kept for management", "seen": ""}
    if kind == "open":
        if line is None:
            return {"node": "open", "line": name, "did": "", "gate": "no such line in STATE: ignored", "seen": ""}
        event = _do_open(source, survey, line, why)
        hint = playbook_hint(source, line.tab)
        if hint:
            survey.seen.append(hint)
        return event
    if kind == "note":
        event = _do_note(line, _clean(action.get("note") or action.get("why")))
        _publish_insights(source, survey)
        return event
    if kind == "keep":
        ids = action.get("hits") if isinstance(action.get("hits"), list) else []
        return _do_keep(source, survey, line, ids, why, shown_before)
    query = _clean(action.get("query"))[:80]
    if name and line is None:
        return {"node": "search", "line": name, "did": query, "gate": "no such line in STATE: ignored", "seen": ""}
    if not query:
        return {"node": "search", "line": name, "did": "", "gate": "no query: ignored", "seen": ""}
    return _do_search(source, survey, line, query, why)


def _log_survey(source: Any, survey: Any) -> None:
    """With agent.harness on: what the survey ended with, one line a binding in force (the line, the range, how the range ties to it), in the harness log, so
    that harness_report.py can print the bindings for a person to judge. A binding is a reading, and only a person can say it is the wrong one."""
    from . import harness as H
    if not H.parts_of(source):
        return
    try:
        live = [b for b in survey.bindings.values() if b.status in ("in_force", "proposed")]
        H.log_event(source, "survey", by="survey", lines=len(survey.lines), bindings=len(live), calls=survey.model_calls,
                    text=", ".join(f"{k} {v}" for k, v in sorted({s: sum(1 for b in live if b.status == s) for s in {b.status for b in live}}.items())))
        for b in live[:40]:
            ties = sorted({str(t.get("status")) for t in (b.ties or {}).values()})
            H.log_event(source, "binding", by=str(b.located_by), ok=b.status == "in_force", text=f"{b.line} <- {b.sheet}!{b.range} ({b.role})",
                        answer=", ".join(ties) or "no tie", how=b.status)
        # the lines Python's own tie did not settle, and what the agent did about each: the first real run confirmed the ones that tied and left these
        for x in survey.lines:
            head = survey.headline_of(x)
            if not _active(x) or x.value is None or (head is not None and _settled(head)):
                continue
            steps = sum(1 for t in survey.trail if t.get("line") == x.name and t.get("phase") in ("survey", "bind"))
            mine = sum(1 for b in survey.bindings_of(x.name, live=False) if b.located_by != "python")
            H.log_event(source, "unsettled", by="survey", ok=bool(steps or x.insight or x.questions or mine), text=x.name, answer=_unsettled_why(survey, x),
                        steps=steps, understood=len(x.insight), questions=len(x.questions), bound=mine)
    except Exception:                                                        # noqa: BLE001 -- a log line is no reason to lose a survey
        pass


def explore_survey(source: Any, router: Any, *, role: str = "escalation", max_steps: int = 32, progress: Any = None,
                   on_step: Any = None) -> Survey:
    """The survey with agent.explore on: it works on the session's one state (Python's reading and its bindings, state.attach), with grep, stages,
    read, bind, confirm, unbind as well as open, search, keep, note and question. Gates: everything the tools refuse comes back to the model as a
    result; `done` is sent back (MAX_REFUSALS times at most) while one of the eight largest lines has a headline nobody confirmed, or no tab and no
    step. max_steps counts this run's replies; a state that was explored before is carried on, not started again."""
    from . import findings as FD
    from . import state as S
    survey = S.attach(source)
    if survey.stopped:
        return survey
    survey.explored = True
    role = role if role in getattr(router, "roles", ()) else "primary"
    glances = {x.tab: FD.glance(source, x.tab) for x in survey.lines if _active(x) and x.tab}
    glances = {k: v for k, v in glances.items() if v}
    start, unreadable, refused = survey.model_calls, 0, 0
    from . import harness as H
    triage = H.on(source, "triage")
    focus = ""
    # 2026-12-06, the fourth real run: the survey grepped the same number on the same sheet four times running, and the same name on the same sheet
    # five times. A step asked for again (the same tool, the same arguments, whatever the reason given) is not run again; the model is told, and the
    # next state ends with what its last reply repeated.
    done_steps: Dict[str, int] = {}
    repeated: List[str] = []
    stalled = 0
    # the notes and questions are read by the writer and by a person: in the book's language (the fourth run noted a Chinese book in English)
    write_in = f"WRITE NOTES AND QUESTIONS IN {'简体中文' if str(getattr(source, 'language', '') or '') in ('Chi', 'Chn') else 'English'}.\n\n"
    allowed = EXPLORE_ACTIONS + harness_actions(source)
    system = EXPLORE_SYSTEM + harness_addendum(source)
    while survey.model_calls - start < max(1, int(max_steps)):
        left = max_steps - (survey.model_calls - start)
        try:
            reply = router.call_as(role, system, write_in + _explore_state_text(survey, left, glances, focus, repeated, harness_state_text(source, survey), triage), EXPLORE_REPLY_TOKENS, "survey")
        except Exception as exc:                                            # noqa: BLE001 -- a budget that ran out or a model that did not answer ends the survey, not the run
            survey.error = f"{type(exc).__name__}: {str(exc)[:160]}"
            break
        survey.model_calls += 1
        actions, note = _read_reply((reply or {}).get("content"), allowed, repair=True)
        if note:                                                            # the model reads it in its next state (the recent trail)
            survey.trail.append({"step": survey.steps, "phase": "survey", "node": "model", "line": "",
                                 "did": "a reply cut off" if note == "cut" else "a reply with no step in it", "gate": _reply_problem(reply, note, EXPLORE_REPLY_TOKENS),
                                 "raw": str((reply or {}).get("content") or "")[:8000]})
        if actions is None:
            unreadable += 1
            if unreadable >= 2:
                survey.error = "the model's reply could not be read twice in a row"
                break
            continue
        unreadable = 0
        shown_before = set(survey.to_judge)
        finished = False
        repeated, fresh = [], 0
        for action in actions:
            kind = str(action["action"]).lower()
            key = _step_key(action) if kind not in ("done", "note", "question", "keep", "remember", "forget") else ""
            if key and key in done_steps:
                survey.steps += 1
                did = ", ".join(f"{k}={v}" for k, v in action.items() if k not in ("action", "why"))[:90]
                event = {"node": kind, "line": _clean(action.get("line")), "did": f"{did} (as step {done_steps[key]})", "gate": "a repeat, not run again: nothing new"}
                repeated.append(f"{kind} {did}")
                survey.trail.append({"step": survey.steps, "phase": "survey", **event})
                continue
            if str(action["action"]).lower() == "done":
                late = _unconfirmed_material(survey, triage)
                if late and refused < MAX_REFUSALS and survey.model_calls - start < max_steps:
                    refused += 1
                    survey.refused_done += 1
                    event = {"node": "done", "line": "", "did": _clean(action.get("why"))[:80],
                             "gate": "sent back: " + ", ".join(x.name for x in late) + (" (Python's reading does not settle them)" if triage else " (large lines whose headline nobody confirmed, or with no tab and no look)")}
                else:
                    event = {"node": "done", "line": "", "did": _clean(action.get("why"))[:80], "gate": "the model is satisfied"}
                    finished = True
                fresh += 1                                  # a done is a decision; the gate on it has its own limit (MAX_REFUSALS)
            else:
                survey.steps += 1
                event = _explore_step(source, survey, action, shown_before)
                focus = event.get("line") or focus
                if key:
                    done_steps[key] = survey.steps
                gate = str(event.get("gate") or "")
                fresh += int(not any(w in gate for w in ("already", "nothing new", "ignored")))
            survey.trail.append({"step": survey.steps, "phase": "survey", **event})
            if on_step is not None:
                on_step({"kind": event["node"], "text": f"{event['node']} {event.get('line') or ''} {str(event.get('did') or '')[:50]}: {str(event.get('gate') or '')[:80]}".strip()})
            if finished:
                break
        survey.to_judge = [i for i in survey.to_judge if i not in shown_before]
        if progress is not None:
            progress(survey.model_calls - start, max_steps, focus)
        if finished:
            break
        # 2026-12-06, the fifth run: the last replies opened one line ten times running, or noted and asked the same thing over and over. Two
        # replies in a row that did nothing new end the survey; what it kept stays.
        stalled = stalled + 1 if not fresh else 0
        if stalled >= STALLED_REPLIES:
            survey.trail.append({"step": survey.steps, "phase": "survey", "node": "stop", "line": "", "did": "",
                                 "gate": f"stopped: {stalled} replies in a row did nothing new"})
            break
    _publish_insights(source, survey)
    _log_survey(source, survey)
    return survey
