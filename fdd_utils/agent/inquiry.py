"""agent.investigate_refusals: the agent looks into the sentences the verifier refused, with its own hands, before they go back to the writer (2026-12-12).

Until now a refused sentence went back with the checker's message, or, on the last refusal, to a one-shot reader (controller._adjudicate for a
sentence the checker misread, grading for one a fact may contradict) who saw only what Python had put in the prompt. The owner's direction (2026-12-12:
the agent runs on a model that costs next to nothing, and should find its own answers instead of being fenced in) is that the agent looks: it greps the
workbook for the figure, reads the range round it, binds a range as a support, over a few replies, and then says what it found. Four rounds of
patching the checker's patterns against a reviewer's counterexamples did not converge; the checker flags, the agent investigates, Python holds.

What the agent is free to do: choose where to look and how often (up to agent.inquiry_rounds replies, six steps each), with the hands of the survey
(map, grep, stages, read, lookup), the account's own lookups (search_notes, get_account_components, ...) and bind for a SUPPORT.

What Python holds, unchanged from the one-shot readers (the agent never types a number that becomes evidence: it points at a place, Python reads it):
  readings   a sentence refused for how its prose was read: the figure-by-figure reading must match the cited facts (claims.check_reading)
  verdicts   "a fact contradicts it": the fact is a fact of this account, of a period the sentence writes, and the sentence writes no figure equal to
             it (grading.apply); "not contradicted" leaves the sentence orange, never green
  found      "the workbook backs it here": the refs must be facts the agent's own bind filed on this account during this inquiry (basis
             located_support); the writer is told to cite them and the verifier decides, as for any sentence
An answer that does not hold changes nothing. A headline is never bound here (the agent proposes, a person decides).
"""
from __future__ import annotations

from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..ai import claims as cl

MAX_PICKED = 8
MAX_ACTIONS = 6
#: the reads of the survey, and bind for a support
HANDS = ("map", "grep", "stages", "read", "lookup", "bind")
#: the account's own read-only lookups (the writer's research tools, controller.RESEARCH_TOOLS)
LOOKUPS = ("search_notes", "get_account_components", "adjustment_evidence", "cross_account_evidence", "read_source_block")
RESULT_CHARS = 2600
MAX_REFS_SHOWN = 14
SEEN_CHARS = 9000                     # what the earlier replies' results may take of the next prompt, newest kept

SYSTEM = (
    "A rule-based checker refused sentences of a financial due diligence report. You look into them as a careful senior would, with the workbook\n"
    "open: where is the figure, which period and line is it under, is there a note or a schedule that backs the sentence, or a fact that says\n"
    "otherwise. The checker flags; you decide; Python then holds what you say to the evidence, and what it cannot hold changes nothing.\n"
    "Each reply is ONE JSON object, either hands or the answer.\n"
    'Hands: {"actions": [ ... up to six, in order ... ]}. A step is ONE of:\n'
    '  {"action": "grep", "number": "1,234.5", "unit": "yuan|千元|万元"}     a figure as you saw it, tried in each unit; or {"action": "grep", "query": "words"}\n'
    '  {"action": "read", "sheet": "<sheet>", "range": "T5:W40"} or {"action": "read", "sheet": "<sheet>", "row": <n>, "around": 8}\n'
    '  {"action": "stages", "sheet": "<sheet>"}      which stage (audited, management, adjusted) and period each column of a sheet is\n'
    '  {"action": "map"}      every visible sheet     {"action": "lookup", "sheet": "...", "where": {"B": "<company>"}, "sum": "M", "by": "A"}\n'
    '  {"action": "bind", "sheet": "<sheet>", "range": "A5:E30", "kind": "breakdown|ageing|movement|terms|list|other", "why": "..."}\n'
    "      binds the range to this account's Financials line as a SUPPORT: Python reads it, says how it ties to the balance, and files its figures as\n"
    "      facts the writer may cite (their refs come back in the result). Bind the whole table with its header and labels.\n"
    '  {"action": "search_notes", "query": "ONE word"} | {"action": "get_account_components", "period": "..."} | {"action": "adjustment_evidence"} |\n'
    '  {"action": "cross_account_evidence"} | {"action": "read_source_block", "sheet": "...", "row": <n>}\n'
    "The answer, when you have looked enough (or are told this is your last reply):\n"
    '  {"readings": [...], "verdicts": [...], "found": [...]}     each sentence is answered in the list its heading says; a list may be empty.\n'
    "What each list holds:\n"
    "  readings (for a sentence 'ANSWER IN readings': the checker may have misread how it is built): for every amount it writes, in order, give\n"
    '    {"index": n, "figures": [{"written": "142.7万元", "ref": "<the cited ref that amount is>", "under_period": "<the period words the sentence writes for\n'
    '    it, copied>", "under_line": "<the line words it writes it under, copied>", "role": "balance|part|subpart|rest|total|change|other", "of": ""}],\n'
    '    "faithful": true|false, "why": "..."}   faithful true when every figure is under the period and line of the fact it is; false (with why: what to\n'
    "    change) when the sentence says something its cited facts do not. Read what is written, not what was meant.\n"
    "  verdicts (for a sentence 'ANSWER IN verdicts'): {\"index\": n, \"contradicts\": true|false, \"ref\": \"<ref of the fact that contradicts>\", \"why\": \"...\"}\n"
    "    contradicts true only when a FACT of this account says otherwise (another figure for the same line and period, the opposite sign or direction,\n"
    "    another unit, period or party); a figure that no cited fact carries but that sits in a cell you found is NOT a contradiction (say 'found').\n"
    "    Be strict: a sentence that is only unproven, or worded differently from the notes, is not contradicted.\n"
    '  found (either kind): {"index": n, "refs": ["F31", ...], "why": "..."}   you bound a range that backs the sentence: its refs, which the\n'
    "    writer will be told to cite. Only refs your own bind returned in this inquiry count.\n"
    "Do not judge style or whether a figure matters. Look before you answer; do not answer from the checker's message alone."
)
LAST = "THIS IS YOUR LAST REPLY: give the answer now, in the answer form; steps are ignored."


def pick(outcome: Dict[str, Any]) -> List[int]:
    """The sentences worth looking into (at most MAX_PICKED): refused, and not only for what no reading can clear (claims.UNCLEARABLE: the answer is
    known before it is asked)."""
    out: List[int] = []
    for n, v in enumerate(outcome.get("verdicts") or []):
        if v.get("verdict") not in ("failed", "unverified"):
            continue
        codes = {f.get("code") for f in v.get("findings") or [] if f.get("severity") in ("failed", "review")}
        if codes and not codes <= cl.UNCLEARABLE:
            out.append(n)
    return out[:MAX_PICKED]


def split(outcome: Dict[str, Any], picked: Sequence[int]) -> Tuple[List[int], List[int]]:
    """(sentences answered in readings, in verdicts): readings for one refused only for how the prose was read (claims.JUDGEABLE), verdicts for the rest."""
    soft, grade = [], []
    for n in picked:
        codes = {f.get("code") for f in outcome["verdicts"][n].get("findings") or [] if f.get("severity") in ("failed", "review")}
        (soft if codes and codes <= cl.JUDGEABLE else grade).append(n)
    return soft, grade


def line_name(session: Any, account: str) -> str:
    """The Financials line of the account, for bind; '' when the account has no line in the book's state."""
    try:
        from . import state as S
        line = S.attach(session).line_of_tab(account)
        return line.name if line is not None else ""
    except Exception:                                                        # noqa: BLE001 -- no state: the agent can still read, and cannot bind
        return ""


#: the arguments each hand takes; a key of an action outside them and outside _NOT_ARGUMENTS is refused (unknown_args)
_HAND_ARGS = {"map": (), "grep": ("query", "number", "unit", "sheet", "max_hits"), "stages": ("sheet",), "read": ("sheet", "range", "row", "around", "block"),
              "lookup": ("sheet", "where", "sum", "by", "line"), "bind": ("sheet", "range", "kind", "why")}
#: the keys of an action that are no argument of the hand: the hand's name, a comment (the brief asks a bind for 'why'), and the role a bind is refused for (run_action)
_NOT_ARGUMENTS = ("action", "tool", "why", "role")


def unknown_args(kind: str, action: Dict[str, Any], takes: Any = None) -> List[str]:
    """The keys of an action its hand (or lookup, `takes`: its arguments) does not take, given a value. The third review of 7490578 (2026-12-20, P1): _args_for kept the arguments a
    hand takes and dropped the rest without a word, so grep with include_financials and read with max_cells ran as if neither had been asked, and the model read the result as an
    answer to what it asked. Such an action is refused, with the arguments the hand does take."""
    takes = tuple(takes if takes is not None else _HAND_ARGS.get(kind, ()))
    return sorted(k for k, v in action.items() if k not in takes and k not in _NOT_ARGUMENTS and v not in (None, ""))


#: the arguments of a hand that are whole numbers
_WHOLE = ("row", "around", "block", "max_hits")


def unreadable_args(kind: str, action: Dict[str, Any]) -> List[str]:
    """The whole-number arguments (row, around, block, max_hits) of an action its hand takes whose value is no whole number ("all", "the first"). The third feedback on 126e613
    (2026-12-21, Finding 6.2): _args_for dropped such an argument without a word, so grep with max_hits "all" ran as if none was asked and the model read the result as the answer
    to what it asked; unknown_args refused the arguments a hand does not take, and this is the same refusal for one it does take with a value that cannot be read."""
    bad = []
    for k in _HAND_ARGS.get(kind, ()):
        if k in _WHOLE and action.get(k) not in (None, ""):
            try:
                int(action[k])
            except (TypeError, ValueError):
                bad.append(k)
    return bad


def _args_for(kind: str, action: Dict[str, Any], line: str) -> Dict[str, Any]:
    keys = _HAND_ARGS[kind]
    args = {k: action[k] for k in keys if action.get(k) not in (None, "")}
    if "number" in args:
        args["number"] = str(args["number"])
    for k in _WHOLE:
        if k in args:
            try:
                args[k] = int(args[k])
            except (TypeError, ValueError):
                args.pop(k)                                                # run_action refuses these first (unreadable_args): kept for a caller that does not
    if kind == "bind":
        args["line"], args["role"] = line, "support"                       # always a support of this account's line: a headline is a person's
        if not line:
            args.pop("line")
    return args


def run_action(session: Any, account: str, action: Dict[str, Any], line: str, filed: List[str], out: Optional[Dict[str, Any]] = None) -> str:
    """One step of the agent's hands, as the text it reads next. A refusal is a result the agent reads. `filed` takes the refs a bind filed.
    `out`, when given (agent.adaptive_research), is filled with Python's reading of the result from the ToolResult itself, not from the text: ok, code, outcome
    (found / nothing_found / read / filed / refused / sent_back), hits, refs and whether the result was cut short."""
    from . import tools as T
    from .graph import _tool_text
    note = out if out is not None else {}
    kind = str(action.get("action") or action.get("tool") or "").strip().lower()
    if kind in HANDS:
        if kind == "bind" and str(action.get("role") or "support").lower() == "headline":
            note.update(ok=False, code="HEADLINE", outcome="refused")
            return "BIND refused: a headline is not changed here; bind a support"
        if kind == "bind" and str(action.get("role") or "support").strip().lower() != "support":
            # the third feedback on 126e613 (2026-12-21, Finding 6.2): the role of a bind was set to support whatever was written, so 'primary' ran as a support and was never said to be refused
            note.update(ok=False, code="BAD_ARGS", outcome="refused")
            return f"BIND refused: BAD_ARGS: a bind is always a support of this account's line; role '{str(action.get('role'))[:30]}' is not one it takes. Ask again without it"
        if kind == "bind" and not line:
            note.update(ok=False, code="NO_LINE", outcome="refused")
            return "BIND refused: this account has no Financials line in the book's state, so there is nothing to bind a support to"
        unknown = unknown_args(kind, action)
        if unknown:
            note.update(ok=False, code="BAD_ARGS", outcome="refused")
            return f"{kind.upper()} refused: BAD_ARGS: {kind} takes no {', '.join(unknown)}; it takes {', '.join(_HAND_ARGS[kind]) or 'nothing'}. Ask again without it"
        unreadable = unreadable_args(kind, action)
        if unreadable:
            note.update(ok=False, code="BAD_ARGS", outcome="refused")
            return f"{kind.upper()} refused: BAD_ARGS: {', '.join(unreadable)} must be a whole number, not {', '.join(repr(str(action[k])[:20]) for k in unreadable)}. Ask again with one, or without it"
        args = _args_for(kind, action, line)
        result = T.call_tool(session, kind, args)
        text = _tool_text(kind, args, result)
        if out is not None:
            out.update(_hand_outcome(kind, result))
        if kind == "bind" and result.ok:
            refs = [str(r) for r in (result.data or {}).get("facts") or []]
            filed.extend(refs)
            contract = (getattr(session, "contracts", None) or {}).get(account)
            shown = []
            for ref in refs[:MAX_REFS_SHOWN]:
                fact = contract.fact(ref) if contract is not None else None
                if fact is not None and isinstance(fact.get("value"), (int, float)):
                    shown.append(f"{ref}: {fact.get('period') or 'no period'} {str(fact.get('line') or '')[:30]} {float(fact['value']) / 1e4:,.2f}万元")
            if shown:
                text += "\n  refs you may name under 'found' (the writer will cite them):\n    " + "\n    ".join(shown) + (f"\n    (+{len(refs) - len(shown)} more)" if len(refs) > len(shown) else "")
        return text[:RESULT_CHARS]
    if kind in LOOKUPS:
        spec = T.TOOLS[kind].args
        unknown = unknown_args(kind, action, spec)
        if unknown:
            note.update(ok=False, code="BAD_ARGS", outcome="refused")
            return f"{kind.upper()} refused: BAD_ARGS: {kind} takes no {', '.join(unknown)}; it takes {', '.join(spec) or 'nothing'}. Ask again without it"
        args = {k: v for k, v in action.items() if k in spec and v not in (None, "")}
        if "account" in spec and not args.get("account"):
            args["account"] = account
        result = T.call_tool(session, kind, args)
        if out is not None:
            out.update(_hand_outcome(kind, result))
        shown = ", ".join(f"{k}={str(v)[:50]}" for k, v in args.items())
        if not result.ok:
            err = result.error or {}
            return f"{kind.upper()}({shown}) refused: {err.get('code')}: {str(err.get('message'))[:200]}"
        from .controller import _truncate
        return f"{kind.upper()}({shown}): " + _truncate(result.data, RESULT_CHARS)
    note.update(ok=False, code="NOT_A_HAND", outcome="refused")
    return f"{kind or '(no action)'}: not one of the hands ({', '.join(HANDS + LOOKUPS)}); ignored"


def _hand_outcome(kind: str, result: Any) -> Dict[str, Any]:
    """Python's reading of one hand's ToolResult (run_action's `out`): what came of it, from its fields."""
    if not result.ok:
        return {"ok": False, "code": str((result.error or {}).get("code") or "REFUSED"), "outcome": "refused"}
    data = result.data or {}
    if kind == "bind":
        if data.get("ok") is False:
            return {"ok": False, "code": "SENT_BACK", "outcome": "sent_back"}
        refs = [str(r) for r in data.get("facts") or []]
        return {"ok": True, "code": "", "outcome": "filed" if refs else "read", "refs": refs}
    hits = data.get("hits")
    found = {"ok": True, "code": "", "outcome": ("found" if hits else "nothing_found") if isinstance(hits, list) else "read"}
    if isinstance(hits, list):
        found["hits"] = len(hits)
    if data.get("truncated") or data.get("cut"):
        found["cut_short"] = True
    return found


def held_found(contract: Any, items: Any, filed_refs: Sequence[str]) -> Tuple[Dict[int, List[str]], Dict[int, str]]:
    """({index: the refs that hold}, {index: why a reply did not hold}): a ref holds when it is a fact of this account that the agent's own bind filed
    in this inquiry (`filed_refs`, basis located_support)."""
    ok: Dict[int, List[str]] = {}
    bad: Dict[int, str] = {}
    if not isinstance(items, list):
        return ok, bad
    for item in items:
        if not isinstance(item, dict):
            continue
        try:
            n = int(item.get("index"))
        except (TypeError, ValueError):
            continue
        refs = [str(r) for r in item.get("refs") or [] if r]
        good = []
        for ref in refs:
            fact = contract.fact(ref) if contract is not None else None
            if fact is not None and fact.get("basis") == "located_support" and ref in filed_refs:
                good.append(ref)
        if good:
            ok[n] = good
        else:
            bad[n] = f"the support named ({', '.join(refs) or 'no ref'}) is not a figure your own bind filed on this account in this inquiry"
    return ok, bad
