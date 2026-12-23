"""What the model is shown of a long session.

The conversation is kept whole on disk (events.jsonl has every tool result in full). What is sent to the model is bounded: when the
conversation outgrows its room, the oldest tool results are replaced by a line saying what they were and that the tool can be called again,
and a digest of the session's state, written by Python from the report and the evidence ledger, is put at the end. The refs the model was
shown stay citable, because that is recorded in the ledger and not in the conversation."""
from __future__ import annotations

import json
from typing import Any, Dict, List, Optional

# 2026-12-23: this was 60,000 by the estimate below, on a model that takes a million. The run of the day before had read 70 things in 31 turns and written
# nothing yet, and its last request was 68,684 tokens by the provider's count. Cut there, a report loses what it has read before it has written from it.
DEFAULT_LIMIT = 120_000         # tokens of one request, as the provider counts them
KEEP_RECENT = 6                 # the latest tool results are never dropped from view


def tokens_of(value: Any) -> int:
    text = value if isinstance(value, str) else json.dumps(value, ensure_ascii=False, default=str)
    cjk = sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")
    return int(cjk + (len(text) - cjk) / 3.6) + 4


def size(conversation: List[Dict[str, Any]]) -> int:
    return sum(tokens_of(e.get("text") or "") + tokens_of(e.get("calls") or "") + (tokens_of(e.get("result")) if e.get("role") == "tool" else 0)
               for e in conversation)


def _short(args: Dict[str, Any]) -> str:
    text = json.dumps(args or {}, ensure_ascii=False, default=str)
    return text if len(text) <= 160 else text[:157] + "..."


def digest(session: Any, budget: Any = None) -> str:
    """The session's state in a few lines, from the report and the ledger: what is written, what is open, which computed and pinned figures exist."""
    report, evidence = session.report, session.evidence
    lines = ["SESSION STATE (written by Python from the session; older tool results above were dropped from view and can be asked for again)"]
    states = []
    for key, section in report.sections.items():
        state = "written" if section.paragraphs else ("left: " + section.skipped[:60]) if section.skipped else "NOT WRITTEN"
        states.append(f"{key}: {state}" + (f" ({len(section.open_items)} open item(s))" if section.open_items else "") + (f" ({section.aside_words()})" if section.aside_words() else ""))
    lines.append("Sections: " + "; ".join(states))
    read = sorted({key.split("|", 1)[0] for key in evidence.seen if key.split("|", 1)[0]})
    if read:
        lines.append("Accounts whose evidence you have read (their refs stay citable): " + ", ".join(read))
    if evidence.computed:
        lines.append("Computed: " + "; ".join(f"{ref} = {c.get('formula')}" + ("" if c.get("valid", True) else " (cannot be stated)") for ref, c in list(evidence.computed.items())[-30:]))
    if evidence.pins:
        lines.append("Pinned: " + "; ".join(f"{ref} = {p.get('where')} ({'no longer holds' if p.get('stale') else 'pinned before the workbook was read again' if p.get('earlier') else str(p.get('label') or '')[:40]})"
                                            for ref, p in list(evidence.pins.items())[-30:]))
    if session.edit_scope is not None:
        lines.append("This run may change only: " + ", ".join(session.edit_scope))
    if budget is not None:
        lines.append(f"Budget used: {budget.calls} of {budget.max_calls} model calls, {budget.tokens:,} of {budget.max_tokens:,} tokens.")
    return "\n".join(lines)


def compact(conversation: List[Dict[str, Any]], session: Any, limit: int = DEFAULT_LIMIT, budget: Any = None, unseen: int = 0) -> int:
    """Bring the conversation back inside `limit`, in place. Returns how many tool results were dropped from view (0: nothing was needed). `unseen`: how many
    tokens more than the estimate the provider counted in the last request. The tools' schemas are in it, and what the estimate misses: figures and cell
    addresses are a quarter more than it says (2026-12-23, by the tokenizer of the model in use)."""
    if size(conversation) + unseen <= limit:
        return 0
    live = [e for e in conversation if e.get("role") == "tool" and not e.get("compacted")]
    dropped = 0
    for entry in live[:-KEEP_RECENT] if len(live) > KEEP_RECENT else []:
        if size(conversation) + unseen <= limit * 0.7:
            break
        was = tokens_of(entry.get("result"))
        entry["result"] = {"dropped_from_view": f"{entry.get('name')}({_short(entry.get('args') or {})}) answered earlier (about {was} tokens). "
                                                "Call it again if you need what it said."}
        entry["compacted"] = True
        dropped += 1
    if dropped:
        conversation[:] = [e for e in conversation if not e.get("digest")]
        conversation.append({"role": "user", "digest": True, "text": digest(session, budget)})
    return dropped


def earlier_result_visible(conversation: List[Dict[str, Any]], number: int) -> bool:
    """Whether the result of tool call `number` (the session's trace number) is still in view."""
    return any(e.get("role") == "tool" and e.get("n") == number and not e.get("compacted") for e in conversation)
