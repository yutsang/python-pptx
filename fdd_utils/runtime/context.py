"""What the model is shown of a long session.

The conversation is kept whole on disk (events.jsonl has every tool result in full). What is sent to the model is bounded: when the
conversation outgrows its room, the oldest tool results are replaced by a line saying what they were and that the tool can be called again,
and a digest of the session's state, written by Python from the report and the evidence ledger, is put at the end. Where that is not enough the
model's own long texts are cut to their beginning, and then the latest results go too. What still does not fit is for the loop (_begin_again). The
refs the model was shown stay citable, because that is recorded in the ledger and not in the conversation."""
from __future__ import annotations

import json
from typing import Any, Dict, List, Optional

# 2026-12-23: this was 60,000 by the estimate below, on a model that takes a million. The run of the day before had read 70 things in 31 turns and written
# nothing yet, and its last request was 68,684 tokens by the provider's count. Cut there, a report loses what it has read before it has written from it.
DEFAULT_LIMIT = 120_000         # tokens of one request, as the provider counts them
KEEP_RECENT = 6                 # the latest tool results are dropped from view only when nothing else makes the request fit
KEPT = 300                      # characters that stay of a text of the model's that is cut


#: what stands in the place of an answer: one the model has read, and one it has not, because the answers of its turn do not fit in one request together
EARLIER = "answered earlier (about {about} tokens). Call it again if you need what it said."
NO_ROOM = "answered, about {about} tokens, and did not fit in one request with the other answers of this turn. Call it again by itself, or ask for less of it."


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
    lines = ["SESSION STATE (written by Python from the session; a tool result that was dropped from view above can be asked for again)"]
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
        lines.append("This run may change only: " + ", ".join(session.edit_scope) + ". As they were when it began: " + (", ".join(session.left()) or "none"))
    if budget is not None:
        lines.append(f"Budget used: {budget.calls} of {budget.max_calls} model calls, {budget.tokens:,} of {budget.max_tokens:,} tokens.")
    return "\n".join(lines)


def compact(conversation: List[Dict[str, Any]], session: Any, limit: int = DEFAULT_LIMIT, budget: Any = None, unseen: int = 0) -> int:
    """Bring the conversation back inside `limit`, in place. Returns how many of its entries were cut (0: nothing was needed). `unseen`: how many
    tokens more than the estimate the provider counted in the last request. The tools' schemas are in it, and what the estimate misses: figures and cell
    addresses are a quarter more than it says (2026-12-23, by the tokenizer of the model in use)."""
    if size(conversation) + unseen <= limit:
        return 0
    live = [e for e in conversation if e.get("role") == "tool" and not e.get("compacted")]
    dropped = 0

    def drop(entry: Dict[str, Any], what_now: str) -> int:
        entry["result"] = {"dropped_from_view": f"{entry.get('name')}({_short(entry.get('args') or {})}) " + what_now.format(about=tokens_of(entry.get("result")))}
        entry["compacted"] = True
        return 1

    for entry in live[:-KEEP_RECENT] if len(live) > KEEP_RECENT else []:
        if size(conversation) + unseen <= limit * 0.7:
            break
        dropped += drop(entry, EARLIER)
    if dropped:
        conversation[:] = [e for e in conversation if not e.get("digest")]
        conversation.append({"role": "user", "digest": True, "text": digest(session, budget)})
    # 2026-12-23, the review of 416a7f4: it ended here, and the limit was one only while there were old answers to take out. Five long replies that called
    # nothing went to 21,558 of 12,000; seven large answers of one turn would do the same.
    for entry in [e for e in conversation if e.get("role") == "assistant" and len(e.get("text") or "") > KEPT + 4]:
        if size(conversation) + unseen <= limit:
            break
        entry["text"] = entry["text"][:KEPT] + " ..."
        dropped += 1
    last = max((i for i, e in enumerate(conversation) if e.get("role") == "assistant"), default=-1)
    unread = {id(e) for e in conversation[last + 1:]}
    for entry in live[-KEEP_RECENT:]:
        if size(conversation) + unseen <= limit:
            break
        dropped += drop(entry, NO_ROOM if id(entry) in unread else EARLIER)
    return dropped


def in_view(conversation: List[Dict[str, Any]], name: str, args: Optional[Dict[str, Any]], result: Dict[str, Any], since: int = 0) -> bool:
    """Whether the model has had this answer after tool call `since`, and it still stands before it: to the same question, or (no `args`) from the same tool
    whatever was said with the call."""
    return any(e.get("role") == "tool" and int(e.get("n") or 0) > since and e.get("name") == name and (args is None or e.get("args") == args) and e.get("result") == result for e in conversation)


def earlier_result_visible(conversation: List[Dict[str, Any]], number: int) -> bool:
    """Whether the result of tool call `number` (the session's trace number) is still in view."""
    return any(e.get("role") == "tool" and e.get("n") == number and not e.get("compacted") for e in conversation)
