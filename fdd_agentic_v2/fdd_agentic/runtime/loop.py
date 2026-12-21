"""The agent loop: the one place a decision of the model becomes an action.

    while the budget allows a call:
        the model's next turn  ->  its tool calls, run by the registry, each result back in the conversation  ->  checkpoint
        the report handed over (submit_report accepted)  ->  stop

There is no second runner, no per-account sub-loop, no role that writes and another that repairs: one model, one conversation, one registry,
for the whole report. Python does not choose the next tool, does not force a lookup and does not rewrite a sentence. What it does here: count
the budget, keep the conversation inside its room, tell the model when its reply could not be read, notice a run that has stopped getting
anywhere (the same calls again, nothing but refusals) and say so once before ending it, and save the session after every turn so that a stop
of any kind leaves a report that can be opened, exported or continued."""
from __future__ import annotations

import time
from typing import Any, Callable, Dict, List, Optional

from .. import offline
from . import context as C
from .brief import BRIEF, task_text
from .provider import Provider, ProviderError

SUBMITTED, BUDGET, CANCELLED, PROVIDER, OFFLINE, FORMAT, IDLE, NO_PROGRESS = ("submitted", "budget", "cancelled", "provider_error", "offline", "format",
                                                                              "idle", "no_progress")


#: said to the model when the provider reports that its reply stopped at the output limit (finish_reason "length"). A fact of the transport,
#: told as one: without it a model that puts three sections into one reply is cut every time and never learns why its call was unreadable.
CUT = ("Your last reply was cut off at the output limit of one reply, so a call in it may be missing or incomplete. Put less in one reply: "
       "one section per write_section, fewer calls at a time.")


def _now() -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%S")


def _close_open_calls(conversation: List[Dict[str, Any]]) -> None:
    """A session stopped between a turn's calls and their results: every call gets a result saying it did not run, so the conversation is whole."""
    last = next((i for i in range(len(conversation) - 1, -1, -1) if conversation[i].get("role") == "assistant"), None)
    if last is None:
        return
    answered = {e.get("id") for e in conversation[last + 1:] if e.get("role") == "tool"}
    for call in conversation[last].get("calls") or []:
        if call.get("id") not in answered:
            conversation.append({"role": "tool", "id": call.get("id"), "name": call.get("name"), "args": call.get("args") or {},
                                 "result": {"ok": False, "error": {"code": "NOT_RUN", "message": "the session stopped before this call ran"}}})


def run_agent(session: Any, provider: Provider, registry: Any, budget: Any, *, on_event: Optional[Callable[[Dict[str, Any]], None]] = None,
              context_limit: int = C.DEFAULT_LIMIT, max_format_errors: int = 3, max_idle: int = 2, hint_after: int = 3, stop_after: int = 6) -> Dict[str, Any]:
    """Run the agent over the session until it hands the report over or something stops it. Returns the outcome {"status", "why"}; the session is
    saved either way. A session that already has a conversation is continued, not started again."""
    emit = on_event or (lambda event: None)
    conversation = session.conversation
    session.clear_cancel()
    if not conversation:
        conversation.append({"role": "system", "text": BRIEF})
        conversation.append({"role": "user", "text": task_text(session, budget)})
    else:
        conversation[:] = [e for e in conversation if not e.get("digest")]
        _close_open_calls(conversation)
        before = session.outcome or {}
        conversation.append({"role": "user", "text": task_text(
            session, budget, resumed=f"The earlier run ended ({before.get('status') or 'stopped'}: {before.get('why') or 'no reason recorded'}). The workbook has been "
                                     "read again from the same file.\n" + C.digest(session, budget))})
    run = {"model": provider.name, "scripted": provider.scripted, "started": _now(), "protocol": provider.protocol}
    session.runs.append(run)
    session.model = provider.name
    session.log("run_started", model=provider.name, protocol=provider.protocol, scripted=provider.scripted, budget=budget.to_dict(),
                edit_scope=session.edit_scope, tools=registry.names())
    status, why = "", ""
    turn_no = max([int(r.get("turns") or 0) for r in session.runs[:-1]] + [0])          # turns are numbered through the session, whatever each run's budget
    format_errors = in_a_row = idle = stalled = tool_calls = cut_replies = 0
    hinted = False
    try:
        while True:
            if session.cancel_requested():
                status, why = CANCELLED, "a person stopped the run"
                break
            out = budget.exhausted()
            if out:
                status, why = BUDGET, out
                break
            dropped = C.compact(conversation, session, context_limit, budget)
            if dropped:
                session.log("context_compacted", dropped=dropped, tokens_now=C.size(conversation))
            try:
                turn = provider.complete(conversation, registry.schemas(session))
            except offline.ProviderBlocked as exc:
                status, why = OFFLINE, str(exc)
                break
            except ProviderError as exc:
                status, why = PROVIDER, str(exc)
                break
            budget.spend(turn.usage)
            turn_no += 1
            entry: Dict[str, Any] = {"role": "assistant", "text": turn.text,
                                     "calls": [{"id": c.id, "name": c.name, "args": c.args, **({"raw": c.raw} if c.raw else {})} for c in turn.calls]}
            if turn.reasoning:
                entry["reasoning"] = turn.reasoning[:6000]
            conversation.append(entry)
            session.log("model", turn=turn_no, protocol=turn.protocol, say=turn.text[:2000], calls=[{"tool": c.name, "args": c.args} for c in turn.calls],
                        usage=turn.usage, format_error=turn.format_error)
            emit({"type": "turn", "turn": turn_no, "say": turn.text[:300], "calls": [c.name for c in turn.calls]})
            cut = turn.finish == "length"                    # the provider says the reply stopped at its output limit
            if cut:
                cut_replies += 1
            if turn.format_error:
                format_errors += 1
                in_a_row += 1
                if in_a_row > max_format_errors:
                    status, why = FORMAT, f"{in_a_row} replies in a row could not be read ({turn.format_error})"
                    break
                conversation.append({"role": "user", "text": "Your last reply could not be read: " + turn.format_error + (" " + CUT if cut else "")})
                continue
            in_a_row = 0
            if not turn.calls:
                idle += 1
                if idle > max_idle:
                    status, why = IDLE, "the model stopped calling tools without handing the report over"
                    break
                conversation.append({"role": "user", "text": (CUT + " " if cut else "") + "No tool was called. Go on with the report through the tools, or hand it "
                                                             "over with submit_report."})
                continue
            idle = 0
            progressed = submitted = cancelled = False
            for call in turn.calls:
                if cancelled:
                    conversation.append({"role": "tool", "id": call.id, "name": call.name, "args": call.args,
                                         "result": {"ok": False, "error": {"code": "NOT_RUN", "message": "the run was stopped before this call"}}})
                    continue
                result = registry.run(session, call, turn=turn_no)
                tool_calls += 1
                wire = result.wire()
                if result.repeated and C.earlier_result_visible(conversation, result.repeated):
                    wire = {"ok": True, "same_as_before": f"identical to your earlier call (tool call #{result.repeated}) and nothing has changed since: use that result"}
                elif result.ok:
                    progressed = True
                conversation.append({"role": "tool", "id": call.id, "name": call.name, "args": call.args, "result": wire, "n": len(session.trace)})
                emit({"type": "tool", "turn": turn_no, "tool": call.name, "ok": result.ok, "code": result.code,
                      "section": str((call.args or {}).get("section") or (call.args or {}).get("account") or "")})
                if call.name == "submit_report" and result.ok and result.data.get("accepted"):
                    submitted = True
                if session.cancel_requested():
                    cancelled = True
            session.budget = budget.to_dict()
            session.save()
            if cancelled:
                status, why = CANCELLED, "a person stopped the run"
                break
            if submitted:
                status, why = SUBMITTED, "the agent handed the report over"
                break
            if progressed:
                stalled, hinted = 0, False
            else:
                stalled += 1
            if stalled >= stop_after:
                status, why = NO_PROGRESS, f"{stalled} turns in a row brought nothing new (the same calls again, or calls that were refused)"
                break
            notes: List[str] = []
            if cut:
                notes.append(CUT)
            if stalled >= hint_after and not hinted:
                hinted = True
                notes.append("The last turns brought nothing new: the same calls, or calls that were refused for the same reason. Work with what you have: write what "
                             "the evidence supports, record what stays open, and move on or hand the report over.")
            left = budget.nearly_out()
            if left:
                notes.append(f"Budget: {left}. Bring the report to a state you can hand over: what is supported is written, what is open is recorded, then submit_report.")
            if notes:
                conversation.append({"role": "user", "text": "\n".join(notes)})
    finally:
        run.update(ended=_now(), status=status or "error", why=why, turns=turn_no, tool_calls=tool_calls, format_errors=format_errors, protocol=provider.protocol,
                   provider_events=list(provider.events), **({"cut_replies": cut_replies} if cut_replies else {}))
        session.outcome = {"status": status or "error", "why": why or "the run ended on an error; see the log", "at": _now()}
        session.budget = budget.to_dict()
        session.log("run_ended", **{k: run[k] for k in ("status", "why", "turns", "tool_calls", "format_errors", "protocol")}, budget=session.budget)
        session.save()
    emit({"type": "end", **session.outcome})
    return dict(session.outcome)
