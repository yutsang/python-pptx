"""The agent loop: the one place a decision of the model becomes an action.

    while the budget allows a call:
        the model's next turn  ->  its tool calls, run by the registry, each result back in the conversation  ->  checkpoint
        the report handed over (submit_report accepted)  ->  stop

There is no second runner, no per-account sub-loop, no role that writes and another that repairs: one model, one conversation, one registry,
for the whole report. Python does not choose the next tool, does not force a lookup and does not rewrite a sentence. What it does here: count
the budget, keep the conversation inside its room, tell the model when its reply could not be read, notice a run that has stopped getting
anywhere (the same calls again, nothing but refusals), say what it has been doing and what is still unwritten a few times, begin a new
conversation when that did not help and end the run when that did not either, and save the session after every turn so that a stop of any
kind leaves a report that can be opened, exported or continued."""
from __future__ import annotations

import time
from typing import Any, Callable, Dict, List, Optional, Tuple

from .. import offline
from . import context as C
from .brief import BRIEF, task_text
from .budget import PER_MINUTE, asked_of, pause, reserve, settle
from .provider import Provider, ProviderError, Stopped, in_short

SUBMITTED, BUDGET, CANCELLED, PROVIDER, OFFLINE, FORMAT, IDLE, NO_PROGRESS, WORKBOOK = ("submitted", "budget", "cancelled", "provider_error", "offline", "format",
                                                                                        "idle", "no_progress", "workbook")


#: said to the model when the provider reports that its reply stopped at the output limit (finish_reason "length"). A fact of the transport,
#: told as one: without it a model that puts three sections into one reply is cut every time and never learns why its call was unreadable.
CUT = ("Your last reply was cut off at the output limit of one reply, so a call in it may be missing or incomplete. Put less in one reply: "
       "one section per write_section, fewer calls at a time.")
#: ... and when such a reply called nothing. 2026-12-23, a real run: unsure which of two refs was which, the model wrote the same three lines about it again
#: and again to the end of the reply. The whole of it, 8,000 tokens, was sent back to it, it read itself and did the same twice more, and the run ended at
#: 5 of 22 sections. A person pressed Continue, it asked for the evidence again, and the next call was right. So the reply is not sent back beyond its start.
WENT_ON = ("Your last reply ran to the output limit of one reply and called no tool, so nothing came of it, and only its beginning is kept. What a ref or a cell "
           "holds is answered by a tool: when you are not sure, ask again (get_account_evidence, read_cells) instead of recalling it. Then go on, one short line and the call.")
KEPT = C.KEPT                           # characters of such a reply that stay in the conversation
#: said of a run that ends although it had gone on by itself (run_agent: goes_on)
AGAIN = ". The program had gone on by itself in a new conversation, and that brought no further section"


class _Moved(Exception):
    """The workbook file changed before a request was sent: what it holds was read from the file as it was."""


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


def _converse(session: Any, budget: Any, why: str = "") -> None:
    """The conversation the model is sent: opened, gone on with, or opened again when the workbook is not read as it was when the last one was held.

    2026-12-22, the review of e862eaa: a run that was continued after a person had hidden a row sent the row once more, in the answers of the run before.
    What was read then may be another company's now, or not to be read, and no search of the text would tell; so nothing that was said on another
    reading is said again. The refs stay in the ledger, which knows whether each still holds, and the log keeps the whole."""
    conversation, reading = session.conversation, session.reading()
    another = session.conversation_on != reading
    session.set_aside()
    if another:
        if conversation:
            session.log("conversation_closed", entries=len(conversation))
        conversation.clear()
        session.conversation_on = reading
        for pin in session.evidence.pins.values():
            pin["earlier"] = True                                             # what it is called are the agent's own words, from before (context.py::digest)
    conversation[:] = [e for e in conversation if not e.get("digest")]
    _close_open_calls(conversation)
    if (session.outcome or {}).get("status") == NO_PROGRESS:
        _drop_attempts(session)
    if not conversation:
        conversation.append({"role": "system", "text": BRIEF})
    conversation.append({"role": "user", "stands": True, "text": task_text(session, budget, resumed=why and "\n".join((
        why + (" The workbook, or the way it is read, is not what it was: this conversation begins again, and what you read before has to be read again." if another
               else " The workbook has been read again from the same file."), C.digest(session, budget))))})


def _begin_again(session: Any, budget: Any, why: str, *more: str) -> None:
    """A new conversation in place of one that no longer fits in one request, whatever is cut from it (the calls of a long session are never cut), or that no
    longer gets anywhere. The report and the ledger hold what came of it, so the new one begins from them, as after a workbook that changed; the log keeps
    the old."""
    session.log("conversation_closed", entries=len(session.conversation), why=why)
    budget.warned = False                                                     # that little is left was said in the old one
    session.conversation[:] = [{"role": "system", "text": BRIEF}, {"role": "user", "stands": True, "text": task_text(session, budget, resumed="\n".join((
        f"This conversation begins again: {why}. What is written stands, and what you still need of the workbook has to be read again.", C.digest(session, budget), *more)))}]


def _drop_attempts(session: Any) -> None:
    """Take what brought nothing out of the model's view: all after the last answer that brought something, or after what was last said to it to go on from.

    2026-12-23: a real model sent one refused sentence again and again, twelve turns in each of four runs, although it was told so after three, six and nine
    of them. It had its own attempts before it, one like the other, and wrote what came next; and each run that was continued had those of the run before.
    The log keeps them, and the note that follows says what was refused and why."""
    conversation = session.conversation
    at = len(conversation)
    for i in range(at - 1, -1, -1):
        entry, result = conversation[i], conversation[i].get("result") or {}
        if entry.get("stands") or (entry.get("role") == "tool" and result.get("ok") and "same_as_before" not in result and not entry.get("again")):
            at = i + 1
            while at < len(conversation) and conversation[at].get("role") == "tool":          # the other answers of that turn
                at += 1
            break
    kept = [e for e in conversation[at:] if e.get("digest")]
    if len(kept) < len(conversation) - at:
        session.log("attempts_dropped", turns=sum(1 for e in conversation[at:] if e.get("role") == "assistant"))
        conversation[at:] = kept


def _refusal(result: Any) -> str:
    """Why a call was refused, in the tool's words."""
    data = result.data or {}
    reasons = [r for p in data.get("paragraphs") or [] if isinstance(p, dict) for r in p.get("refused") or []] or data.get("refused") or [result.message]
    return " / ".join(str(r) for r in reasons)[:900]


def _nothing_new(session: Any, lately: List[Tuple[str, str]], turns: int, refused: Optional[Dict[str, List[str]]] = None) -> str:
    """Said to the model when no turn has brought anything for a while: what it has been calling and how that ended, why the last text of each section
    was refused, and what is still to be written. It is told as a state; what to do about it stays the model's to decide.

    2026-12-23: one sentence that was refused ended a report with most of it not begun, although the model was told that another section could go first. For a day
    such a section was then closed until the others were done. That refused a right sentence as well, one written from evidence the model had just read (the review
    of 7afac68). So nothing is closed: it is told, and a run that still gets nowhere goes on in a new conversation, which begins with this."""
    how = {"": "gave the answer it had given before", "TOOL_FAILED": "broke"}
    counted: Dict[str, int] = {}
    for tool, code in lately:
        said = f"{tool} {how.get(code, 'was refused (' + code + ')')}"
        counted[said] = counted.get(said, 0) + 1
    refused, left, rewrite = refused or {}, session.left(), session.edit_scope is not None
    lines = [f"Nothing new came back in the last {turns} turns: " + "; ".join(f"{said}, {n} times" if n > 1 else said for said, n in counted.items()) + "."]
    for section, whys in refused.items():
        lines.append(f"{section}: what you sent was refused, the last time for this: {whys[-1]}")
    if refused:
        lines.append("Those attempts are out of your view now. " + (f"Go on with another section and come back to {', '.join(refused)} after it. " if set(left) - set(refused) else "")
                     + "In other words it can be written: a sentence with one figure, its name right before it and its date after it, meets the rules about where they stand.")
    if left:
        lines.append(f"{'As they were when this rewrite began' if rewrite else 'Not dealt with yet'}, {len(left)} of {len(session.edit_scope if rewrite else session.report.sections)} sections: "
                     f"{', '.join(left[:40])}{' ...' if len(left) > 40 else ''}. Each account can be "
                     "written from its own evidence (get_account_evidence), and what you could not look into goes in as an open item."
                     + (" One that needs no change stays as it is: submit_report hands the report over." if rewrite else ""))
        if not rewrite and all(len(refused.get(key) or []) >= 3 for key in left):
            lines.append("Nothing else is left. What you cannot write so that it holds is left to the person with leave_section, saying what is in the way, and submit_report hands the rest over.")
    else:
        lines.append("Every section is dealt with: hand the report over with submit_report (leave_open: true when what it lists cannot be put right), or change something in it.")
    return " ".join(lines)


def run_agent(session: Any, provider: Provider, registry: Any, budget: Any, *, on_event: Optional[Callable[[Dict[str, Any]], None]] = None,
              context_limit: int = C.DEFAULT_LIMIT, per_minute: int = PER_MINUTE, max_format_errors: int = 3, max_idle: int = 5, hint_after: int = 3, stop_after: int = 12) -> Dict[str, Any]:
    """Run the agent over the session until it hands the report over or something stops it. Returns the outcome {"status", "why"}; the session is
    saved either way. A session that already has a conversation is continued, not started again."""
    emit = on_event or (lambda event: None)
    conversation = session.conversation
    session.clear_cancel()
    before = session.outcome or {}
    session.stood = {key: session.report.sections[key].says() for key in session.edit_scope or []}
    _converse(session, budget, f"The earlier run ended ({before.get('status') or 'stopped'}: {before.get('why') or 'no reason recorded'})." if session.runs else "")
    before_this_run = len(session.trace)
    run = {"model": provider.name, "scripted": provider.scripted, "started": _now(), "protocol": provider.protocol}
    session.runs.append(run)
    session.model = provider.name
    remarks = [str(r.get("text")) for k in session.edit_scope or [] for r in session.report.sections[k].remarks[-1:]]
    session.log("run_started", model=provider.name, protocol=provider.protocol, scripted=provider.scripted, budget=budget.to_dict(),
                edit_scope=session.edit_scope, tools=registry.names(), asked="\n".join(remarks) or session.instructions)
    status, why = "", ""
    turn_no = max([int(r.get("turns") or 0) for r in session.runs[:-1]] + [0])          # turns are numbered through the session, whatever each run's budget
    format_errors = in_a_row = idle = stalled = tool_calls = cut_replies = 0
    lately: List[Tuple[str, str]] = []                       # the calls since something new last came back, and how each ended
    asked = asked_of(provider.name)                          # what was asked of this model in the last minute, by every run of this process
    refused: Dict[str, List[str]] = {}                       # section -> why its texts were refused, one after the other, since something new last came back
    # what a request holds beyond the conversation: the tools, until the provider has counted one, and then what it counted beyond our estimate of the
    # conversation. The review of 02033ff: it began at nothing, so the first request of a run went out at 4,693 tokens of 2,000 that were allowed
    unseen = C.tokens_of(registry.schemas(session))
    begun, dealt = 0, -1                                     # how often this run began a new conversation to get further, and the sections dealt with when it last did

    def goes_on(why: str, *more: str) -> bool:
        """Do what a person did who pressed Continue on a run that had stopped getting anywhere: go on from what is written, in a new conversation. 2026-12-23, the
        owner's report ended so with most sections not begun, and nothing in that ending was for a person to decide. Not again when the last new conversation
        brought no further section, since the next would go the same way, and always on the budget the run was given. False: the run ends."""
        nonlocal begun, dealt, in_a_row, idle, stalled, unseen
        of = len(session.edit_scope or session.report.sections)
        done = of - len(session.left())
        if done <= dealt:
            return False
        begun, dealt, in_a_row, idle, stalled = begun + 1, done, 0, 0, 0
        session.log("went_on", why=why, dealt_with=done, of=of)
        _begin_again(session, budget, why, *more)
        unseen = max(0, min(unseen, C.tokens_of(registry.schemas(session))))                     # what the old one held beyond the estimate went with it
        lately.clear()
        refused.clear()
        session.save()
        return True

    def ready() -> None:
        """Whether the conversation may leave as it is, looked at right before each time it does: a person has not stopped the run, and the workbook is the one
        it was read from. The review of 416a7f4: a row hidden while a refused request waited was sent once more when the request was sent again. That was looked
        at after the wait, and a request sent again without one, in the other protocol, went out with such a row (the review of 02033ff)."""
        if session.cancel_requested():
            raise Stopped()
        try:
            moved = bool(session.source.stale_reason())
        except Exception:                                                    # noqa: BLE001 -- gone, or half saved: follow_workbook, which comes next, says which
            moved = True
        if moved:
            raise _Moved()

    def hold(seconds: float, event: Dict[str, Any], over: Callable[[], bool] = lambda: False) -> bool:
        """Wait before the provider is asked (again): said in the log, and over at once when a person stops the run, or when `over()` says that what was waited
        for has come."""
        session.log("provider_wait", kind=event["event"], **{k: v for k, v in event.items() if k != "event"})
        emit({"type": "wait", "seconds": seconds, "why": event["why"]})
        began = time.monotonic()
        while not session.cancel_requested() and time.monotonic() - began < seconds:
            if over():
                session.log("wait_over", seconds=round(time.monotonic() - began, 1))              # the page counts the wait down by the log
                break
            time.sleep(min(0.25, max(0.0, seconds - (time.monotonic() - began))))
        if event["event"] in ("limited", "paced"):
            budget.held_up(time.monotonic() - began)
        return not session.cancel_requested()

    try:
        while True:
            if session.cancel_requested():
                status, why = CANCELLED, "a person stopped the run"
                break
            out = budget.exhausted()
            if out:
                status, why = BUDGET, out
                break
            # 2026-12-22, the review of 37e0e75: with the file saved under a run, read_cells answered from the new one and search_workbook from the old. The file is
            # looked at before each request, after the tools have run: what they answered from two readings goes nowhere.
            try:
                session.follow_workbook()
            except Exception as exc:                                         # noqa: BLE001 -- half saved, gone, or no longer clear whose it is: a person has to look
                status, why = WORKBOOK, f"it changed while the run went on, and could not be read again ({type(exc).__name__}: {exc})"
                break
            if session.conversation_on != session.reading():
                _converse(session, budget, "The workbook file changed while this run went on.")
            dropped = C.compact(conversation, session, context_limit, budget, unseen)
            if dropped:
                session.log("context_compacted", dropped=dropped, tokens_now=C.size(conversation) + unseen)
            if C.size(conversation) + unseen > context_limit:
                _begin_again(session, budget, "what was said before no longer fits in one request")
                unseen = max(0, min(unseen, C.tokens_of(registry.schemas(session))))             # what the old one held beyond the estimate went with it
            size = C.size(conversation)
            if size + unseen > context_limit:
                status, why = BUDGET, (f"the brief, the task and the tools alone are about {size + unseen:,} tokens, and one request may hold {context_limit:,} "
                                       "(agent.context_tokens in config.yml): give it more room, then Continue")
                break
            room = turn = None
            try:
                while not provider.scripted and room is None:
                    wait, room = reserve(asked, time.monotonic(), size + unseen, per_minute)
                    # room comes back before the time is up when a request that was out is not answered, or was smaller than it was taken for (the review of 02033ff)
                    if room is None and not hold(wait, {"event": "paced", "seconds": round(wait, 1), "why": f"to stay within {per_minute:,} tokens a minute"},
                                                 lambda: pause(list(asked), time.monotonic(), size + unseen, per_minute) <= 0.01):
                        raise Stopped()
                turn = provider.complete(conversation, registry.schemas(session), hold, ready)
            except _Moved:
                continue                                                     # back to the top, where the file is read again and the conversation with it
            except offline.ProviderBlocked as exc:
                status, why = OFFLINE, str(exc)
                break
            except ProviderError as exc:
                status, why = PROVIDER, str(exc)
                break
            except Stopped:
                status, why = CANCELLED, "a person stopped the run"
                break
            finally:
                if room is not None and turn is None:
                    settle(asked, room)
            budget.spend(turn.usage)
            counted = int(turn.usage.get("prompt_tokens") or 0)
            unseen = counted - size if counted else unseen
            if room is not None:
                settle(asked, room, time.monotonic(), size + unseen + int(turn.usage.get("completion_tokens") or 0))
            turn_no += 1
            cut = turn.finish == "length"                    # the provider says the reply stopped at its output limit
            went_on = cut and not turn.calls and len(turn.text) > KEPT
            entry: Dict[str, Any] = {"role": "assistant", "text": turn.text[:KEPT] + " ..." if went_on else turn.text,
                                     "calls": [{"id": c.id, "name": c.name, "args": c.args, **({"raw": c.raw} if c.raw else {})} for c in turn.calls]}
            if turn.reasoning:
                entry["reasoning"] = turn.reasoning[:6000]
            conversation.append(entry)
            session.log("model", turn=turn_no, protocol=turn.protocol, say=turn.text[:2000], calls=[{"tool": c.name, "args": c.args} for c in turn.calls],
                        usage=turn.usage, format_error=turn.format_error, **({"cut": True} if cut else {}), **({"thinking": turn.reasoning[:4000]} if turn.reasoning else {}))
            emit({"type": "turn", "turn": turn_no, "say": turn.text[:300], "calls": [c.name for c in turn.calls]})
            if cut:
                cut_replies += 1
            if turn.format_error:
                format_errors += 1
                in_a_row += 1
                if in_a_row > max_format_errors:
                    ends = f"{in_a_row} replies in a row could not be read ({turn.format_error})"
                    if goes_on(ends):
                        continue
                    status, why = FORMAT, ends + AGAIN
                    break
                conversation.append({"role": "user", "text": "Your last reply could not be read: " + turn.format_error + (" " + CUT if cut else "")})
                continue
            in_a_row = 0
            if not turn.calls:
                idle += 1
                if idle > max_idle:
                    ends = "the model stopped calling tools without handing the report over"
                    if goes_on(ends):
                        continue
                    status, why = IDLE, ends + AGAIN
                    break
                told = WENT_ON if cut else "No tool was called. Go on with the report through the tools, or hand it over with submit_report."
                if idle == 3:                                                # what a run that is continued is told: until 2026-12-23 it ended here
                    told += "\n\n" + C.digest(session, budget)
                conversation.append({"role": "user", "text": told})
                continue
            unsure, idle = idle > 0, 0                       # it has just talked instead of asking: what it asks now is answered in full, also what is still in view
            progressed = submitted = cancelled = False
            for call in turn.calls:
                if cancelled or submitted:                   # 2026-12-23: a paragraph deleted right after the report was taken over was deleted, and the run said "submitted"
                    conversation.append({"role": "tool", "id": call.id, "name": call.name, "args": call.args, "result": {"ok": False, "error": {
                        "code": "NOT_RUN", "message": "the report was handed over before this call" if submitted else "the run was stopped before this call"}}})
                    continue
                result = registry.run(session, call, turn=turn_no)
                tool_calls += 1
                wire = result.wire()
                in_view = bool(result.repeated) and C.earlier_result_visible(conversation, result.repeated)
                # what brings something: an answer this run has not put before the model yet, whatever kind of tool gave it. 2026-12-23, the review of 416a7f4: only a
                # tool that reads could repeat itself, so one paragraph written again and again, or a report handed over and turned back, ran to the end of the budget.
                # An answer of the run before is new here: a person who asks for a section again has it read again
                again = in_view or C.in_view(conversation, call.name, call.args if registry.reads(call.name) else None, wire, since=before_this_run)
                if in_view and not unsure:
                    wire = {"ok": True, "same_as_before": f"identical to your earlier call (tool call #{result.repeated}) and nothing has changed since: use that result"}
                elif result.ok and not again:
                    progressed = True
                lately.append((call.name, result.code))
                if result.code == "NOT_WRITTEN":
                    refused.setdefault(str(result.data["section"]), []).append(_refusal(result))
                conversation.append({"role": "tool", "id": call.id, "name": call.name, "args": call.args, "result": wire, "n": len(session.trace), **({"again": True} if again else {})})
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
            # 2026-12-22: this ended a run after six such turns and said so once, in general words. On a real databook read_cells broke on every
            # range of a tab (sources/entities.py): the model asked again with other ranges and lost the whole report, 0 of 22 sections. A turn
            # that brings nothing costs one call, a run that ends costs the report, so it gets longer, and each time it is told what broke.
            if progressed:
                stalled = 0
                lately.clear()
                refused.clear()
            else:
                stalled += 1
            stuck = bool(stalled) and stalled % hint_after == 0
            if stuck:
                _drop_attempts(session)
            if stalled >= stop_after:
                ends = f"{stalled} turns in a row brought nothing new (the same calls again, or calls that were refused)"
                if goes_on(ends, _nothing_new(session, lately, stalled, refused)):
                    continue
                status, why = NO_PROGRESS, ends + AGAIN
                break
            notes: List[str] = []
            if cut:
                notes.append(CUT)
            if stuck:
                notes.append(_nothing_new(session, lately, stalled, refused))
            left = budget.nearly_out()
            if left:
                notes.append(f"Budget: {left}. Bring the report to a state you can hand over: what is supported is written, what is open is recorded, then submit_report.")
            if notes:
                conversation.append({"role": "user", "text": "\n".join(notes), **({"stands": True} if stuck else {})})
    finally:
        session.put_back()
        run.update(ended=_now(), status=status or "error", why=why, turns=turn_no, tool_calls=tool_calls, format_errors=format_errors, protocol=provider.protocol,
                   provider_events=in_short(provider.events), **({"cut_replies": cut_replies} if cut_replies else {}), **({"went_on": begun} if begun else {}))
        session.outcome = {"status": status or "error", "why": why or "the run ended on an error; see the log", "at": _now()}
        session.budget = budget.to_dict()
        session.log("run_ended", **{k: run[k] for k in ("status", "why", "turns", "tool_calls", "format_errors", "protocol")}, budget=session.budget)
        session.save()
    emit({"type": "end", **session.outcome})
    return dict(session.outcome)
