"""What a run did, step by step, for a person to read while it goes on and afterwards: who did each step, the LLM or code, what it was and how it
came out. No `st.` call here.

It is read from the session's own log (events.jsonl), a line at a time as the log grows, so the record of a run that is over, or that the
command line made, reads the same as the one of a run that is going on. Nothing is worked out here that the log does not say.

2026-12-22, the owner after the second run on a real databook: the page showed the last ten calls as fixed-width text ("read_cells ...
refused: TOOL_FAI"), with no way to look further back, nothing said why a call failed, and nothing said which steps are the model's and which
are the program's."""
from __future__ import annotations

import html
import json
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from ..runtime import loop as L

LLM, CODE, YOU = "LLM", "CODE", "YOU"
#: characters of a call's arguments and of its answer that the page holds; the whole of both is in the log
SHOWN = 1500
#: steps drawn as one piece: a piece that is full is never drawn again, so a long run costs the page no more than a short one
PIECE = 12

#: tool -> (what it did, what it is doing)
WORDS = {
    "book_map": ("Listed the workbook's sheets", "listing the workbook's sheets"),
    "read_cells": ("Read cells", "reading cells"),
    "search_workbook": ("Searched the workbook for", "searching the workbook"),
    "list_accounts": ("Listed the accounts", "listing the accounts"),
    "get_account_evidence": ("Read the evidence of", "reading an account's evidence"),
    "compute": ("Computed", "computing"),
    "pin_evidence": ("Filed as evidence", "filing cells as evidence"),
    "propose_mapping": ("Read a tab as an account", "reading a tab as an account"),
    "read_report": ("Read back the report", "reading back the report"),
    "write_section": ("Checked the text of", "checking the text against the evidence"),
    "edit_paragraph": ("Checked a change to", "checking a change against the evidence"),
    "leave_section": ("Noted as left without commentary:", "noting a section as left"),
    "read_template": ("Measured the slide template", "measuring the slide template"),
    "preview_report": ("Drew a trial deck and measured it", "drawing a trial deck"),
    "check_report": ("Checked the whole report", "checking the whole report"),
    "submit_report": ("Took the report over", "checking the report before taking it over"),
    "read_playbook": ("Opened the writing guide", "opening the writing guide"),
}
_KINDS = {"movement": "a movement", "difference": "a difference", "sum": "a sum", "share": "a share", "ratio": "a ratio", "annualized": "a yearly figure"}
#: why a run ended, for a person: status -> sentence. What the log says of it goes after the sentence.
ENDINGS = {
    L.SUBMITTED: "The LLM handed the report over.",
    L.BUDGET: "The run used up its budget before the report was handed over.",
    L.NO_PROGRESS: "The run stopped: the LLM's last turns brought nothing new.",
    L.IDLE: "The run stopped: the LLM stopped calling tools before the report was finished.",
    L.FORMAT: "The run stopped: the LLM's replies could not be read.",
    L.PROVIDER: "The run stopped: the model's service did not answer, or answered with an error.",
    L.WORKBOOK: "The run stopped: the workbook is not the file it was.",
    L.OFFLINE: "The run stopped: no model may be called while the offline switch is on.",
    L.CANCELLED: "You stopped the run.",
    "error": "The run stopped on an error of the program.",
}


@dataclass
class Step:
    who: str
    what: str
    about: str = ""
    result: str = ""                            # how it came out, in a few words
    state: str = "ok"                           # ok | refused (code said no, and why) | broke (the program failed) | note
    why: str = ""                               # the reason of a refusal or a failure
    text: str = ""                              # the words of the LLM or of a person; for a section written, what the deck prints
    thinking: str = ""
    seconds: Optional[float] = None
    tokens: int = 0
    asked: str = ""
    answered: str = ""
    n: int = 0
    at: str = ""


def _short(value: Any, limit: int = SHOWN) -> str:
    text = value if isinstance(value, str) else json.dumps(value, ensure_ascii=False, indent=1, default=str)
    return text if len(text) <= limit else text[:limit].rstrip() + f"\n… {len(text) - limit:,} more characters, in the log"


def _count(number: int, one: str, many: str = "") -> str:
    return f"{number:,} {one if number == 1 else many or one + 's'}"


def _amount(yuan: Any) -> str:
    try:
        return f"{float(yuan):,.0f} yuan"
    except (TypeError, ValueError):
        return ""


def _refusal(result: Dict[str, Any]) -> str:
    """Why a call was refused, as the LLM was told: for a section, each paragraph's own reason."""
    error = result.get("error") or {}
    reasons = [str(r) for p in (error.get("detail") or {}).get("paragraphs") or [] if isinstance(p, dict) for r in p.get("refused") or []]
    return " · ".join(reasons[:3]) + (f" · and {len(reasons) - 3} more" if len(reasons) > 3 else "") if reasons else str(error.get("message") or "")


def _about(tool: str, args: Dict[str, Any], name: Any) -> str:
    if tool == "read_cells":
        return f"{args.get('sheet') or ''} {args.get('cells') or ('around row ' + str(args['row']) if args.get('row') else '')}".strip()
    if tool == "pin_evidence":
        return f"{args.get('sheet') or ''} {args.get('cells') or ''}".strip()
    if tool == "search_workbook":
        return " ".join(str(v) for v in (f"“{args['query']}”" if args.get("query") else "", args.get("number") if args.get("number") is not None else "") if v != "")
    if tool == "compute":
        return _KINDS.get(str(args.get("kind")), str(args.get("kind") or "")) + " of " + ", ".join(str(r) for r in (args.get("refs") or [])[:4])
    if tool == "propose_mapping":
        return f"{args.get('sheet') or ''} for {args.get('financials_line') or ''}"
    if tool == "read_playbook":
        guide = str(args.get("name") or "")
        return ("for " + name(guide.split(":", 1)[1])) if guide.startswith("account:") else guide.replace("_", " ")
    return name(str(args.get("section") or args.get("account") or ""))


def _result(tool: str, args: Dict[str, Any], out: Dict[str, Any]) -> str:
    """How a call that went through came out, from the fields its answer has."""
    size = lambda key: len(out.get(key) or [])                               # noqa: E731
    if tool == "book_map":
        return _count(size("sheets"), "sheet")
    if tool == "read_cells":
        return _count(size("rows"), "row")
    if tool == "search_workbook":
        return f"{out.get('total', size('hits'))} found"
    if tool == "list_accounts":
        return _count(size("accounts"), "account")
    if tool == "get_account_evidence":
        ties = {str(p.get("financials_tie")) for p in out.get("periods") or [] if isinstance(p, dict)}
        tied = ", ties to the Financials" if ties == {"pass"} else ", does not tie in every period" if ties - {"pass", "None", ""} else ""
        return f"{_count(size('periods'), 'period')}, {_count(size('lines'), 'line')}{tied}"
    if tool == "compute":
        return str(out.get("pct") or "") or _amount(out.get("value_yuan"))
    if tool == "pin_evidence":
        return " ".join(v for v in (str(out.get("ref") or ""), _amount(out.get("value_yuan")) if out.get("value_yuan") is not None else "") if v)
    if tool == "write_section":
        return _count(size("paragraphs"), "paragraph") + " kept"
    if tool == "edit_paragraph":
        return "kept"
    if tool == "leave_section":
        return str(out.get("left_without_commentary") or args.get("why") or "")
    if tool == "read_template":
        return _count(size("pages"), "page")
    if tool == "preview_report":
        return f"{_count(int(out.get('slides') or 0), 'slide')}, {_count(size('problems'), 'point')} to look at"
    if tool == "check_report":
        counts = out.get("counts") or {}
        return f"{counts.get('blocked', 0)} blocked, {counts.get('review', 0)} to review"
    if tool == "submit_report":
        return "accepted" if out.get("accepted") else f"not yet: {_count(size('still_in_your_hands'), 'point')} still open"
    return ""


class Record:
    """The steps of a session so far. `follow()` reads what the log has gained since the last time."""

    def __init__(self, folder: Any, names: Optional[Dict[str, str]] = None):
        self.path = Path(folder) / "events.jsonl"
        self.names = names or {}
        self.steps: List[Step] = []
        self.replies = self.tokens = self.calls = self.refused = self.broke = 0
        self.llm_seconds = self.code_seconds = 0.0
        self.section = ""                       # the section the last turn was about
        self.doing = ""                         # the tool code is in, '' while the LLM has the turn
        self.again_at = 0.0                     # while a request waits: when it is sent
        self.refusing = False                   # it waits because the model's service refused it, and not because this product holds it back
        self.model = ""                         # as the provider names the model that answered
        self.heard = 0.0                        # when the log last gained a step
        self._at = 0
        self._queue: List[str] = []             # the tools of the last turn that have not answered yet
        self._pieces: List[str] = []

    def _name(self, key: str) -> str:
        return self.names.get(key, key)

    def follow(self) -> "Record":
        try:
            with open(self.path, "rb") as handle:
                handle.seek(self._at)
                data = handle.read()
        except OSError:                                                      # no log yet
            return self
        if data:
            self.heard = time.time()
        whole = data.rfind(b"\n") + 1                                        # a line still being written is left for the next time
        self._at += whole
        for line in data[:whole].splitlines():
            try:
                self._take(json.loads(line))
            except (ValueError, TypeError, AttributeError, KeyError):        # a line that is not an event tells nothing; the ones after it still do
                continue
        return self

    def _add(self, who: str, what: str, event: Dict[str, Any], **more: Any) -> None:
        self.steps.append(Step(who, what, at=str(event.get("t") or "")[11:], **more))

    def _take(self, e: Dict[str, Any]) -> None:
        kind = e.get("event")
        if kind == "session_started":
            self._add(CODE, "Read the workbook", e, result=_count(int(e.get("accounts") or 0), "account") + " read", seconds=e.get("seconds"))
            for doubt in e.get("look_at") or []:                             # said before the LLM has done anything: a run on the wrong tables is worth stopping
                self._add(CODE, "Something for you to look at", e, state="note", why=str(doubt))
        elif kind == "run_started":
            scope = [self._name(k) for k in e.get("edit_scope") or []]
            what = "Rewrite " + ", ".join(scope) if scope else "Go on with the report" if self.replies else "Write the report"
            self._add(YOU, what, e, text=str(e.get("asked") or ""))
            self._queue, self.doing, self.again_at = [], "", 0.0
        elif kind == "model":
            self.again_at = 0.0
            self._reply(e)
        elif kind == "tool":
            self._call(e)
        elif kind == "provider_wait":
            seconds = float(e.get("seconds") or 0)
            self.again_at = time.mktime(time.strptime(str(e["t"]), "%Y-%m-%dT%H:%M:%S")) + seconds
            self.refusing = e.get("kind") != "paced"
            if not self.refusing:                                            # many in a long run, and nothing went wrong: the line of what goes on now says it
                return
            self._add(CODE, "The model's service is limiting requests" if e.get("kind") == "limited" else "The model's service did not answer", e, state="note",
                      result=f"asked again after {seconds_text(seconds)}", why=" · ".join([str(e.get("why") or ""), *(f"{k}: {v}" for k, v in (e.get("said") or {}).items())]))
        elif kind == "wait_over":
            self.again_at = 0.0
        elif kind == "context_compacted":
            self._add(CODE, "Took the oldest answers out of the LLM's view", e, state="note", result=f"{e.get('dropped')} dropped, their figures stay citable")
        elif kind == "attempts_dropped":
            self._add(CODE, "Cleared the attempts that got nowhere from the LLM's view", e, state="note", result=_count(int(e.get("turns") or 0), "reply", "replies"))
        elif kind == "went_on":
            self._add(CODE, "Went on by itself, in a new conversation", e, state="note", result=f"{e.get('dealt_with')} of {e.get('of')} sections done", why=str(e.get("why") or ""))
        elif kind == "run_ended":
            status = str(e.get("status") or "")
            well = status in (L.SUBMITTED, L.CANCELLED)
            self._add(LLM if status == L.SUBMITTED else CODE, ENDINGS.get(status, f"The run ended: {status}."), e, state="note" if well else "broke", why="" if well else str(e.get("why") or ""))
        elif kind in ("run_refused", "run_crashed"):
            self._add(CODE, "The run could not go on", e, state="broke", why=str(e.get("error") or ""))
        elif kind == "workbook_changed":
            self._add(CODE, "Read the workbook again: the file had changed", e, state="note")
        elif kind == "export":
            self._add(CODE, "Made the deck", e, result={"ready": "ready", "review_required": "for review", "blocked": "blocked draft"}.get(str(e.get("status")), ""))
        elif kind == "typed_by_person":
            self._add(YOU, f"Typed the text of {self._name(str(e.get('section') or ''))}", e)
        elif kind == "mark_accepted":
            self._add(YOU, f"Accepted a marked sentence of {self._name(str(e.get('section') or ''))}", e)

    def _reply(self, e: Dict[str, Any]) -> None:
        usage, calls = e.get("usage") or {}, [c for c in e.get("calls") or [] if isinstance(c, dict)]
        tokens = int(usage.get("total_tokens") or 0) or int(usage.get("prompt_tokens") or usage.get("estimated_prompt_tokens") or 0) + int(usage.get("completion_tokens") or 0)
        seconds = float(usage.get("duration") or 0)
        self.model = str(usage.get("model_reported") or self.model)
        self.replies, self.tokens, self.llm_seconds = self.replies + 1, self.tokens + tokens, self.llm_seconds + seconds
        went_on = bool(e.get("cut")) and not calls                           # it wrote to the output limit and did nothing: a wall of text that says one thing
        say = str(e.get("say") or "").strip()
        self._add(LLM, f"chose {_count(len(calls), 'step')}" if calls else "wrote to the output limit and called no tool" if went_on else "called no tool", e,
                  text=say[:L.KEPT] + " ..." if went_on and len(say) > L.KEPT else say, thinking=str(e.get("thinking") or "").strip(),
                  seconds=seconds or None, tokens=tokens, state="refused" if e.get("format_error") else "ok",
                  why=f"The reply could not be read ({e['format_error']}); the LLM was asked again." if e.get("format_error") else "")
        self._queue = [str(c.get("tool") or "") for c in calls]
        self.doing = self._queue[0] if self._queue else ""
        for call in calls:
            section = str((call.get("args") or {}).get("section") or (call.get("args") or {}).get("account") or "")
            if section:
                self.section = section
                if call.get("tool") in ("write_section", "edit_paragraph"):
                    break

    def _call(self, e: Dict[str, Any]) -> None:
        tool, args, out = str(e.get("tool") or ""), e.get("args") or {}, e.get("result") or {}
        ok, broke = bool(e.get("ok")), e.get("code") == "TOOL_FAILED"
        seconds = float(e.get("ms") or 0) / 1000
        self.calls, self.code_seconds = self.calls + 1, self.code_seconds + seconds
        self.refused, self.broke = self.refused + (not ok and not broke), self.broke + broke
        text = ""
        if ok and tool == "write_section":
            text = "\n\n".join(str(p.get("prints") or "") for p in out.get("paragraphs") or [] if isinstance(p, dict))
        elif ok and tool == "edit_paragraph":
            text = str((out.get("paragraph") or {}).get("prints") or "")
        what = WORDS.get(tool, (tool, ""))[0]
        if tool == "submit_report" and not (ok and out.get("accepted")):
            what = "Checked the report before taking it over"
        self._add(CODE, what, e, about=_about(tool, args, self._name), state="ok" if ok else "broke" if broke else "refused",
                  result=("" if "head" in out else _result(tool, args, out)) if ok else "the tool broke" if broke else "refused", why="" if ok else _refusal(out), text=text,
                  seconds=seconds or None, asked=_short(args) if args else "", answered=_short(out), n=int(e.get("n") or 0))
        if self._queue:
            self._queue.pop(0)
        self.doing = self._queue[0] if self._queue else ""

    # -- as HTML ------------------------------------------------------------------------------------------------------------------

    def pieces(self) -> List[str]:
        """The record as pieces of HTML, oldest first. A piece is one line of HTML, which Markdown passes through untouched."""
        while (len(self._pieces) + 1) * PIECE <= len(self.steps):
            at = len(self._pieces) * PIECE
            self._pieces.append("".join(step_html(s) for s in self.steps[at:at + PIECE]))
        rest = self.steps[len(self._pieces) * PIECE:]
        pieces = self._pieces + (["".join(step_html(s) for s in rest)] if rest else [])
        return [f'<div class="fa-steps">{p}</div>' for p in pieces]


def esc(text: Any) -> str:
    """Escaped, and on one line: a blank line would end the HTML block for Markdown."""
    return html.escape(str(text or "")).replace("\r", "").replace("\n", "&#10;")


def seconds_text(seconds: Optional[float]) -> str:
    if seconds is None:
        return ""
    if seconds >= 60:
        return f"{int(seconds // 60)} min {int(seconds % 60):02d} s"
    return f"{seconds:.1f} s" if seconds >= 0.95 else f"{seconds * 1000:.0f} ms"


def tokens_text(tokens: int) -> str:
    return f"{tokens / 1e6:.2f}M tokens" if tokens >= 1e6 else f"{tokens / 1e3:.1f}k tokens" if tokens >= 1000 else f"{tokens} tokens"


def step_html(s: Step) -> str:
    tag = f'<span class="fa-tag fa-{s.who.lower()}">{s.who}</span>'
    meta = " · ".join(v for v in (seconds_text(s.seconds) if s.seconds is not None else "", tokens_text(s.tokens) if s.tokens else "") if v)
    right = f'<span class="fa-meta" title="{esc(s.at)}">{meta}</span>'
    why = f'<div class="fa-why">{esc(s.why)}</div>' if s.why else ""
    if s.who == LLM and s.state != "note":
        said = f'<div class="fa-said">{esc(s.text)}</div>' if s.text else f'<div class="fa-quiet">{esc(s.what)}</div>'
        thought = f'<details class="fa-think"><summary>Its reasoning</summary><div>{esc(s.thinking)}</div></details>' if s.thinking else ""
        return f'<div class="fa-step fa-is-llm">{tag}<div class="fa-body">{said}{thought}{why}</div>{right}</div>'
    if s.who == YOU:
        words = f'<div class="fa-words">{esc(s.text)}</div>' if s.text else ""
        return f'<div class="fa-step fa-is-you">{tag}<div class="fa-body"><b>{esc(s.what)}</b>{words}</div>{right}</div>'
    about = f' <span class="fa-about">{esc(s.about)}</span>' if s.about else ""
    result = f'<span class="fa-result">{esc(s.result)}</span>' if s.result else ""
    line = f'<span class="fa-what">{esc(s.what)}{about}</span>{result}'
    if s.asked or s.answered:
        asked = f'<div class="fa-io">The LLM asked</div><div class="fa-raw">{esc(s.asked)}</div>' if s.asked else ""
        line = f'<details><summary>{line}</summary>{asked}<div class="fa-io">Code answered</div><div class="fa-raw">{esc(s.answered)}</div></details>'
    else:
        line = f'<div class="fa-line">{line}</div>'
    text = f'<div class="fa-text">{esc(s.text)}</div>' if s.text else ""
    return f'<div class="fa-step fa-is-code fa-{s.state}">{tag}<div class="fa-body">{line}{why}{text}</div>{right}</div>'


def who_now(record: Record) -> Tuple[str, str]:
    """(who has the turn, what it is doing) while a run goes on."""
    left = record.again_at - time.time()
    if left > 0:
        return CODE, f"waiting for the model's service, asking again in {left:.0f} s" if record.refusing else f"next request in {left:.0f} s, to stay within the service's limit a minute"
    return (CODE, WORDS.get(record.doing, ("", record.doing))[1]) if record.doing else (LLM, "deciding what to do next")
