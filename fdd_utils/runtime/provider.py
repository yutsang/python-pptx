"""One model per report, behind one door.

The loop keeps a conversation in its own plain shape (system, user, the assistant's calls, each tool's result). A *protocol* writes that
conversation on the wire and reads the reply back; a *backend* answers the wire messages. There are two protocols and they give the loop the
same Turn:

  native   the provider's own tool calling (OpenAI function tools: the reply carries tool_calls, each with the id the provider gave it)
  json     one JSON action object per reply, for a gateway that has no tool calling: {"say": "...", "calls": [{"tool": "...", "args": {...}}]}

Whichever it is, the calls go to the same registry, the same permissions, the same session. A reply that cannot be read is a recorded format
error the model is told about; nothing falls back to a writer of plain text.

The backends: ClientBackend (the configured provider, through ai/client.py `chat`) and ScriptedBackend (a policy function standing in for the
model: the tests and the offline demo). A scripted policy sees only what was on the wire, so what the context manager dropped it cannot see
either."""
from __future__ import annotations

import json
import re
import ssl
import time
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

from .. import offline

NATIVE, JSON = "native", "json"

JSON_RULES = (
    "HOW TO ACT\n"
    "This gateway has no tool calling, so every reply you give is ONE JSON object and nothing else:\n"
    '{"say": "<one short line: what you are doing and why>", "calls": [{"tool": "<tool name>", "args": {<arguments>}}]}\n'
    "- `calls` holds one or more tool calls; they run in the order written and their results come back in the next message.\n"
    "- No text before or after the object, no code fence. Strings are JSON strings: a line break inside one is written \\n.\n"
    "- The report is finished only through the tool `submit_report`.\n"
)


@dataclass
class ToolCall:
    id: str
    name: str
    args: Dict[str, Any] = field(default_factory=dict)
    error: str = ""                 # why the call as the model wrote it could not be read ("" = readable)
    raw: str = ""                   # the arguments as the model wrote them, kept for the wire echo and the trace


@dataclass
class Turn:
    text: str = ""
    calls: List[ToolCall] = field(default_factory=list)
    usage: Dict[str, Any] = field(default_factory=dict)
    format_error: str = ""          # the whole reply could not be read as the protocol asks
    protocol: str = ""
    reasoning: str = ""
    finish: str = ""


class ProviderError(RuntimeError):
    """The provider did not answer (after the retries). The loop saves what it has and stops."""


class Stopped(Exception):
    """A person stopped the run while it waited to ask the provider again."""


# -- reading a JSON action object -------------------------------------------------------------------------------------

def _first_object(text: str) -> Optional[str]:
    """The first balanced {...} of the text, braces inside strings not counted."""
    start = text.find("{")
    while start != -1:
        depth, in_string, escaped = 0, False, False
        for i in range(start, len(text)):
            ch = text[i]
            if in_string:
                if escaped:
                    escaped = False
                elif ch == "\\":
                    escaped = True
                elif ch == '"':
                    in_string = False
                continue
            if ch == '"':
                in_string = True
            elif ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    return text[start:i + 1]
        start = text.find("{", start + 1)
    return None


def parse_json_reply(text: str) -> Tuple[str, List[Dict[str, Any]], str]:
    """(say, calls, error) from a reply written under the json protocol. Read generously (a code fence, a thinking block, a single call
    written without the list); what cannot be read is an error with the reason, never a guess."""
    from ..ai import strip_thinking
    body = strip_thinking(str(text or "")).strip()
    if not body:
        return "", [], "the reply was empty: answer with one JSON object {\"say\": ..., \"calls\": [...]}"
    found = _first_object(body)
    if found is None:
        return body[:400], [], "the reply holds no JSON object: answer with one JSON object {\"say\": ..., \"calls\": [...]} and nothing else"
    try:
        data = json.loads(found)
    except Exception as exc:                                                 # noqa: BLE001
        return body[:400], [], f"the JSON object of the reply could not be read ({str(exc)[:120]}): write it again, strings in double quotes, a line break as \\n"
    if not isinstance(data, dict):
        return body[:400], [], "the reply's JSON is not an object"
    say = str(data.get("say") or data.get("thought") or "")
    raw_calls = data.get("calls")
    if raw_calls is None and (data.get("tool") or data.get("name")):
        raw_calls = [data]                                                   # a single call written without the list
    if raw_calls is None:
        raw_calls = data.get("actions") or []
    if isinstance(raw_calls, dict):
        raw_calls = [raw_calls]
    if not isinstance(raw_calls, list):
        return say, [], "`calls` is not a list"
    calls: List[Dict[str, Any]] = []
    for item in raw_calls:
        if not isinstance(item, dict):
            calls.append({"tool": "", "args": {}, "error": "a call is not an object", "raw": str(item)[:200]})
            continue
        name = str(item.get("tool") or item.get("name") or "")
        args = item.get("args", item.get("arguments", {}))
        if isinstance(args, str):
            try:
                args = json.loads(args) if args.strip() else {}
            except Exception:                                                # noqa: BLE001
                calls.append({"tool": name, "args": {}, "error": "the call's args are a string that is not JSON", "raw": args[:300]})
                continue
        if args is None:
            args = {}
        if not isinstance(args, dict):
            calls.append({"tool": name, "args": {}, "error": "the call's args are not an object", "raw": str(args)[:300]})
            continue
        calls.append({"tool": name, "args": args})
    return say, calls, ""


# -- the two protocols -----------------------------------------------------------------------------------------------

def _dump(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, default=str, separators=(",", ":"))


def wire_native(conversation: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    for e in conversation:
        role = e["role"]
        if role in ("system", "user"):
            out.append({"role": role, "content": str(e.get("text") or "")})
        elif role == "assistant":
            message: Dict[str, Any] = {"role": "assistant", "content": str(e.get("text") or "")}
            calls = e.get("calls") or []
            if calls:
                message["tool_calls"] = [{"id": c["id"], "type": "function",
                                          "function": {"name": c["name"], "arguments": c.get("raw") or _dump(c.get("args") or {})}} for c in calls]
            if e.get("reasoning") and e.get("echo_reasoning"):
                message["reasoning_content"] = e["reasoning"]
            out.append(message)
        elif role == "tool":
            out.append({"role": "tool", "tool_call_id": e["id"], "content": _dump(e.get("result"))})
    return out


def tool_catalogue(schemas: Sequence[Dict[str, Any]]) -> str:
    """The tools as the json protocol shows them: name, what it does, its arguments' schema."""
    lines = ["TOOLS"]
    for s in schemas:
        fn = s.get("function") or s
        lines.append(f"- {fn['name']}: {fn.get('description', '')}\n  args schema: {_dump(fn.get('parameters') or {})}")
    return "\n".join(lines)


def wire_json(conversation: Sequence[Dict[str, Any]], schemas: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    pending: List[Dict[str, Any]] = []

    def flush() -> None:
        if pending:
            out.append({"role": "user", "content": "TOOL RESULTS\n" + _dump(list(pending))})
            pending.clear()

    for e in conversation:
        role = e["role"]
        if role == "tool":
            pending.append({"id": e["id"], "tool": e["name"], "result": e.get("result")})
            continue
        flush()
        if role == "system":
            out.append({"role": "system", "content": str(e.get("text") or "") + "\n\n" + JSON_RULES + "\n" + tool_catalogue(schemas)})
        elif role == "user":
            out.append({"role": "user", "content": str(e.get("text") or "")})
        elif role == "assistant":
            calls = [{"tool": c["name"], "args": c.get("args") or {}} for c in (e.get("calls") or [])]
            out.append({"role": "assistant", "content": e.get("raw_reply") or _dump({"say": str(e.get("text") or ""), "calls": calls})})
    flush()
    return out


# -- backends --------------------------------------------------------------------------------------------------------

class ClientBackend:
    """The configured provider. `native_tools` is what the provider block of config.yml says (tool_calls: native | json | auto)."""

    def __init__(self, client: Any, *, max_tokens: Optional[int] = None, temperature: Optional[float] = None,
                 allow_thinking: Optional[bool] = None, reasoning_effort: Optional[str] = None):
        self.client = client
        details = getattr(client, "config_details", None) or {}
        declared = str(details.get("tool_calls") or "auto").strip().lower()
        self.native_tools: Optional[bool] = True if declared == "native" else False if declared == "json" else None
        self.echo_reasoning = bool(details.get("echo_reasoning", False))
        self.provider = str(getattr(client, "model_type", "") or "")
        self.model = str(details.get("chat_model") or getattr(client, "model", "") or "")
        self.name = f"{self.provider}:{self.model}"
        self.max_tokens, self.temperature = max_tokens, temperature
        self.allow_thinking, self.reasoning_effort = allow_thinking, reasoning_effort
        self.scripted = False

    def send(self, messages: List[Dict[str, Any]], tools: Optional[List[Dict[str, Any]]]) -> Dict[str, Any]:
        return self.client.chat(messages, tools=tools, max_tokens=self.max_tokens, temperature=self.temperature,
                                allow_thinking=self.allow_thinking, reasoning_effort=self.reasoning_effort)


def read_wire(messages: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Wire messages of either protocol as one plain list a policy can read: {"role": "system" | "user", "text"}, {"role": "assistant",
    "say", "calls": [{"tool", "args"}]}, {"role": "tool", "tool", "args", "result"}. A tool result is matched to its call by id (native) or by
    position (json), so the policy sees which question each answer belongs to."""
    out: List[Dict[str, Any]] = []
    calls_by_id: Dict[str, Dict[str, Any]] = {}
    last_calls: List[Dict[str, Any]] = []
    for m in messages:
        role, content = m.get("role"), m.get("content")
        if role == "system":
            out.append({"role": "system", "text": str(content or "")})
        elif role == "assistant":
            calls: List[Dict[str, Any]] = []
            if m.get("tool_calls"):
                for c in m["tool_calls"]:
                    fn = c.get("function") or {}
                    try:
                        args = json.loads(fn.get("arguments") or "{}")
                    except Exception:                                        # noqa: BLE001
                        args = {}
                    call = {"tool": fn.get("name"), "args": args if isinstance(args, dict) else {}}
                    calls_by_id[str(c.get("id"))] = call
                    calls.append(call)
                say = str(content or "")
            else:
                say, parsed, _error = parse_json_reply(str(content or ""))
                calls = [{"tool": c.get("tool"), "args": c.get("args") or {}} for c in parsed]
            last_calls = calls
            out.append({"role": "assistant", "say": say, "calls": calls})
        elif role == "tool":
            call = calls_by_id.get(str(m.get("tool_call_id")), {})
            try:
                result = json.loads(content) if isinstance(content, str) else content
            except Exception:                                                # noqa: BLE001
                result = {"text": str(content)}
            out.append({"role": "tool", "tool": call.get("tool"), "args": call.get("args") or {}, "result": result})
        elif role == "user":
            text = str(content or "")
            if text.startswith("TOOL RESULTS\n"):
                try:
                    items = json.loads(text[len("TOOL RESULTS\n"):])
                except Exception:                                            # noqa: BLE001
                    items = []
                for i, item in enumerate(items if isinstance(items, list) else []):
                    call = last_calls[i] if i < len(last_calls) else {}
                    out.append({"role": "tool", "tool": item.get("tool") or call.get("tool"), "args": call.get("args") or {}, "result": item.get("result")})
            else:
                out.append({"role": "user", "text": text})
    return out


def _estimate_tokens(text: str) -> int:
    cjk = sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")
    return int(cjk + (len(text) - cjk) / 3.6) + 1


class ScriptedBackend:
    """A policy function in the model's place. It is called with what was on the wire (read_wire) and the tool names, and answers
    {"say": str, "calls": [{"tool", "args"}]}; {"raw": "<text>"} sends that text as the whole reply (a model that breaks the format), and
    {"calls": [{"tool", "raw": "<bad arguments>"}]} writes a native call whose arguments are not JSON; "cut": True says the reply stopped at
    the output limit (finish_reason "length"), as a provider reports it. It answers in the shape of the protocol it was asked in, so the same
    policy runs under both."""

    def __init__(self, policy: Callable[[List[Dict[str, Any]], List[str]], Dict[str, Any]], name: str = "offline-scripted",
                 native_tools: Optional[bool] = True):
        self.policy = policy
        self.native_tools = native_tools
        self.provider, self.model, self.name = "scripted", name, f"scripted:{name}"
        self.echo_reasoning = False
        self.scripted = True
        self.sent = 0
        self._ids = 0

    def send(self, messages: List[Dict[str, Any]], tools: Optional[List[Dict[str, Any]]]) -> Dict[str, Any]:
        self.sent += 1
        view = read_wire(messages)
        if tools is not None:
            names = [str((t.get("function") or t).get("name")) for t in tools]
        else:                                                                # the json protocol lists the tools in the system message
            names = [line[2:].split(":", 1)[0] for line in "\n".join(m["content"] for m in messages if m["role"] == "system").split("\n")
                     if line.startswith("- ") and ":" in line]
        answer = self.policy(view, names) or {}
        prompt = sum(_estimate_tokens(str(m.get("content") or "") + _dump(m.get("tool_calls") or "")) for m in messages)
        if "raw" in answer:
            content, tool_calls = str(answer["raw"]), []
        elif tools is not None:
            tool_calls = []
            for c in answer.get("calls") or []:
                self._ids += 1
                tool_calls.append({"id": f"call_{self._ids}", "name": str(c.get("tool") or ""),
                                   "arguments": c["raw"] if "raw" in c else _dump(c.get("args") or {})})
            content = str(answer.get("say") or "")
        else:
            content = _dump({"say": str(answer.get("say") or ""), "calls": [{"tool": c.get("tool"), "args": c.get("args") or {}}
                                                                              for c in (answer.get("calls") or [])]})
            tool_calls = []
        completion = _estimate_tokens(content + _dump(tool_calls))
        return {"content": content, "tool_calls": tool_calls, "reasoning_content": "",
                "finish_reason": "length" if answer.get("cut") else "tool_calls" if tool_calls else "stop",
                "prompt_tokens": prompt, "completion_tokens": completion, "total_tokens": prompt + completion,
                "token_usage_source": "scripted", "model_reported": self.model, "duration": 0.0}


# -- the provider: one backend, one protocol for the report -------------------------------------------------------------

_TRANSIENT = ("timeout", "timed out", "temporarily", "500", "502", "503", "504", "connection", "overloaded")
_NO_TOOLS = ("tools", "tool_choice", "tool calls", "function call", "functions")

# 2026-12-22, a real databook on the company's gateway: `RateLimitError: Error code: 429`, and the report ended at 0 of 22 sections. A limit is counted
# over a minute or more, and the run gave it six seconds (2 + 4) before it threw the report away. A small request to the same model went through right after.
#: the pauses before a request refused for a rate limit is sent again (seconds; the last one repeats). The provider can ask for longer, not for shorter: one that
#: answered each time with a Retry-After of nearly nothing was asked again tens of thousands of times in the ten minutes below, and each refusal was written into
#: the report's file (the review of e49c431). Thirteen requests at most, as it is now
LIMIT_PAUSES = (5, 10, 20, 40, 60)
#: how long one request is tried again for, all its pauses together (seconds)
LIMIT_PATIENCE = 600
#: ... and for a refusal that says the quota is used up, from a service that has answered nothing yet in this run. "insufficient_quota" is a limit of the minute with
#: one provider (Alibaba Cloud's error codes, read 2026-12-23: "TPS/TPM triggered throttling") and the end of the credit with another (OpenAI), in the same
#: words, so it is given the time a minute's limit needs. One that has answered in this run has credit, and is waited for like any other limit.
QUOTA_PATIENCE = 180
#: what waiting does not mend although it comes as a 429: the providers' codes for a bill, a budget, a credit or a purchase, and, for those that have no code for
#: it, words that say the account or its plan is closed: "Account balance is insufficient or the account has been disabled" (Kimi), "您的账户已欠费，请充值后重试"
#: (Zhipu), from their lists of errors as read 2026-12-23. "Check your plan and billing details" is no such words, since a limit of the minute says it too, and
#: neither is an account that is held up for a moment. The review of 02033ff: "insufficient_quota: account billing disabled" was waited for nine minutes
_UNPAID = re.compile(r"(prepaid|postpaid)_?bill_?overdue|commodity_?not_?purchased|budget_?limit_?exceeded|billing_hard_limit_reached|billing_not_active|free allocated quota exceeded"
                     r"|credit_balance_exhausted|(organization|project|api_key)_spend_limit_exceeded|organization_usage_limit_exceeded"
                     r"|\b(billing|account|subscription|plan|credits?|balance)\b[^.;\n\"'{}]{0,40}(?<!temporarily )\b(disabled|deactivated|suspended|inactive|not active|expired|overdue|depleted)\b"
                     r"|\binsufficient (account )?(balance|credits?|funds)\b|\b(balance|credits?|funds) (is|are) insufficient\b"
                     r"|欠费|余额不足|(账户|账号|套餐)已?被?(到期|失效|停用|冻结|锁定)", re.I)
_QUOTA = re.compile(r"insufficient_quota|allocation_?quota", re.I)


def _words(exc: Exception) -> str:
    """All a refusal says: the SDK's message, the code it read out of the answer, and the answer."""
    return " ".join((str(exc), str(getattr(exc, "code", "") or ""), _said(exc).get("body", "")))


def _limited(exc: Exception) -> bool:
    """Whether the provider refused the request for a rate limit. A gateway can hand on the limit of the service behind it inside an answer of its own
    ("Error code: 500 - ... HTTP 429 - ... Throttling.RateQuota", seen on 2026-12-17)."""
    status = getattr(exc, "status_code", None)
    return status == 429 or ((status is None or status >= 500) and bool(re.search(r"\b429\b|rate.?limit|throttl|too many requests", str(exc), re.I)))


def _certificate(exc: Optional[BaseException]) -> str:
    """Why the service's certificate was not accepted, "" when that is not what went wrong. The SDK says "Connection error." of it; the reason is in what caused it."""
    seen: List[int] = []
    while exc is not None and id(exc) not in seen:
        if isinstance(exc, ssl.SSLCertVerificationError):
            return str(getattr(exc, "verify_message", "") or exc)
        seen.append(id(exc))
        exc = exc.__cause__ or exc.__context__
    return ""


def _asked_to_wait(exc: Exception) -> float:
    """The seconds the provider asks for (Retry-After), 0 when it does not say."""
    headers = getattr(getattr(exc, "response", None), "headers", None) or {}
    for name, unit in (("retry-after-ms", 0.001), ("retry-after", 1.0)):
        try:
            return max(0.0, float(headers.get(name)) * unit)
        except (TypeError, ValueError):                                      # not there, or a date
            continue
    return 0.0


def _said(exc: Exception) -> Dict[str, str]:
    """What the refusal carries besides its number: the headers that speak of a limit, and its own words. Kept for the person who has to find out
    which limit it was."""
    response = getattr(exc, "response", None)
    said = {str(k).lower(): str(v)[:120] for k, v in dict(getattr(response, "headers", None) or {}).items() if re.search(r"retry|limit|quota|throttl", str(k), re.I)}
    try:
        words = " ".join(str(response.text).split())[:300]
    except Exception:                                                        # noqa: BLE001 -- no answer to read, or one that was never read off the wire
        words = ""
    return {**said, **({"body": words} if words else {})}


def in_short(events: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """What became of the requests that were not answered, one entry for each kind, for the report's file: how many, how long was waited, and what the last one
    said. Each of them is in the log."""
    out: List[Dict[str, Any]] = []
    for kind in dict.fromkeys(e["event"] for e in events):
        of = [e for e in events if e["event"] == kind]
        sizes = [e["request_tokens"] for e in of if "request_tokens" in e]
        out.append({"event": kind, "times": len(of), "in_a_row": max(e.get("attempt") or 1 for e in of), "waited": round(sum(e.get("seconds") or 0 for e in of), 1),
                    **({"requests_of": [min(sizes), max(sizes)]} if sizes else {}), **{k: of[-1][k] for k in ("to", "why", "said") if k in of[-1]}})
    return out


def _sleep(seconds: float, _event: Dict[str, Any]) -> bool:
    time.sleep(seconds)
    return True


class Provider:
    def __init__(self, backend: Any, protocol: str = "auto", retries: int = 4, pause: float = 2.0):
        self.backend = backend
        self.requested = protocol if protocol in (NATIVE, JSON) else "auto"
        native = getattr(backend, "native_tools", None)
        self.protocol = self.requested if self.requested != "auto" else (JSON if native is False else NATIVE)
        self.may_switch = self.requested == "auto" and native is None
        self.retries, self.pause = max(0, int(retries)), float(pause)
        self.events: List[Dict[str, Any]] = []
        self.calls = 0
        self._json_ids = 0

    @property
    def name(self) -> str:
        return str(getattr(self.backend, "name", "model"))

    @property
    def scripted(self) -> bool:
        return bool(getattr(self.backend, "scripted", False))

    def _send(self, conversation: Sequence[Dict[str, Any]], schemas: Sequence[Dict[str, Any]]) -> Dict[str, Any]:
        if self.protocol == NATIVE:
            if getattr(self.backend, "echo_reasoning", False):
                conversation = [dict(e, echo_reasoning=True) if e.get("role") == "assistant" else e for e in conversation]
            return self.backend.send(wire_native(conversation), list(schemas))
        return self.backend.send(wire_json(conversation, schemas), None)

    def complete(self, conversation: Sequence[Dict[str, Any]], schemas: Sequence[Dict[str, Any]], hold: Callable[[float, Dict[str, Any]], bool] = _sleep,
                 ready: Callable[[], None] = lambda: None) -> Turn:
        """The model's next turn. Raises ProviderError when the provider does not answer, offline.ProviderBlocked when offline. `hold(seconds, event)` waits
        before the request is sent again, and answers False when a person stopped the run meanwhile (Stopped). `ready()` is called right before each time the
        conversation leaves, the first and every one after it, and raises when it may not leave as it is."""
        attempt = refused = 0
        waited = 0.0
        while True:
            ready()
            try:
                reply = self._send(conversation, schemas)
                break
            except offline.ProviderBlocked:
                raise
            except Exception as exc:                                         # noqa: BLE001
                message = f"{type(exc).__name__}: {exc}"
                low = message.lower()
                untrusted = _certificate(exc)
                if untrusted:                                                # another try meets the same certificate
                    block = getattr(self.backend, "provider", "") or "the provider"
                    raise ProviderError(f"The certificate of the service could not be verified ({untrusted}), so nothing was sent to it. Either the address in config.yml is not the service's, or the "
                                        "company's network puts a certificate of its own in between that this machine does not trust. Ask IT for the company's root certificate, as a file, and "
                                        f"name the file in config.yml under {block}:  ca_file: \"<the file>\".  verify_tls: false  there turns the check off, for a network you trust") from exc
                if self.protocol == NATIVE and self.may_switch and self.calls == 0 and any(w in low for w in _NO_TOOLS):
                    # the gateway refused the tools parameter on the report's first request: the json protocol, into the same runner, and said
                    self.protocol, self.may_switch = JSON, False
                    self.events.append({"event": "protocol", "to": JSON, "why": f"the provider refused native tool calling: {message[:240]}"})
                    continue
                if _limited(exc):
                    if _UNPAID.search(_words(exc)):
                        raise ProviderError("The service refuses because of the account's bill, budget or plan, and waiting does not change that. Whoever holds the account has to look at it; "
                                            f"Continue goes on from here afterwards ({message[:300]})") from exc
                    refused += 1
                    quota = bool(_QUOTA.search(_words(exc))) and not self.calls
                    wait = max(_asked_to_wait(exc), LIMIT_PAUSES[min(refused, len(LIMIT_PAUSES)) - 1])
                    event = {"event": "limited", "attempt": refused, "seconds": round(wait, 1), "why": message[:200], "said": _said(exc), "request_tokens": self._size(conversation, schemas)}
                    if waited + wait > (min(QUOTA_PATIENCE, LIMIT_PATIENCE) if quota else LIMIT_PATIENCE):
                        self.events.append(dict(event, seconds=0))
                        raise ProviderError(self._gave_up(event, waited, wait) + (". It says the quota is used up, and a limit of the minute would have passed by now: "
                                                                                  "look at the credit and the plan of the account" if quota else "")) from exc
                    waited += wait
                else:
                    attempt += 1
                    status = getattr(exc, "status_code", None)
                    passing = status in (408, 409) or status >= 500 if isinstance(status, int) else any(w in low for w in _TRANSIENT)
                    if attempt > self.retries or not passing:
                        raise ProviderError(message[:500]) from exc
                    wait = self.pause * 2 ** (attempt - 1)
                    event = {"event": "retry", "attempt": attempt, "seconds": round(wait, 1), "why": message[:200]}
                self.events.append(event)
                if not hold(wait, event):
                    raise Stopped() from exc
        self.calls += 1
        self.may_switch = False
        return self._read(reply)

    @staticmethod
    def _size(conversation: Sequence[Dict[str, Any]], schemas: Sequence[Dict[str, Any]]) -> int:
        return _estimate_tokens(_dump([{k: v for k, v in e.items() if k in ("text", "calls", "result")} for e in conversation]) + _dump(list(schemas)))

    @staticmethod
    def _gave_up(event: Dict[str, Any], waited: float, wait: float) -> str:
        """Why no more is waited, for the person who has to decide what to do."""
        tries = f" {event['attempt']} times over {waited / 60:.0f} minutes" if event["attempt"] > 1 else ""
        return (f"The service limits how much may be asked of it, and refused the request{tries} ({event['why']}; the request was about {event['request_tokens']:,} tokens). "
                "The settings are not what is wrong. " + (f"It asks to wait {wait / 60:.0f} minutes. " if wait > LIMIT_PAUSES[-1] else "")
                + "Continue goes on from here once the limit has passed; another model may have a limit of its own")

    def _read(self, reply: Dict[str, Any]) -> Turn:
        usage = {k: reply.get(k) for k in ("prompt_tokens", "completion_tokens", "total_tokens", "cached_prompt_tokens", "reasoning_tokens",
                                           "estimated_prompt_tokens", "token_usage_source", "model_reported", "duration")}
        turn = Turn(text=str(reply.get("content") or ""), usage=usage, protocol=self.protocol, reasoning=str(reply.get("reasoning_content") or ""),
                    finish=str(reply.get("finish_reason") or ""))
        if self.protocol == NATIVE:
            from ..ai import strip_thinking
            turn.text = strip_thinking(turn.text).strip()
            for c in reply.get("tool_calls") or []:
                raw = str(c.get("arguments") or "")
                call = ToolCall(id=str(c.get("id") or ""), name=str(c.get("name") or ""), raw=raw)
                try:
                    args = json.loads(raw) if raw.strip() else {}
                    if not isinstance(args, dict):
                        raise ValueError("the arguments are not a JSON object")
                    call.args, call.raw = args, ""
                except Exception as exc:                                     # noqa: BLE001
                    call.error = f"the arguments of the call are not a JSON object ({str(exc)[:100]})"
                if not call.id:
                    self._json_ids += 1
                    call.id = f"call_x{self._json_ids}"
                turn.calls.append(call)
            return turn
        say, calls, error = parse_json_reply(turn.text)
        raw_reply = turn.text
        turn.text, turn.format_error = say, error
        for c in calls:
            self._json_ids += 1
            turn.calls.append(ToolCall(id=f"c{self._json_ids}", name=str(c.get("tool") or ""), args=dict(c.get("args") or {}),
                                       error=str(c.get("error") or ""), raw=str(c.get("raw") or "")))
        if error:
            turn.reasoning = turn.reasoning or ""
            turn.text = say or raw_reply[:400]
        return turn


def provider_for(config: Dict[str, Any], provider: str, model: Optional[str], language: str = "Eng", *, settings: Optional[Dict[str, Any]] = None,
                 config_path: Optional[str] = None) -> Provider:
    """The provider of a report: the model the person chose, and nothing else for the whole of it."""
    from ..ai import AIClient
    settings = settings or {}
    client = AIClient(model_type=provider, agent_name="fdd_agent", language=language, config_path=config_path, model_name=model)
    if hasattr(client.client, "with_options"):
        client.client = client.client.with_options(max_retries=0)             # the SDK sends a refused request twice more by itself within two seconds: here each is seen, and waited for
    backend = ClientBackend(client, max_tokens=settings.get("max_tokens"), temperature=settings.get("temperature"),
                            allow_thinking=settings.get("allow_thinking"), reasoning_effort=settings.get("reasoning_effort"))
    return Provider(backend, protocol=str(settings.get("tool_protocol") or "auto"), retries=int(settings.get("retries", 4)))
