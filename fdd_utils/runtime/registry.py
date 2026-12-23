"""The local tool registry: every tool the agent has, each with its JSON schema, and the one place a call is executed.

A call from the model (native or JSON, it makes no difference here) is looked up, its arguments held to the tool's schema, the session's
permission asked, the handler run, and the outcome written to the session's trace. A handler raises ToolError to refuse with a reason the model
can act on; any other exception is a failed tool, recorded with its type, and the report goes on.

What a call answers is what happened. A tool that changes something decides first and changes last, so a refusal leaves everything as it was, and a change
that was made is never answered with an error, however long the answer would be.

Nothing in this file knows a tool by name. What the agent may do is decided by which tools are registered and by the session they act on."""
from __future__ import annotations

import json
import time
import traceback
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

from ..errors import ToolError

READ, WRITE, CONTROL = "read", "write", "control"
MAX_RESULT_CHARS = 24_000


@dataclass
class Tool:
    name: str
    description: str
    parameters: Dict[str, Any]
    handler: Callable[[Any, Dict[str, Any]], Dict[str, Any]]
    kind: str = READ                     # read: looks; write: changes the report or what the session holds; control: preview, check, submit
    hands_over: bool = False             # submit_report: a control tool that still changes the session (the report is handed over)

    @property
    def changes(self) -> bool:
        """Whether a session opened for reading must not run it."""
        return self.kind == WRITE or self.hands_over

    def schema(self) -> Dict[str, Any]:
        return {"type": "function", "function": {"name": self.name, "description": self.description, "parameters": self.parameters}}


@dataclass
class ToolResult:
    ok: bool
    data: Dict[str, Any] = field(default_factory=dict)
    code: str = ""
    message: str = ""
    repeated: int = 0                    # the number of the earlier identical call, when nothing has changed since
    ms: int = 0

    def wire(self) -> Dict[str, Any]:
        if self.ok:
            return {"ok": True, **self.data}
        out: Dict[str, Any] = {"ok": False, "error": {"code": self.code, "message": self.message}}
        if self.data:
            out["error"]["detail"] = self.data
        return out


def obj(properties: Dict[str, Any], required: Sequence[str] = ()) -> Dict[str, Any]:
    """A JSON-schema object with no other keys allowed (a misspelt argument is told, not ignored)."""
    return {"type": "object", "properties": properties, "required": list(required), "additionalProperties": False}


# -- arguments held to the schema --------------------------------------------------------------------------------------

def _coerce(value: Any, schema: Dict[str, Any], where: str) -> Tuple[Any, str]:
    kind = schema.get("type")
    if value is None:
        return None, "" if schema.get("nullable") else f"{where} is null"
    if kind == "string":
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            value = str(value)
        if not isinstance(value, str):
            return value, f"{where} must be a string"
    elif kind == "integer":
        if isinstance(value, bool):
            return value, f"{where} must be a whole number"
        if isinstance(value, str):
            try:
                value = float(value.strip())
            except ValueError:
                return value, f"{where} must be a whole number"
        if isinstance(value, float):
            if value != int(value):
                return value, f"{where} must be a whole number"
            value = int(value)
        if not isinstance(value, int):
            return value, f"{where} must be a whole number"
    elif kind == "number":
        if isinstance(value, bool):
            return value, f"{where} must be a number"
        if isinstance(value, str):
            try:
                value = float(value.replace(",", "").strip())
            except ValueError:
                return value, f"{where} must be a number"
        if not isinstance(value, (int, float)):
            return value, f"{where} must be a number"
    elif kind == "boolean":
        if isinstance(value, str) and value.strip().lower() in ("true", "false"):
            value = value.strip().lower() == "true"
        if not isinstance(value, bool):
            return value, f"{where} must be true or false"
    elif kind == "array":
        if isinstance(value, (str, int, float, dict)) and not isinstance(value, bool):
            value = [value]                                                  # one item written without the list
        if not isinstance(value, list):
            return value, f"{where} must be a list"
        items = schema.get("items") or {}
        out = []
        for i, item in enumerate(value):
            item, problem = _coerce(item, items, f"{where}[{i}]") if items else (item, "")
            if problem:
                return value, problem
            out.append(item)
        value = out
        if "maxItems" in schema and len(value) > int(schema["maxItems"]):
            return value, f"{where} holds {len(value)} items; at most {schema['maxItems']}"
    elif kind == "object":
        if not isinstance(value, dict):
            return value, f"{where} must be an object"
        value, problem = validate(schema, value, where)
        if problem:
            return value, problem
    if "enum" in schema and value not in schema["enum"]:
        return value, f"{where} must be one of {', '.join(map(str, schema['enum']))}"
    return value, ""


def validate(schema: Dict[str, Any], args: Dict[str, Any], where: str = "") -> Tuple[Dict[str, Any], str]:
    """(the arguments with plain coercions applied, "") or (args, what is wrong). An argument the schema does not name is refused."""
    properties = schema.get("properties") or {}
    prefix = f"{where}." if where else ""
    unknown = [k for k in args if k not in properties]
    if unknown and schema.get("additionalProperties") is False:
        return args, f"unknown argument(s) {', '.join(prefix + str(k) for k in unknown)}; this takes: {', '.join(properties) or 'no arguments'}"
    missing = [k for k in schema.get("required") or [] if args.get(k) in (None, "")]
    if missing:
        return args, f"missing argument(s): {', '.join(prefix + k for k in missing)}"
    out: Dict[str, Any] = {}
    for key, value in args.items():
        if key not in properties:
            out[key] = value
            continue
        if value is None:
            continue                                                         # an optional argument sent as null is an argument not sent
        value, problem = _coerce(value, properties[key], prefix + key)
        if problem:
            return args, problem
        out[key] = value
    return out, ""


def canonical(args: Dict[str, Any]) -> str:
    return json.dumps(args, ensure_ascii=False, sort_keys=True, default=str, separators=(",", ":"))


# -- the registry ----------------------------------------------------------------------------------------------------

class Registry:
    def __init__(self, tools: Sequence[Tool]):
        self.tools: Dict[str, Tool] = {}
        for tool in tools:
            if tool.name in self.tools:
                raise ValueError(f"two tools are named {tool.name}")
            self.tools[tool.name] = tool
        self._answered: Dict[Tuple[str, str], Tuple[int, int]] = {}          # (tool, args) -> (state version, call number)

    def names(self) -> List[str]:
        return list(self.tools)

    def reads(self, name: str) -> bool:
        return name in self.tools and self.tools[name].kind == READ

    def schemas(self, session: Any = None) -> List[Dict[str, Any]]:
        """The tools the session may use now: a session opened read-only is shown no tool that changes it."""
        read_only = bool(getattr(session, "read_only", False))
        return [t.schema() for t in self.tools.values() if not (read_only and t.changes)]

    def run(self, session: Any, call: Any, turn: int = 0) -> ToolResult:
        started = time.time()
        name = str(getattr(call, "name", "") or "")
        args = dict(getattr(call, "args", None) or {})
        tool = self.tools.get(name)
        if tool is None:
            result = ToolResult(False, {"tools": self.names()}, "UNKNOWN_TOOL", f"there is no tool '{name}'")
        elif getattr(call, "error", ""):
            result = ToolResult(False, {}, "BAD_CALL", f"{call.error}: send the call again with its arguments as a JSON object")
        else:
            args, problem = validate(tool.parameters, args)
            if problem:
                result = ToolResult(False, {}, "BAD_ARGS", problem)
            elif tool.changes and getattr(session, "read_only", False):
                result = ToolResult(False, {}, "READ_ONLY", "this session is open for reading and export only: nothing in it can be changed")
            else:
                result = self._execute(session, tool, args)
        result.ms = int((time.time() - started) * 1000)
        number = session.record_tool(turn=turn, tool=name, args=args, result=result) if hasattr(session, "record_tool") else 0
        if result.ok and tool is not None and tool.kind == READ:
            key = (name, canonical(args))
            before = self._answered.get(key)
            version = int(getattr(session, "state_version", 0))
            if before is not None and before[0] == version:
                result.repeated = before[1]
            else:
                self._answered[key] = (version, number)
        return result

    def _execute(self, session: Any, tool: Tool, args: Dict[str, Any]) -> ToolResult:
        try:
            data = tool.handler(session, args)
        except ToolError as exc:
            return ToolResult(False, dict(getattr(exc, "data", None) or {}), str(getattr(exc, "code", "REFUSED")), str(getattr(exc, "message", exc)))
        except Exception as exc:                                             # noqa: BLE001 -- a failed tool is a result the agent can read, and the report goes on
            if hasattr(session, "log"):
                session.log("tool_failed", tool=tool.name, error=f"{type(exc).__name__}: {exc}", trace=traceback.format_exc()[-1500:])
            return ToolResult(False, {}, "TOOL_FAILED", f"{tool.name} broke while it ran ({type(exc).__name__}: {str(exc)[:200]}). That is a fault of the tool, not of your "
                                                        "arguments, and the same call will fail again. Look another way, or go on with the evidence you have and record what stays open")
        if not isinstance(data, dict):
            data = {"value": data}
        size = len(json.dumps(data, ensure_ascii=False, default=str))
        if size > MAX_RESULT_CHARS and tool.changes:                         # it is done: said to have failed, it would be sent again (the review of 416a7f4)
            data = {k: v for k, v in data.items() if len(json.dumps(v, ensure_ascii=False, default=str)) <= 300}
            data["answer_not_shown"] = f"done as you sent it. The full answer is {size} characters, over the limit of {MAX_RESULT_CHARS}: read back what you need of it, or send less at a time"
        elif size > MAX_RESULT_CHARS:
            return ToolResult(False, {"chars": size, "limit": MAX_RESULT_CHARS}, "RESULT_TOO_LARGE",
                              f"the result is {size} characters, over the limit of {MAX_RESULT_CHARS}: ask for less (a narrower range, a page, one account)")
        if tool.kind == WRITE and hasattr(session, "touch"):
            session.touch()
        return ToolResult(True, data)
