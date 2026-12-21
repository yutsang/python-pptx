"""The model client's second door: ordered messages with tool schemas in, the assistant's message with its tool calls out.

The copy of ai/client.py takes one system prompt and one user prompt. The agent loop needs a conversation: the assistant's earlier tool calls,
each with the id the provider gave it, and the result of each. This patch moves the provider-specific part of `_request` (which parameters a
gateway accepts, the workbench retry on a rejected parameter, the thinking switch) into `_send(messages, ...)` so that the old door and the new
one share it, and adds `chat()` beside `get_response()` with the same ledger line and the same response cache.

Run once after dev/port_from_v1.py (exact-text patches: a mismatch stops the script, nothing is half-written)."""
from __future__ import annotations

import sys
from pathlib import Path

TARGET = Path(__file__).resolve().parents[1] / "fdd_agentic" / "ai" / "client.py"

START = "        # Prepare messages\n"
SPLIT = "            response_method = self.client.chat.completions.create\n"
END = "            duration = time.time() - start_time\n            prompt_tokens = getattr(usage, 'prompt_tokens', None) if usage is not None else None\n"
TAIL = "    def _heuristic_response(self, user_prompt: str) -> str:\n"

CALL = '''        # Prepare messages
        messages = [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt}
        ]

        try:
            response, content, usage = self._send(messages, temperature, max_tokens, top_p, frequency_penalty, presence_penalty,
                                                  allow_thinking, reasoning_effort)

'''

SEND_HEAD = '''    def _send(self, messages, temperature, max_tokens, top_p, frequency_penalty, presence_penalty, allow_thinking, reasoning_effort,
              tools=None, tool_choice=None):
        """One request to the provider: (response, content, usage). The parameters each gateway accepts, the workbench retry that drops a
        parameter the gateway names, and the thinking switch are all here, for the one-prompt door (`_request`) and the conversation door
        (`chat`) alike. `tools` is the OpenAI function-tool list; a reply that calls tools is read whole, never as a stream."""
        from .. import offline as _offline
        _offline.note_attempt(f"{self.model_type}:{self.model}")        # counted, and refused when the product is offline
        effective_reasoning_effort = (
            reasoning_effort if reasoning_effort is not None else self.config_details.get('reasoning_effort')
        )
'''

CHAT = '''    @staticmethod
    def _extract_tool_calls(response: Any) -> List[Dict[str, str]]:
        """The tool calls of the reply as the provider wrote them: id, name and the arguments as text (the caller parses, so that a call whose
        arguments are not JSON is a recorded format error and not an exception here)."""
        def get(obj, key):
            return obj.get(key) if isinstance(obj, dict) else getattr(obj, key, None)
        choices = get(response, "choices") or []
        if not choices:
            return []
        message = get(choices[0], "message")
        out: List[Dict[str, str]] = []
        for call in (get(message, "tool_calls") or []) if message is not None else []:
            fn = get(call, "function")
            args = get(fn, "arguments") if fn is not None else ""
            out.append({"id": str(get(call, "id") or ""), "name": str((get(fn, "name") if fn is not None else "") or ""),
                        "arguments": args if isinstance(args, str) else json.dumps(args if args is not None else {}, ensure_ascii=False)})
        return out

    def chat(self, messages: List[Dict[str, Any]], tools: Optional[List[Dict[str, Any]]] = None, tool_choice: Optional[Any] = None,
             temperature: Optional[float] = None, max_tokens: Optional[int] = None, top_p: Optional[float] = None,
             allow_thinking: Optional[bool] = None, reasoning_effort: Optional[str] = None) -> Dict[str, Any]:
        """The conversation door (FDD Agent 2.0). Ordered messages in (system, user, assistant with its tool calls, tool results by call id),
        the assistant's one message out: {"content", "tool_calls": [{"id", "name", "arguments"}], "reasoning_content", "finish_reason"} with the
        same token fields get_response reports. One usage_ledger line per call, served from the response cache when the identical request has
        been answered and the cache is on. Nothing here decides what the model may do: that is the tool registry's business."""
        from .. import usage_ledger
        from . import response_cache

        started = time.time()
        temperature = self.temperature if temperature is None else temperature
        max_tokens = self.max_tokens if max_tokens is None else max_tokens
        top_p = self.top_p if top_p is None else top_p
        base = {"client_agent": self.agent_name, "provider": self.model_type, "model": (self.config_details or {}).get("chat_model")}
        wire = json.dumps(messages, ensure_ascii=False, sort_keys=True, default=str)
        tool_wire = json.dumps(tools or [], ensure_ascii=False, sort_keys=True, default=str)
        estimate = self._estimate_text_tokens(wire) + self._estimate_text_tokens(tool_wire)
        effort = reasoning_effort if reasoning_effort is not None else (self.config_details or {}).get("reasoning_effort")
        cache = response_cache.settings(self.full_config)
        key = None
        if cache is not None:
            key = response_cache.request_key(provider=self.model_type, model=(self.config_details or {}).get("chat_model"), door="chat",
                                             messages=wire, tools=tool_wire, tool_choice=tool_choice, allow_thinking=allow_thinking,
                                             reasoning_effort=effort, temperature=temperature, max_tokens=max_tokens, top_p=top_p)
            entry = response_cache.load(cache, key)
            if entry is not None:
                payload = {"content": str(entry.get("content") or ""), "tool_calls": list(entry.get("tool_calls") or []),
                           "reasoning_content": "", "finish_reason": entry.get("finish_reason"), "prompt_tokens": 0, "completion_tokens": 0,
                           "total_tokens": 0, "token_usage_source": "response_cache", "saved_prompt_tokens": entry.get("prompt_tokens"),
                           "saved_completion_tokens": entry.get("completion_tokens"), "estimated_prompt_tokens": estimate,
                           "model_reported": entry.get("model_reported"), "duration": time.time() - started}
                try:
                    usage_ledger.record_llm_call(**base, ok=True, duration_s=round(time.time() - started, 2), prompt_tokens=0, completion_tokens=0,
                                                 total_tokens=0, estimated_prompt_tokens=estimate, token_source="response_cache",
                                                 saved_prompt_tokens=entry.get("prompt_tokens"), saved_completion_tokens=entry.get("completion_tokens"))
                except Exception:
                    pass
                return payload
        try:
            response, content, usage = self._send(list(messages), temperature, max_tokens, top_p, None, None, allow_thinking, reasoning_effort,
                                                  tools=tools or None, tool_choice=tool_choice)
        except Exception as exc:
            try:
                usage_ledger.record_llm_call(**base, ok=False, duration_s=round(time.time() - started, 2), estimated_prompt_tokens=estimate,
                                             error=f"{type(exc).__name__}: {str(exc)[:300]}")
            except Exception:
                pass
            raise
        calls = self._extract_tool_calls(response)
        choices = getattr(response, "choices", None) or (response.get("choices") if isinstance(response, dict) else None) or []
        first = choices[0] if choices else None
        message = (first.get("message") if isinstance(first, dict) else getattr(first, "message", None)) if first is not None else None
        reasoning = (message.get("reasoning_content") if isinstance(message, dict) else getattr(message, "reasoning_content", None)) if message is not None else None
        finish = (first.get("finish_reason") if isinstance(first, dict) else getattr(first, "finish_reason", None)) if first is not None else None
        reported = getattr(response, "model", None)
        cache_usage = self._read_cache_usage(usage)
        payload = {
            "content": content or "", "tool_calls": calls, "reasoning_content": str(reasoning or ""), "finish_reason": finish,
            "prompt_tokens": getattr(usage, "prompt_tokens", None) if usage is not None else None,
            "completion_tokens": getattr(usage, "completion_tokens", None) if usage is not None else None,
            "total_tokens": getattr(usage, "total_tokens", None) if usage is not None else None,
            "cached_prompt_tokens": cache_usage.get("cached_prompt_tokens") or cache_usage.get("prompt_cache_hit_tokens"),
            "reasoning_tokens": self._read_reasoning_tokens(usage),
            "model_reported": str(reported) if isinstance(reported, str) and reported else None,
            "estimated_prompt_tokens": estimate, "token_usage_source": "provider" if usage is not None else "estimate",
            "duration": time.time() - started,
        }
        try:
            usage_ledger.record_llm_call(**base, ok=True, duration_s=round(time.time() - started, 2), prompt_tokens=payload["prompt_tokens"],
                                         completion_tokens=payload["completion_tokens"], total_tokens=payload["total_tokens"],
                                         cached_prompt_tokens=payload["cached_prompt_tokens"], reasoning_tokens=payload["reasoning_tokens"],
                                         model_reported=payload["model_reported"], estimated_prompt_tokens=estimate,
                                         token_source=payload["token_usage_source"], tool_calls=len(calls))
        except Exception:
            pass
        if cache is not None and key is not None:
            response_cache.store(cache, key, {"content": payload["content"], "tool_calls": calls, "finish_reason": finish,
                                              "prompt_tokens": payload["prompt_tokens"], "completion_tokens": payload["completion_tokens"],
                                              "model_reported": payload["model_reported"], "stored_at": time.time()})
        return payload

'''


def main() -> int:
    text = TARGET.read_text(encoding="utf-8")
    if "def chat(self, messages" in text:
        print("already patched")
        return 0
    for marker in (START, SPLIT, END, TAIL):
        if text.count(marker) != 1:
            print(f"marker not found exactly once: {marker!r}")
            return 1
    a, b, c, d = text.index(START), text.index(SPLIT), text.index(END), text.index(TAIL)
    if not a < b < c < d:
        print("markers out of order")
        return 1
    body = text[b:c]                                     # from the first line inside the try to the line before the duration
    moved = []
    for line in body.rstrip("\n").split("\n"):
        if line.strip() and not line.startswith("    "):
            print(f"unexpected indentation in the moved block: {line!r}")
            return 1
        moved.append(line[4:] if line.strip() else "")
    send = "\n".join(moved).rstrip() + "\n"
    tools_at = "        identity = self._identity_body()\n"
    if send.count(tools_at) != 1:
        print("identity marker not found in the moved block")
        return 1
    send = send.replace(tools_at, "        if tools:\n            params['tools'] = tools\n            if tool_choice is not None:\n"
                                  "                params['tool_choice'] = tool_choice\n" + tools_at)
    stream = "            params['stream'] = True\n"
    read = "            content = self._extract_stream_response_content(response)\n"
    if send.count(stream) != 1 or send.count(read) != 1:
        print("local stream markers not found in the moved block")
        return 1
    send = send.replace(stream, "            params['stream'] = not tools                  # a reply that calls tools is read whole\n")
    send = send.replace(read, "            content = (self._extract_stream_response_content(response) if params['stream']\n"
                              "                       else self._extract_response_content(response))\n")
    old_effort = ("        effective_reasoning_effort = (\n            reasoning_effort if reasoning_effort is not None else self.config_details.get('reasoning_effort')\n        )\n")
    head = text[:a]
    if head.count(old_effort) != 1:
        print("the reasoning-effort line of _request was not found")
        return 1
    head = head.replace(old_effort, "")
    out = head + CALL + text[c:d] + SEND_HEAD + send + "        return response, content, usage\n\n" + CHAT + text[d:]
    if "import json\n" not in out:
        out = out.replace("import os\nimport time\n", "import json\nimport os\nimport time\n", 1)
    compile(out, str(TARGET), "exec")
    TARGET.write_text(out, encoding="utf-8")
    print("patched", TARGET)
    return 0


if __name__ == "__main__":
    sys.exit(main())
