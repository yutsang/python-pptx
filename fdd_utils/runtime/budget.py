"""What one run may spend: model calls, tokens and time. A person who presses Continue gives the report another run, with a budget of its own.

The budget is a guard against a run that does not end, and the room a person gave the agent; it is not a plan. Nothing here says how many
lookups an account deserves: the agent spends the budget where it judges the report needs it. When it runs out the loop stops, the report is
saved as it stands and the delivery says the run did not finish."""
from __future__ import annotations

import threading
import time
from typing import Any, Dict, List, Optional, Sequence, Tuple

#: room for a whole databook in one conversation (every call sends the conversation again, so tokens grow faster than calls); config.yml's agent.budget sets its own
DEFAULTS = {"model_calls": 200, "tokens": 12_000_000, "minutes": 60}

# 2026-12-23: a run asked for 1,162,637 tokens in its first minute and was refused at the next request, which was about 70,000. The provider allows 1,200,000 a
# minute for that model, whatever part of them it had cached, and for everybody who uses the account together.
#: the tokens a run asks for in any minute, two thirds of that: the rest is for the others, and for what cannot be known before the provider has counted
PER_MINUTE = 800_000


#: what this process has asked of each model, as [when it was answered, tokens], with None for "when" while it is not answered yet. The limit is the account's,
#: so every run of the process counts, and a run that is continued counts what the one before it asked (2026-12-23: a Continue began at nothing, asked
#: 1,148,353 in a minute and was refused)
_ASKED: Dict[str, List[Any]] = {}
_ROOM = threading.Lock()


def asked_of(model: str) -> List[Any]:
    return _ASKED.setdefault(model, [])


def reserve(asked: List[Any], now: float, coming: int, per_minute: int) -> Tuple[float, Optional[List[Any]]]:
    """Room in the minute for a request of `coming` tokens: (0, its entry in `asked`) when it may be sent now, else (the seconds to wait before asking again,
    None). Looked up and taken in one step. Until 2026-12-23 a request was counted when it was answered, so two reports of one server looked at the same
    moment, each saw room, and both were sent (the review of 416a7f4)."""
    with _ROOM:
        asked[:] = [e for e in asked if e[0] is None or now - e[0] < 60]
        wait = pause(asked, now, coming, per_minute)
        if wait > 0.01:
            return wait, None
        entry: List[Any] = [None, coming]
        asked.append(entry)
        return 0.0, entry


def settle(asked: List[Any], entry: List[Any], now: Optional[float] = None, tokens: int = 0) -> None:
    """What a reserved request came to: answered now, with so many tokens, or (no `now`) never answered, and its room is free again."""
    with _ROOM:
        if now is None:
            asked[:] = [e for e in asked if e is not entry]
        else:
            entry[:] = [now, tokens]


def pause(asked: Sequence[Any], now: float, coming: int, per_minute: int) -> float:
    """The seconds to hold a request of `coming` tokens back so that it and those of the minute before it, `asked` as (when, tokens), stay within
    `per_minute`. A request that is larger than that by itself is held until the minute is empty, and sent. One that is not answered yet counts as now."""
    lately = sorted((now if at is None else at, tokens) for at, tokens in asked if at is None or now - at < 60)
    held, wait = sum(tokens for _, tokens in lately), 0.0
    for at, tokens in lately:
        if held + coming <= per_minute:
            break
        held, wait = held - tokens, at + 60 - now
    return wait


class Budget:
    def __init__(self, model_calls: Optional[int] = None, tokens: Optional[int] = None, minutes: Optional[float] = None, spent: Optional[Dict[str, Any]] = None):
        self.max_calls = int(model_calls if model_calls is not None else DEFAULTS["model_calls"])
        self.max_tokens = int(tokens if tokens is not None else DEFAULTS["tokens"])
        self.max_seconds = float(minutes if minutes is not None else DEFAULTS["minutes"]) * 60.0
        spent = spent or {}
        self.calls = int(spent.get("calls") or 0)
        self.prompt_tokens = int(spent.get("prompt_tokens") or 0)
        self.completion_tokens = int(spent.get("completion_tokens") or 0)
        self.seconds = float(spent.get("seconds") or 0.0)
        self._started = time.time()
        self.waited = 0.0
        self.warned = False

    @classmethod
    def from_config(cls, config: Optional[Dict[str, Any]], spent: Optional[Dict[str, Any]] = None) -> "Budget":
        block = ((config or {}).get("agent") or {}).get("budget") or {}
        return cls(block.get("model_calls"), block.get("tokens"), block.get("minutes"), spent)

    @property
    def tokens(self) -> int:
        return self.prompt_tokens + self.completion_tokens

    def elapsed(self) -> float:
        return self.seconds + (time.time() - self._started)

    def held_up(self, seconds: float) -> None:
        """Time a run spent waiting because of the provider's rate limit is not taken from its minutes, up to as much again as they are: past that it is, so a run
        that is refused at every request ends too (the review of e49c431: ten minutes for one request, and nothing for all of them together)."""
        given = max(0.0, min(seconds, self.max_seconds - self.waited))
        self.waited += seconds
        self._started += given

    def exhausted(self) -> str:
        """Why no further model call is allowed, or ""."""
        if self.calls >= self.max_calls:
            return f"this run's {self.max_calls} model calls are used"
        if self.tokens >= self.max_tokens:
            return f"this run's {self.max_tokens:,} tokens are used"
        if self.elapsed() >= self.max_seconds:
            waited = f", and {self.waited / 60:.0f} minutes went by waiting for room at the model's service" if self.waited >= 60 else ""
            return f"this run's {self.max_seconds / 60:.0f} minutes are used{waited}"
        return ""

    def spend(self, usage: Dict[str, Any]) -> None:
        self.calls += 1
        self.prompt_tokens += int(usage.get("prompt_tokens") or usage.get("estimated_prompt_tokens") or 0)
        self.completion_tokens += int(usage.get("completion_tokens") or 0)

    def nearly_out(self) -> str:
        """Said once, when little is left: what remains. "" otherwise."""
        if self.warned:
            return ""
        left_calls = self.max_calls - self.calls
        left_tokens = self.max_tokens - self.tokens
        left_seconds = self.max_seconds - self.elapsed()
        if left_calls <= max(3, self.max_calls * 0.15) or left_tokens <= self.max_tokens * 0.15 or left_seconds <= self.max_seconds * 0.15:
            self.warned = True
            return (f"about {max(0, left_calls)} model calls, {max(0, left_tokens):,} tokens and {max(0.0, left_seconds) / 60:.0f} minutes are left for this run")
        return ""

    def to_dict(self) -> Dict[str, Any]:
        return {"calls": self.calls, "prompt_tokens": self.prompt_tokens, "completion_tokens": self.completion_tokens, "seconds": round(self.elapsed(), 1), "waited": round(self.waited, 1),
                "max_calls": self.max_calls, "max_tokens": self.max_tokens, "max_minutes": round(self.max_seconds / 60.0, 1)}
