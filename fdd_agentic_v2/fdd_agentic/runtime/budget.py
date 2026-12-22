"""What a report may spend: model calls, tokens and time, counted for the report as a whole.

The budget is a guard against a run that does not end, and the room a person gave the agent; it is not a plan. Nothing here says how many
lookups an account deserves: the agent spends the budget where it judges the report needs it. When it runs out the loop stops, the report is
saved as it stands and the delivery says the run did not finish."""
from __future__ import annotations

import time
from typing import Any, Dict, Optional

#: room for a whole databook in one conversation (every call sends the conversation again, so tokens grow faster than calls); config.yml's agent.budget sets its own
DEFAULTS = {"model_calls": 200, "tokens": 4_000_000, "minutes": 60}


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
        """Time a run spent waiting for the provider's rate limit is not the report's."""
        self._started += seconds

    def exhausted(self) -> str:
        """Why no further model call is allowed, or ""."""
        if self.calls >= self.max_calls:
            return f"the report's {self.max_calls} model calls are used"
        if self.tokens >= self.max_tokens:
            return f"the report's {self.max_tokens:,} tokens are used"
        if self.elapsed() >= self.max_seconds:
            return f"the report's {self.max_seconds / 60:.0f} minutes are used"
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
            return (f"about {max(0, left_calls)} model calls, {max(0, left_tokens):,} tokens and {max(0.0, left_seconds) / 60:.0f} minutes are left for this report")
        return ""

    def to_dict(self) -> Dict[str, Any]:
        return {"calls": self.calls, "prompt_tokens": self.prompt_tokens, "completion_tokens": self.completion_tokens, "seconds": round(self.elapsed(), 1),
                "max_calls": self.max_calls, "max_tokens": self.max_tokens, "max_minutes": round(self.max_seconds / 60.0, 1)}
