"""Every request to a model provider is counted here, and refused when the product is told to stay offline.

The count is what an offline acceptance run reports as "provider attempts": it is taken at the one place the provider's SDK is called
(ai/client.py `_send`), before the call, so a path that reaches a provider cannot go uncounted. FDD_AGENTIC_OFFLINE=1 (or `block()`) makes that
same place raise ProviderBlocked instead of calling. The scripted model of the tests and of the demo never comes here: it is not a provider."""
from __future__ import annotations

import os
import threading

_LOCK = threading.Lock()
_STATE = {"attempts": 0, "blocked": False, "ever": 0, "sent": 0}


class ProviderBlocked(RuntimeError):
    """A provider call was attempted while the product is offline."""


def offline() -> bool:
    return bool(_STATE["blocked"]) or str(os.environ.get("FDD_AGENTIC_OFFLINE", "")).strip().lower() in ("1", "true", "yes", "on")


def block(on: bool = True) -> None:
    _STATE["blocked"] = bool(on)


def attempts() -> int:
    return int(_STATE["attempts"])


def reset() -> None:
    with _LOCK:
        _STATE["attempts"] = 0


def totals() -> dict:
    """{"attempted", "sent"} of this process since it started; `reset` does not touch them. `sent` counts the requests that went past the
    switch to the provider's SDK: an offline run must end with sent == 0. An attempt that was refused is attempted and not sent."""
    return {"attempted": int(_STATE["ever"]), "sent": int(_STATE["sent"])}


def note_attempt(what: str = "") -> None:
    """Called immediately before a provider is called. Counts, then refuses when offline."""
    with _LOCK:
        _STATE["attempts"] += 1
        _STATE["ever"] += 1
    if offline():
        raise ProviderBlocked(f"a provider call was attempted while offline ({what or 'model request'}): nothing was sent")
    with _LOCK:
        _STATE["sent"] += 1
