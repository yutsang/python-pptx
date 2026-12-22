"""A run of the agent that goes on while the page stays live. No `st.` call here.

The page starts a run and then only watches: the session's own trace says what the agent has done, the flag file stops it (product.cancel),
and when the thread ends the page collects how it ended. One run per session at a time. Set FDD_AGENTIC_SYNC=1 to run inside the caller
(what a test of the page does, and a way to debug a run with no thread in between)."""
from __future__ import annotations

import os
import threading
import time
import traceback
from typing import Any, Dict, List, Optional

from .. import product

_RUNS: Dict[str, "Run"] = {}
_LOCK = threading.Lock()


class Run:
    def __init__(self, session: Any, model: str, sections: Optional[List[str]], instructions: Optional[str]):
        self.session, self.model, self.sections, self.instructions = session, model, sections, instructions
        self.started = time.time()
        self.ended: Optional[float] = None
        self.outcome: Dict[str, Any] = {}
        self.error = ""
        self.events: List[Dict[str, Any]] = []
        self.thread: Optional[threading.Thread] = None
        self.collected = False

    @property
    def running(self) -> bool:
        return self.ended is None

    def _work(self) -> None:
        try:
            self.outcome = product.run_report(self.session, model=self.model, sections=self.sections, instructions=self.instructions,
                                              on_event=self.events.append)
        except product.ProductError as exc:
            self.error = str(exc)
            self.session.log("run_refused", error=self.error)
        except Exception as exc:                                             # noqa: BLE001 -- the page shows what stopped the run; the session is saved up to the last turn
            self.error = f"{type(exc).__name__}: {exc}"
            self.session.log("run_crashed", error=self.error, trace=traceback.format_exc()[-4000:])
        finally:
            self.ended = time.time()


def start(session: Any, model: str, *, sections: Optional[List[str]] = None, instructions: Optional[str] = None) -> Run:
    with _LOCK:
        current = _RUNS.get(session.id)
        if current is not None and current.running:
            return current
        run = Run(session, model, sections, instructions)
        _RUNS[session.id] = run
    if os.environ.get("FDD_AGENTIC_SYNC") == "1":
        run._work()
    else:
        run.thread = threading.Thread(target=run._work, name=f"fdd-agent-{session.id}", daemon=True)
        run.thread.start()
    return run


def current(session: Any) -> Optional[Run]:
    return _RUNS.get(getattr(session, "id", ""))


def stop(session: Any) -> None:
    product.cancel(session)


def forget(session: Any) -> None:
    with _LOCK:
        _RUNS.pop(getattr(session, "id", ""), None)
