"""Session-local UI jobs. Workers import no Streamlit and never touch session_state.

Integration: target(job) -> payload; job.emit({kind, text, account, ...}) accepts
actual task/tool callbacks. start_job is rerun-idempotent; retry=True is an explicit
new attempt, refused while running. Poll snapshot() and apply payload on the UI
thread only after checking identity. No global executor/cache crosses sessions.
"""
from __future__ import annotations

import copy
import threading
import time
import traceback
from collections import deque
from typing import Any, Callable, Dict

JOBS_KEY = "ws_jobs"
EVENT_LIMIT = 200
TEXT_LIMIT = 700


class UIJob:
    def __init__(self, identity: Any, target: Callable[["UIJob"], Any]):
        self.identity = identity
        self._lock = threading.Lock()
        self._events = deque(maxlen=EVENT_LIMIT)
        self._sequence = 0
        self.status = "running"
        self.payload = None
        self.error = ""
        self.trace = ""
        self.applied = False
        self.started = time.monotonic()
        self.thread = threading.Thread(target=self._run, args=(target,), daemon=True, name="fdd-ui-job")

    def emit(self, event: Dict[str, Any]) -> None:
        # Never retain a prompt, reply body, API key or arbitrary callback object.
        safe = {key: str(event[key])[:TEXT_LIMIT] for key in ("kind", "text", "account", "tool", "phase", "status", "source") if event.get(key) is not None}
        for key in ("done", "total"):
            if key in event:
                safe[key] = int(event[key])
        with self._lock:
            self._sequence += 1
            self._events.append({"seq": self._sequence, "at": time.strftime("%H:%M:%S"), **safe})

    def _run(self, target: Callable[["UIJob"], Any]) -> None:
        try:
            payload = target(self)
            error = str(payload.get("error") or "") if isinstance(payload, dict) else ""
            self.emit({"kind": "error" if error else "complete", "text": error or "Run completed."})
            with self._lock:
                self.payload, self.error = payload, error[:TEXT_LIMIT]
                self.trace = str(payload.get("trace") or "") if isinstance(payload, dict) else ""
                self.status = "failed" if error else "completed"
        except Exception as exc:  # noqa: BLE001 -- errors belong to this attempt, not the next rerun
            error = f"{type(exc).__name__}: {exc}"
            self.emit({"kind": "error", "text": error})
            with self._lock:
                self.error, self.trace, self.status = error[:TEXT_LIMIT], traceback.format_exc(), "failed"

    def snapshot(self) -> Dict[str, Any]:
        with self._lock:
            return {"status": self.status, "payload": self.payload, "error": self.error,
                    "trace": self.trace, "events": list(self._events), "count": self._sequence,
                    "applied": self.applied, "seconds": time.monotonic() - self.started}


def start_job(state: Any, name: str, identity: Any, target: Callable[[UIJob], Any], *, retry: bool = False) -> UIJob:
    jobs = state.setdefault(JOBS_KEY, {})
    previous = jobs.get(name)
    if previous is not None:
        if previous.snapshot()["status"] == "running":
            return previous  # even a different workbook must not launch an overlapping paid attempt
        if previous.identity == identity and not retry:
            return previous
    if any(job.snapshot()["status"] == "running" for job in jobs.values()):
        raise RuntimeError("Another workspace job is still running; do not start a competing attempt.")
    job = UIJob(identity, target)
    jobs[name] = job
    job.thread.start()
    return job


def current_job(state: Any, name: str, identity: Any = None) -> Any:
    job = (state.get(JOBS_KEY) or {}).get(name)
    return job if job is not None and (identity is None or job.identity == identity) else None


def running_job(state: Any) -> Any:
    return next((job for job in (state.get(JOBS_KEY) or {}).values() if job.snapshot()["status"] == "running"), None)


def work_identity(work: Any) -> Any:
    return (id(work), str(work.source.workbook_path), str(work.source.source_version))


def clone_work(work: Any) -> Any:
    """Copy the current reading, not its prefetch threads or live provider clients.

    Called before dispatch. Findings can bind support/alter BookState on this copy
    without racing readers. Its budget is adopted with its state on the UI thread.
    """
    clone = copy.copy(work)
    source = copy.copy(work.source)
    data = {k: v for k, v in vars(work.source).items() if k not in ("workspace", "_prepared")}
    source.__dict__ = copy.deepcopy(data, {id(work): clone, id(work.source): source})
    source.workspace, source._prepared, source.prefetch_readings = clone, {}, False
    clone.source, clone._clients = source, {}
    clone.shared = copy.deepcopy(work.shared)
    clone.config = copy.deepcopy(work.config)
    clone.memory = copy.deepcopy(work.memory)
    clone.events = copy.deepcopy(work.events)
    clone.deck = copy.deepcopy(work.deck)
    clone.path = ""  # a worker never overwrites a saved session
    clone._survey = source.book_state if getattr(work, "survey", None) is not None else None
    return clone


def adopt_work(work: Any, clone: Any) -> None:
    """UI-thread commit after identity/freshness checks; preserves prefetch ownership."""
    for key, value in vars(clone.source).items():
        if key not in ("workspace", "_prepared", "prefetch_readings"):
            setattr(work.source, key, value)
    work.shared, work.events = clone.shared, clone.events
    work._survey = work.source.book_state if clone._survey is not None else None


def findings_target(work: Any) -> Callable[[UIJob], Any]:
    from ..agent import findings as FD
    from ..agent import flag as F
    clone = clone_work(work)

    def run(job: UIJob) -> Dict[str, Any]:
        job.emit({"kind": "start", "text": "Reading Financials and the existing supporting evidence."})
        reason = clone.source.stale_reason()
        if reason:
            raise ValueError(reason)
        from ..agent.activity import observing
        try:
            with observing(job.emit):
                result = FD.investigate(clone.source, clone._router(), role=F.findings_role(clone.config),
                                        survey=clone.survey, max_steps=F.findings_steps(clone.config), state=clone.state,
                                        explore=F.explore(clone.config), on_step=job.emit,
                                        progress=lambda done, total: job.emit({"kind": "model", "text": f"Model reply {done}/{total}", "done": done, "total": total}))
        except Exception as exc:  # retain accounting/partial state from an interrupted attempt
            return {"work": clone, "error": f"{type(exc).__name__}: {exc}", "trace": traceback.format_exc()}
        return {"result": result, "work": clone, "error": result.get("error") or ""}

    return run
