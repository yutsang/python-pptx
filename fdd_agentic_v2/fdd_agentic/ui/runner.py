"""The work behind the page, done while the page stays live: reading the workbook, the LLM's run, the deck. No `st.` call here.

The page starts a run and then only watches it: which phase it is in, what the session's log says so far (ui/record.py), how it ended. One run
per report at a time. Set FDD_AGENTIC_SYNC=1 to run inside the caller (what a test of the page does, and a way to debug a run with no thread
in between).

2026-12-22: reading the workbook and making the deck were done by the page itself, before and after the run. The page then drew the run by
calling itself again every second and never came to its end, so whatever the page before it had held (the Process Data button) stayed under
the progress for as long as the run went on."""
from __future__ import annotations

import json
import os
import secrets
import threading
import time
import traceback
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional

from .. import product
from ..delivery import sidecar_path
from ..runtime.loop import CANCELLED

READ, WRITE, DECK = "read", "write", "deck"

_RUNS: Dict[str, "Run"] = {}
_LOCK = threading.Lock()
#: runs kept in memory so that a page that was refreshed finds its own again; an older report is opened from its folder
_KEEP = 20


def make_deck(session: Any) -> Dict[str, Any]:
    """The deck of the report as it stands (no model call), as the page holds it: its bytes, its name and its delivery status, or the error."""
    try:
        out = product.export_report(session)
        return _held(session, out["deck"], out["status"], out["delivery"])
    except Exception as exc:                                                 # noqa: BLE001 -- the page shows it, and the report is still there to read
        product.note_error("making the deck", f"{type(exc).__name__}: {exc}", session=session, trace=traceback.format_exc())
        return {"error": f"{type(exc).__name__}: {exc}"}


def last_deck(session: Any) -> Optional[Dict[str, Any]]:
    """The deck last made of a report that was opened again, while it is still the report's: same revision, same workbook, file in place."""
    last = session.exports[-1] if session.exports else {}
    if not last or last.get("revision") != session.report.revision or session.workbook_changed:
        return None
    try:
        return _held(session, last["deck"], last["status"], json.loads(Path(sidecar_path(last["deck"])).read_text(encoding="utf-8")))
    except (OSError, ValueError, KeyError):                                  # moved, deleted or not whole: it can be made again
        return None


def _held(session: Any, path: str, status: str, delivery: Dict[str, Any]) -> Dict[str, Any]:
    return {"data": Path(path).read_bytes(), "name": product.file_name(path, session), "status": status, "delivery": delivery, "revision": session.report.revision, "path": path}


class Run:
    """One piece of work. `read`: what product.start_report is called with, for a new report; else `session` is the report to go on with, and
    `sections` the ones a partial rewrite may change. `label` is the model's name as the page shows it: the page's list of models may show
    another one by the time the run is looked at."""

    def __init__(self, *, key: str, model: str, label: str = "", session: Any = None, read: Optional[Dict[str, Any]] = None, sections: Optional[List[str]] = None):
        self.key, self.model, self.label, self.session, self.read, self.sections = key, model, label or model, session, read, sections
        self.phases = ([READ] if read is not None else []) + [WRITE, DECK]
        self.phase = self.phases[0]
        self.times: Dict[str, List[float]] = {}                              # phase -> [when it began, when it ended]
        self.started = time.time()
        self.ended: Optional[float] = None
        self.outcome: Dict[str, Any] = {}
        self.error = ""
        self.deck: Optional[Dict[str, Any]] = None
        self.stopping = False
        self.collected = False                                               # the page has taken over how it ended
        self.before = {k: s.revision for k, s in session.report.sections.items()} if session is not None else {}
        self.thread: Optional[threading.Thread] = None

    @property
    def running(self) -> bool:
        return self.ended is None

    def stop(self) -> None:
        """The run stops after the call it is in. What is written is kept. A run still reading the workbook stops before any model is asked."""
        self.stopping = True
        if self.session is not None:
            product.cancel(self.session)

    def _heard(self, event: Dict[str, Any]) -> None:
        if self.stopping:                                                    # asked for before the run began, which clears an old request: ask again
            product.cancel(self.session)

    def dealt_with(self, key: str) -> bool:
        """Whether this run is done with a section: it is written or left; for a rewrite, written again since the run began."""
        section = self.session.report.sections[key]
        return section.revision > self.before.get(key, 0) if self.sections else section.dealt_with()

    def scope(self) -> List[str]:
        """The sections this run is to deal with."""
        if self.session is None:
            return []
        return product.scope_of(self.session, self.sections) if self.sections else list(self.session.report.sections)

    @contextmanager
    def _in(self, phase: str) -> Iterator[None]:
        self.phase, self.times[phase] = phase, [time.time()]
        try:
            yield
        finally:
            self.times[phase].append(time.time())

    def _work(self) -> None:
        try:
            if self.read is not None:
                with self._in(READ):
                    self.session = product.start_report(**self.read)
                    product.keep_page_key(self.session, self.key)
            if self.stopping:
                self.session.outcome = {"status": CANCELLED, "why": "a person stopped the run", "at": time.strftime("%Y-%m-%dT%H:%M:%S")}
            else:
                with self._in(WRITE):
                    self.outcome = product.run_report(self.session, model=self.model, sections=self.sections, on_event=self._heard)
        except Exception as exc:                                             # noqa: BLE001 -- the page says what stopped the work; the session is saved up to the last turn
            refused = isinstance(exc, product.ProductError)
            self.error = str(exc) if refused else f"{type(exc).__name__}: {exc}"
            if self.session is None:
                product.note_error("reading the workbook", self.error, trace=traceback.format_exc())
            else:
                self.session.log("run_refused" if refused else "run_crashed", error=self.error, **({} if refused else {"trace": traceback.format_exc()[-4000:]}))
        try:
            if self.session is not None:
                with self._in(DECK):
                    self.deck = make_deck(self.session)
        finally:
            self.ended = time.time()


def start(*, model: str, label: str = "", session: Any = None, read: Optional[Dict[str, Any]] = None, sections: Optional[List[str]] = None) -> Run:
    key = product.page_key(session) if session is not None else secrets.token_urlsafe(16)
    with _LOCK:
        going = _RUNS.get(key)
        if going is not None and going.running:
            return going
        run = _RUNS[key] = Run(key=key, model=model, label=label, session=session, read=read, sections=sections)
        for old in [k for k, r in _RUNS.items() if not r.running][:-_KEEP]:
            del _RUNS[old]
    if os.environ.get("FDD_AGENTIC_SYNC") == "1":
        run._work()
    else:
        run.thread = threading.Thread(target=run._work, name=f"fdd-agent-{key[:6]}", daemon=True)
        run.thread.start()
    return run


def find(key: str) -> Optional[Run]:
    """The run whose page address carries `key`, while this server still holds it."""
    return _RUNS.get(str(key or ""))
