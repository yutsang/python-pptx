"""The deck, and the NAV and QoE pages' reasons, made in the background (2026-12-17, the owner: "one Download at the right end of the bar; one click makes the deck from the latest
accepted content and downloads it; the investigation and the deck run in the background; a repeated click, a tab switch or a rerun follows the job that is running").

No Streamlit here, and nothing writes session_state from a worker (jobs.py). The pieces:

  * `request` (the page's thread on the click, and the download's thread if it is first): the job is started, or the one that is running / finished for the same content is
    returned, under a lock, so the two never start two. One job at a time in the session's registry (jobs.py), made on a COPY of the session (clone_work), so a rerun that reads the
    page never races the export.
  * `deck_target` (the worker): look for the reasons of the NAV and QoE items if that was not done at this reading of the workbook (nav_qoe.write reuses what was found), then export.
  * `deliver` (the download's own thread: Streamlit runs a callable given to st.download_button there, after the click): waits for the job and returns its file. It refuses a job that
    was made for other content than the page holds, so the file that is saved is never an older workbook's or older comments'.
  * `collect` (the page's thread, on a later run): the finished copy becomes the session once, if the workbook and the page still are what the job was started for.

The file the browser saves is named when the button is drawn, before the deck exists, so it cannot carry the delivery decision the way the file in fdd_utils/output does
(_REVIEW, _DRAFT-BLOCKED, delivery.labelled_path). `status_of` says the decision of the deck just made, and the file with its label is in the output folder as before.
"""
from __future__ import annotations

import hashlib
import os
import re
import threading
import time
import traceback
from typing import Any, Callable, Dict, Optional, Tuple

from .jobs import JOBS_KEY, UIJob, adopt_work, clone_work, current_job, start_job, work_identity

JOB = "deck"
PAGES = "pages"                              # the reasons of the NAV and QoE items asked for by the button of that step, forced
HOLDER = "ws_deck_holder"                    # the dict the download's thread can reach: {JOBS_KEY: the session's registry, "lock": ..., "error": why a click made no job}
WAITING = "ws_deck_waiting"                  # when Download was clicked, until the page has seen the job end
ERROR = "ws_deck_error"                      # why the last finished job could not be used, for the page to say
START_GRACE_S = 3.0                          # how long the download's thread lets the page's own thread start the job first (it runs the script again at the click)
WAIT_FOR_DECK_S = 1800.0


def holder_of(state: Any) -> Dict[str, Any]:
    """The dict shared with the download's thread: the session's registry of jobs itself (so start_job's one-at-a-time rule counts these jobs too) and the lock."""
    registry = state.setdefault(JOBS_KEY, {})
    holder = state.get(HOLDER)
    if holder is None or holder.get(JOBS_KEY) is not registry:
        holder = state[HOLDER] = {JOBS_KEY: registry, "lock": threading.Lock(), "error": ""}
    return holder


def page_remarks(comments: Optional[Dict[str, Any]]) -> Dict[str, str]:
    """What a person said about the NAV and QoE pages (the accounts nav_qoe.write takes a remark for): nothing else is a part of what a deck is made from here."""
    from ..agent import nav_qoe
    wanted = set(nav_qoe.ACCOUNT_OF.values())
    return {str(k): str(v) for k, v in (comments or {}).items() if str(k) in wanted and str(v or "").strip()}


def content_key(work: Any, guidance: Optional[Dict[str, str]] = None) -> str:
    """What the deck is made from, in one short string: the reading of the workbook, which drafts are accepted and what each says (the digest the executive summary rests on),
    whether the NAV and QoE pages are in and what a person said about them. A click with the same string is the same deck."""
    from ..agent.export import candidate_digest
    source = work.source
    parts = [str(source.source_version), str(bool(getattr(source, "include_bridges", False))), str(getattr(source, "language", "")),
             repr(sorted((a, candidate_digest(c), str(c.source_version)) for a, c in source.candidates.items())),
             repr(sorted((str(k), str(v)) for k, v in (guidance or {}).items() if str(v or "").strip())),
             repr(sorted(str(x) for x in (getattr(source, "dismissed_issues", None) or ())))]
    return hashlib.sha1("|".join(parts).encode("utf-8")).hexdigest()[:16]


def identity(work: Any, guidance: Optional[Dict[str, str]] = None, name: str = JOB) -> Tuple[Any, ...]:
    return (name, work_identity(work), content_key(work, guidance))


def deck_target(work: Any, guidance: Optional[Dict[str, str]] = None, pages_only: bool = False) -> Callable[[UIJob], Dict[str, Any]]:
    """The worker's function, on a copy of the session taken here, on the caller's thread, before the job starts. `pages_only`: the reasons of the NAV and QoE items again, no deck."""
    clone = clone_work(work)
    remarks = page_remarks(guidance)

    def run(job: UIJob) -> Dict[str, Any]:
        from ..agent import nav_qoe
        from ..agent.activity import observing
        job.emit({"kind": "start", "text": "Making the deck." if not pages_only else "Writing the NAV and QoE pages."})
        try:
            with observing(job.emit):
                reason = clone.source.stale_reason()
                if reason:
                    raise ValueError(reason)
                if nav_qoe.enabled(clone.source):
                    # the reasons of the NAV and QoE items, when they were not looked for at this reading of the workbook (a book run before the box was ticked): what was found is
                    # reused, so a book that was written with them costs nothing here. A fault of it is the page's own finding; the deck is made without it.
                    job.emit({"kind": "pages", "text": "Looking for the reasons of the NAV and QoE items."})
                    try:
                        nav_qoe.write(clone, remarks, force=pages_only)
                    except Exception as exc:                                    # noqa: BLE001
                        if pages_only:
                            raise
                        job.emit({"kind": "pages", "text": f"The NAV and QoE reasons were not looked for: {type(exc).__name__}: {exc}"[:300]})
                if pages_only:
                    return {"work": clone, "error": ""}
                job.emit({"kind": "deck", "text": "Putting the accepted comments into the deck and checking the slides."})
                result = clone.export()
        except Exception as exc:                                                # noqa: BLE001 -- the page says why, in a line
            return {"work": clone, "error": f"{type(exc).__name__}: {exc}", "trace": traceback.format_exc()}
        error = "" if file_in(result) else str(((result or {}).get("error") or {}).get("message") or "no file was made")[:300]
        return {"result": result, "work": clone, "error": error}
    return run


def file_in(result: Any) -> str:
    path = str(((((result or {}).get("data")) or {}).get("path")) or "")
    return path if path and os.path.exists(path) else ""


def file_of(job: Any) -> str:
    """The deck a finished job made, "" when it made none or the file is gone."""
    return file_in((job.snapshot()["payload"] or {}).get("result"))


def same_content(job: Any, key: Any) -> bool:
    return key == job.identity or key == getattr(job, "settled", None)


def request(holder: Dict[str, Any], work: Any, guidance: Optional[Dict[str, str]] = None, name: str = JOB) -> Tuple[Optional[UIJob], str]:
    """(the job this click follows, why there is none). A job that is running is followed whatever it was made for (`deliver` refuses it when it was made for other content, and a
    click after it ends starts the right one); one that finished for this very content is followed too, so a second click is the same file (the deck job only: the pages' button is a
    new attempt each time); a failed one, or one whose file is gone, is made again; another kind of job running (the findings) is a reason, and no deck."""
    with holder["lock"]:
        holder["error"] = ""
        key = identity(work, guidance, name)
        previous = current_job(holder, name)
        if previous is not None:
            snap = previous.snapshot()
            if snap["status"] == "running":
                return previous, ""
            if name == JOB and same_content(previous, key) and snap["status"] == "completed" and file_of(previous):
                return previous, ""
        busy = next((other for other, job in (holder[JOBS_KEY] or {}).items() if other != name and job.snapshot()["status"] == "running"), "")
        if busy:
            holder["error"] = f"The {busy} run is still going: the deck can be made when it ends."
            return None, holder["error"]
        try:
            return start_job(holder, name, key, deck_target(work, guidance, pages_only=(name == PAGES)), retry=True), ""
        except Exception as exc:                                                # noqa: BLE001
            holder["error"] = f"{type(exc).__name__}: {exc}"[:300]
            return None, holder["error"]


def deliver(holder: Dict[str, Any], work: Any, guidance: Optional[Dict[str, str]] = None) -> bytes:
    """The bytes of the deck the click made: the download's own thread, which has no page state and touches none. The page's thread starts the job (it runs the script again at the
    click), and this waits a moment for it, then starts it itself if the page did not; then waits for the job to end. A job made for other content than the page holds is refused, so
    the file that is saved is never an older workbook's or older comments'. Raises the reason when there is no file: nothing empty is ever saved as a deck."""
    key = identity(work, guidance)
    until = time.time() + START_GRACE_S
    while time.time() < until:
        job = current_job(holder, JOB)
        if job is not None and (job.snapshot()["status"] == "running" or same_content(job, key)):
            break
        time.sleep(0.1)
    job, why = request(holder, work, guidance)
    if job is None:
        raise RuntimeError("the deck could not be started: " + why)
    began = time.time()
    while job.snapshot()["status"] == "running" and time.time() - began < WAIT_FOR_DECK_S:
        time.sleep(0.25)
    snap = job.snapshot()
    if snap["status"] == "running":
        raise RuntimeError("the deck is still being made; the page shows when it is ready, and a click on Download then gives it")
    if snap["status"] != "completed" or snap["error"]:
        raise RuntimeError("the deck was not made: " + (snap["error"] or "no reason was given"))
    if not same_content(job, key):
        raise RuntimeError("the comments or the workbook changed while the deck was being made, so it is not the deck of what the page holds now. Click Download again")
    path = file_of(job)
    if not path:
        raise RuntimeError("the deck was made and its file is gone; click Download again")
    with open(path, "rb") as fh:
        return fh.read()


def collect(state: Any, work: Any, job: Any, guidance: Optional[Dict[str, str]] = None) -> bool:
    """The finished copy becomes the session, once, on the page's thread, when the workbook and the page still are what the job was started for (jobs_view.collect_findings does the
    same). The page does not take edits while a job runs, so this holds unless the workbook was read again. True when it did something the page should show."""
    snap = job.snapshot()
    if snap["status"] == "running" or snap["applied"]:
        return False
    job.applied = True
    state.pop(ERROR, None)
    state.pop(WAITING, None)
    name = job.identity[0]
    if job.identity[1] != work_identity(work) or not same_content(job, identity(work, guidance, name)) or work.source.stale_reason():
        state[ERROR] = "The workbook or the comments changed while this was being made, so its result was not used. Run it again."
        return True
    payload = snap["payload"] or {}
    clone = payload.get("work")
    if clone is not None:
        adopt_work(work, clone)
        work.deck, work.turns = clone.deck, clone.turns                        # what the export and the pages' search recorded
        job.settled = identity(work, guidance, name)                           # the pages written by the job are a part of what a deck is made from now
        try:
            work._autosave()
        except Exception:                                                       # noqa: BLE001 -- the file of a session is a convenience here
            pass
    if payload.get("result") is not None:
        from .agent_panel import EXPORT_KEY
        state[EXPORT_KEY] = payload["result"]
    if snap["error"]:
        state[ERROR] = snap["error"]
    return True


def file_name_for(work: Any) -> str:
    """The name the browser gives the file: chosen before the deck exists, so without the delivery label (see the top)."""
    source = work.source
    stem = str(getattr(source, "entity_name", "") or os.path.splitext(os.path.basename(str(getattr(source, "workbook_path", "") or "")))[0] or "deck")
    return re.sub(r"[^\w\-]+", "_", stem).strip("_") + "_deck.pptx"


def status_of(state: Any, job: Any, work: Any = None) -> Tuple[str, str]:
    """("running" | "done" | "failed" | "", one line) for the page: what the job is doing, or what it ended in. A job of another reading of the workbook says nothing."""
    if job is not None and work is not None and job.identity[1] != work_identity(work):
        job = None
    if job is None:
        error = state.get(ERROR) or ((state.get(HOLDER) or {}).get("error")) or ""
        return ("failed", f"Not done: {error}") if error else ("", "")
    snap = job.snapshot()
    name = job.identity[0]
    what = "the deck" if name == JOB else "the NAV and QoE pages"
    if snap["status"] == "running":
        recent = next((e.get("text") for e in reversed(snap["events"]) if e.get("kind") in ("pages", "deck")), "")
        return "running", f"Making {what} · {int(snap['seconds'])} s" + (f" · {recent}" if recent else "")
    error = state.get(ERROR) or snap["error"]
    if error:
        return "failed", f"{what[0].upper() + what[1:]} was not made: {error}"
    if name != JOB:
        return "done", "The NAV and QoE pages are written; they are in the next deck."
    path = file_of(job)
    data = (((snap["payload"] or {}).get("result") or {}).get("data") or {})
    delivery = data.get("delivery") or {}
    points = [f for f in delivery.get("findings") or [] if f.get("severity") in ("blocked", "review")]
    decision = f" · delivery: {delivery.get('status')}" + (f", {len(points)} to look at" if points else "") if delivery.get("status") else ""
    return "done", f"Deck made: {os.path.basename(path) or 'no file'}{decision}"
