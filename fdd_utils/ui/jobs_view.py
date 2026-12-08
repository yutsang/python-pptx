"""Streamlit rendering/polling only; UIJob workers live in jobs.py."""
from __future__ import annotations

from typing import Any

import streamlit as st

from .jobs import adopt_work, work_identity


def collect_findings(state: Any, work: Any, job: Any) -> bool:
    snap = job.snapshot()
    if snap["status"] == "running" or snap["applied"]:
        return False
    job.applied = True
    if job.identity != work_identity(work) or work.source.stale_reason():
        state["ws_findings_error"] = "The workbook/session changed during the run. Its results were not applied. Review the current source before retrying."
        return True
    payload = snap["payload"] or {}
    if payload.get("work") is not None:
        adopt_work(work, payload["work"])
    result = payload.get("result") or {}
    state["ws_findings_error"] = snap["error"] or ("The agent found nothing to put on the list." if not result.get("findings") else "")
    return True


def render_activity(job: Any, title: str = "Run activity", on_finish: Any = None) -> None:
    """Poll only. A fragment rerun never starts or retries a job/model call."""
    def draw() -> None:
        snap = job.snapshot()
        if snap["status"] != "running" and on_finish is not None and not snap["applied"]:
            on_finish()
            st.rerun()  # full app: the main-thread result appears on whichever step is open
        running = snap["status"] == "running"
        label = f"{title} · {snap['status']} · {snap['count']} recorded events"
        with st.expander(label, expanded=running):
            if running:
                st.caption("Running in the background. You can navigate; reruns do not start another attempt. No simulated progress is shown.")
            recent = snap["events"][-35:]
            if snap["count"] > len(recent):
                st.caption(f"Showing the latest {len(recent)} of {snap['count']} events; {len(snap['events'])} retained in the bounded log.")
            for event in recent:
                st.text(f"{event['seq']} · {event['at']} · {event.get('kind', 'activity')} · {event.get('text', '')}")
            if not snap["events"]:
                st.caption("No task/tool event received yet.")
            if snap["error"]:
                st.error(snap["error"])
            if snap["trace"]:
                st.caption("Technical error details")
                st.code(snap["trace"], language="text")
    fragment = getattr(st, "fragment", None)
    if fragment is not None:
        fragment(run_every="1s" if job.snapshot()["status"] == "running" else None)(draw)()
    else:
        draw()
        if job.snapshot()["status"] == "running":
            st.button("Refresh activity", key=f"ws_job_refresh_{id(job)}", help="Refreshes this attempt; does not retry it.")
