"""The "NAV & QoE" step of the review (2026-12-16, the owner: "merge NAV and QoE so the UI runs them all, and the steps get one more"): the two pages the deck can carry,
read off the databook and shown here before the deck is made.

Per page: the table as the deck draws it, the three sentences under the title and what the page lists beside the table (the same `item_schedule` the deck is drawn from), what
the delivery will say about the page, and a box for a remark of the person's about it. The three sentences are written from the table (agent.nav_qoe_band), so showing them costs
no model call; the agent looks in the databook for the reason of an item that has none, by itself (nav_qoe.pages_to_ask), and the button asks it again. Whether the deck carries the pages is the box at the top, which is the
left panel's "inc NAV&QoE" for this book. Nothing here searches a workbook that was not asked: the tables are found when the step is opened.
"""
from __future__ import annotations

import time
from typing import Any, Dict, List

import streamlit as st

from . import deck_job as DJ
from .jobs import running_job

REMARK_KEY = "ws_nav_qoe_remark_{kind}"
INCLUDE_KEY = "ws_nav_qoe_include"


def _table(bridge: Any) -> List[Dict[str, str]]:
    """The rows of the table as the deck draws them: the label, the note number and each period's figure as the deck writes it."""
    from ..pptx.bridge_slides import display_rows, format_value
    rows = []
    for row in display_rows(bridge):
        line = {"Item": str(row.label or "")}
        if bridge.note_col:
            line["Note"] = str(row.note or "")
        for col in bridge.value_cols:
            line[str(bridge.periods.get(col) or col)] = format_value(row, col)
        rows.append(line)
    return rows


def _schedule_lines(session: Any, kind: str, bridge: Any) -> List[str]:
    """What the page lists beside the table, as markdown, as the deck draws it (the same paragraphs, bridge_slides._plan): a heading, each numbered item with the reason the databook or the writer
    gave, and what is still to be added for an item that has none. The table's figures are not copied into it (2026-12-17)."""
    from ..agent import nav_qoe as NQ
    from ..pptx.bridge_slides import _chinese, _plan, item_schedule
    language = str(getattr(session, "language", "") or "")
    causes = (getattr(session, "bridge_causes", None) or {}).get(kind)
    schedule = item_schedule(bridge, language, NQ.yi_from_of(session), causes, status=(getattr(session, "bridge_status", None) or {}).get(kind),
                             traces=(getattr(session, "bridge_trace_text", None) or {}).get(kind))
    out: List[str] = []
    for part, paragraph in zip(schedule, _plan([], schedule, _chinese(language))):
        text = "".join(run[0] for run in paragraph["runs"])
        if part["type"] == "heading":
            out.append(f"**{text}**")
        elif part["type"] == "note":
            out.append(f"_{text}_" if part.get("italic", True) else text)
        else:
            out.append(text if part["type"] == "item" else f"- {text}")
    return out


def render(work: Any, state: Any) -> None:
    from ..agent import nav_qoe as NQ
    session = NQ.session_of(work)
    st.markdown("#### NAV & QoE · the net-asset and quality-of-earnings pages")
    if not NQ.switched_on(session):
        st.info("The NAV and QoE pages are switched off on this machine (agent.nav_qoe: false in config.yml).")
        return
    st.caption("Read off the databook's own tables. The three sentences under each title are written from the table and the items are listed with the databook's figures, so nothing "
               "here costs a model call; a remark of yours about a page is the one thing the agent is asked to use, and only a sentence the databook supports reaches the page.")
    wanted = st.checkbox("Add these pages to the deck", value=bool(getattr(session, "include_bridges", False)), key=INCLUDE_KEY,
                         help="Whether the deck made after this carries the pages: the choice of \"inc NAV&QoE\" in the left panel, for this book.")
    if wanted != bool(getattr(session, "include_bridges", False)):
        session.include_bridges = wanted
        state["pptx_ready"] = False                         # a deck made before the choice does not match it
    with st.spinner("Looking for the NAV and QoE tables in the workbook..."):
        located = NQ.ensure_bridges(session)
    found = [kind for kind in NQ.KINDS if kind in located.bridges]
    for code, severity, message in NQ.findings_for(located, [], ""):
        (st.warning if severity == "review" else st.caption)(f"{code}: {message}")
    if not found:
        return
    remarks: Dict[str, str] = {}
    if wanted:
        # the contracts are the evidence a sentence is held to: made once for the tables found, and again by write() with the remarks
        if any(NQ.ACCOUNT_OF[kind] not in session.contracts for kind in found):
            NQ.prepare(work, dict(state.get("account_comments") or {}))
        sentences, findings = NQ.commentary_from(session)
    else:
        sentences, findings = {}, []
        st.info("Tick \"Add these pages to the deck\" above to write their sentences and to have them in the deck. The tables below are what the databook holds.")
    busy = running_job(state) is not None
    for kind in found:
        bridge = located.bridges[kind]
        with st.container(border=True):
            st.markdown(f"**{kind}** · tab {bridge.sheet} · {bridge.unit or 'no unit stated'}")
            st.dataframe(_table(bridge), use_container_width=True, hide_index=True, height=min(520, 42 + 35 * len(_table(bridge))))
            lines = sentences.get(kind) or []
            if wanted and lines:
                st.markdown("**Under the title**")
                st.markdown("\n\n".join(lines))
            elif wanted:
                st.caption("No sentence for this page yet (see the notes below).")
            st.markdown("**Listed beside the table**")
            st.markdown("\n\n".join(_schedule_lines(session, kind, bridge)) or "_Nothing is listed: no item of the table has a note number._")
            if wanted:
                remarks[NQ.ACCOUNT_OF[kind]] = st.text_area(
                    f"A remark about the {kind} page (what the databook cannot say: why an adjustment was made)",
                    value=str((state.get("account_comments") or {}).get(NQ.ACCOUNT_OF[kind], "")), key=REMARK_KEY.format(kind=kind), height=90)
    for code, severity, message in findings:
        (st.warning if severity == "review" else st.caption)(f"{code}: {message}")
    if wanted and st.button("Look for the reasons again", key="ws_nav_qoe_write", use_container_width=True, disabled=busy,
                            help="The agent looks in the databook again for the reason of each item that has none (the lookups of a page, within its budget) and writes the page from "
                                 "the tables and what it found. It runs in the background; the line under the bar of steps says where it is. The statements' accounts are not written again."):
        kept = dict(state.get("account_comments") or {})
        kept.update({key: text for key, text in remarks.items() if str(text or "").strip()})
        for key, text in remarks.items():
            if not str(text or "").strip():
                kept.pop(key, None)
        state["account_comments"] = kept
        state["pptx_ready"] = False
        DJ.request(DJ.holder_of(state), work, DJ.page_remarks(kept), DJ.PAGES)      # the page's own thread starts it; a reason it cannot start is on the line under the bar
        state[DJ.WAITING] = time.time()
        st.rerun()
