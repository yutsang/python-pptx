"""Purpose-led Financials and supporting-evidence review (no model calls)."""
from __future__ import annotations

import os
from typing import Any

import pandas as pd
import streamlit as st

from . import bottom
from .jobs import running_job


def navigate(state: Any, step: str, line: str = "", tab: str = "") -> None:
    state["ws_step"] = step
    if line:
        state["ws_bind_line"] = line
    if tab:
        state["ws_tab"] = tab
        # _choose maintains one selection per statement; honour the requested tab.
        for statement in ("BS", "IS", "Other"):
            state.pop(f"ws_acct_{statement}", None)
        state.pop("ws_stmt", None)


def _source_name(work: Any) -> str:
    source = work.source
    path = source.financials_from or source.workbook_path
    sheet = source.financials_sheet or (source.load_params or {}).get("sheet") or "Financials"
    return f"{os.path.basename(str(path))} · {sheet}"


def financials(work: Any, book: Any, state: Any) -> None:
    st.markdown("#### Financials · establish the reporting baseline")
    st.caption("Authority: the selected Financials supplies the reported balances. Supporting schedules explain them; a matching tab or an agent view is not approval of a figure.")
    st.caption(f"Source · {_source_name(work)} · reading {str(work.source.source_version)[:12]} · balances below in 万元 (source yuan ÷ 10,000)")
    lines = [line for line in book.lines if line.status != "skipped"]
    if not lines:
        st.info("No reportable Financials lines were read. Check the selected Financials sheet before generating commentary.")
        return
    gaps = sum(bool(line.gaps) or not line.tab for line in lines)
    st.caption(f"{len(lines)} reportable lines · {sum(bool(line.tab) for line in lines)} mapped to a schedule · {gaps} with missing evidence or coverage gaps")
    rows = [{"Statement": x.statement, "Line": x.name, "Period": x.period,
             "Balance (万元)": None if x.value is None else round(x.value / 10000, 1),
             "Schedule": x.tab or "No schedule located", "Reconciliation": x.match or "Not recorded",
             "Evidence gap": "; ".join(x.gaps) or ("No schedule located" if not x.tab else "None recorded — not an approval")} for x in lines]
    st.dataframe(rows, use_container_width=True, hide_index=True, height=min(380, 42 + 35 * len(rows)))
    names = [x.name for x in lines]
    if state.get("ws_financial_line") not in names:
        state["ws_financial_line"] = names[0]
    name = st.selectbox("Inspect a Financials line", names, key="ws_financial_line")
    line = next(x for x in lines if x.name == name)
    frame = (work.source.bs_is_results or {}).get("balance_sheet" if line.statement == "BS" else "income_statement")
    if frame is not None and not frame.empty:
        selected = frame.loc[frame.iloc[:, 0].astype(str).str.strip().eq(line.name.strip())]
        if not selected.empty:
            st.markdown("**Reported Financials row · original normalized yuan values, all periods**")
            st.dataframe(selected, use_container_width=True, hide_index=True)
    st.caption(f"Mapping · {line.mapping_key or 'not recorded'} → {line.tab or 'no schedule'} · {line.match or 'no reconciliation recorded'}")
    for gap in line.gaps:
        st.warning(gap)
    if not line.tab:
        st.info("Next action: inspect located workbook hits in Supporting, or request the missing schedule from management. No supporting evidence is assumed.")
    st.button("Inspect supporting evidence", key="ws_financial_support", on_click=navigate, args=(state, "2", line.name, ""))


def supporting(work: Any, book: Any, state: Any) -> None:
    from ..agent import explore as X
    from ..agent import state as S
    from .review_flow import _range_view, _ties_text, TABLE_HEIGHT

    st.markdown("#### Supporting · inspect what can actually be cited")
    st.caption("Authority: Python reads the cells and checks the basis. In-force support may enter the evidence contract. A proposed headline is NOT applied; agent interpretations are views, not source facts. Reject does not rewrite Financials.")
    live = [x for x in book.lines if x.status != S.SKIPPED]
    if not live:
        st.info("No Financials lines are available to inspect.")
        return
    st.caption(f"{sum(1 for b in book.bindings.values() if b.role == 'support' and b.status == S.IN_FORCE)} in-force support ranges · {sum(b.status == S.PROPOSED for b in book.bindings.values())} proposed ranges · {book.model_calls} survey model replies")
    names = [x.name for x in live]
    if state.get("ws_bind_line") not in names:
        state["ws_bind_line"] = names[0]
    chosen = st.selectbox("A line's ranges", names, key="ws_bind_line")
    line = next(x for x in live if x.name == chosen)
    st.caption(f"{line.statement} · {line.period or 'period not recorded'} · Financials balance {line.value:,.2f} yuan" if line.value is not None else f"{line.statement} · no Financials balance recorded")
    if line.tab:
        st.button("Open schedule and comment", key="ws_support_comment", on_click=navigate, args=(state, "3", "", line.tab))
    for gap in line.gaps:
        st.warning(gap)
    if line.tab and line.tab in work.source.contracts:
        _same_tab(work.source, line.tab)
    bindings = book.bindings_of(chosen, live=False)
    if not bindings:
        st.info("No bound cell range for this line. A search hit below is a lead, not automatically cited evidence.")
    busy = running_job(state) is not None
    for binding in bindings:
        label = f"{binding.role.title()} · {binding.sheet}!{binding.range} · {binding.status}"
        def draw(binding=binding) -> None:
            st.caption(f"Located by {binding.located_by} · stage {binding.stage or 'not recorded'} · source multiplier ×{binding.unit:g} to yuan · {_ties_text(binding)} · confirmed {line.confirmed or 'not recorded'}")
            if binding.status == S.PROPOSED:
                st.warning("Proposed only — not the reporting headline. Review the reading in Comments before applying any change.")
            elif binding.status in (S.REJECTED, S.STALE):
                st.info("Not current evidence: this range is rejected or stale.")
            if binding.why:
                st.caption("Reason · " + binding.why)
            if binding.note:
                st.caption("Gate · " + binding.note)
            view = _range_view(work, binding)
            if view is not None:
                st.caption("Actual workbook cells · yellow highlights the bound range; darker cells are the label/period columns read.")
                st.dataframe(view, use_container_width=True, height=TABLE_HEIGHT)
            contract = work.source.contracts.get(binding.account or line.tab)
            facts = [contract.fact(ref) for ref in binding.facts] if contract is not None else []
            facts = [fact for fact in facts if fact is not None]
            if facts:
                st.markdown("**Citable facts from this range**")
                st.dataframe([{"Reference": f.get("ref") or f.get("id"), "Line": f.get("line"), "Period": f.get("period"),
                               "Value (yuan)": f.get("value"), "Basis": f.get("basis"), "Origin": f"{binding.sheet}!{binding.range}"} for f in facts],
                             use_container_width=True, hide_index=True)
            else:
                st.caption("No separately filed support facts. A headline locates the reporting reading; it does not by itself add supporting facts.")
            if binding.status in (S.IN_FORCE, S.PROPOSED) and binding.located_by == S.BY_AGENT:
                if st.button("Reject range", key=f"ws_reject_{binding.id}", disabled=busy,
                             help="Withdraw this agent-located range from supporting evidence; keep the rejection on the provenance trail."):
                    X.unbind(work.source, book, binding.id, by=S.BY_PERSON, why="rejected on the page")
                    state["pptx_ready"] = False
                    st.rerun()
            elif binding.located_by == S.BY_PYTHON:
                st.caption("Python's reporting reading: change it via an explicit reading proposal in Comments, not by silently rejecting the baseline.")
        bottom.expander(label, draw, expanded=binding.status == S.IN_FORCE)
    refs = set(line.kept)
    hits = list(line.hits)
    for hit in book.pool.values():
        if hit.get("id") in refs or hit.get("ref") in refs:
            hits.append(hit)
    if hits or refs:
        st.markdown("**Workbook notes and search provenance**")
        st.caption("Kept note references · " + (", ".join(sorted(refs)) or "none"))
        st.dataframe([{"Reference": h.get("id") or h.get("ref") or "", "Source": h.get("sheet") or h.get("origin") or "",
                       "Row / range": str(h.get("row") or h.get("range") or ""), "Text": str(h.get("text") or h.get("preview") or "")[:700]} for h in hits],
                     use_container_width=True, hide_index=True)
    if line.insight:
        st.markdown("**Agent interpretation · not evidence**")
        for insight in line.insight:
            st.write(insight)
    if line.questions:
        st.markdown("**Questions for management**")
        for question in line.questions:
            st.write(question)
    steps = [t for t in book.trail if t.get("line") == chosen]
    def activity() -> None:
        if steps:
            st.dataframe([{"Step": str(t.get("step") or ""), "Action": str(t.get("node") or ""), "Did": str(t.get("did") or "")[:700],
                           "Gate / result": str(t.get("gate") or t.get("seen") or "")[:700]} for t in steps], use_container_width=True, hide_index=True)
        else:
            st.caption("No model/tool activity recorded for this line. This does not mean the agent reviewed or cleared it.")
    bottom.expander(f"Recorded activity for this line ({len(steps)})", activity)
    if book.error:
        st.warning("Survey stopped early: " + book.error)


def run_events(state: Any) -> None:
    """The callbacks of the comment run as they were recorded (survey, model, tool), the latest 200: the bottom of the Supporting step. It stood over the
    account on the Comments step until 2026-12-09 and pushed the table down the screen."""
    events = state.get("ai_run_events") or []
    if not events:
        return
    def draw() -> None:
        st.caption("Actual survey, model and tool callbacks are recorded as they happen. Only the latest 200 events are retained; no simulated activity or prompts are shown.")
        st.dataframe(events, use_container_width=True, hide_index=True, height=min(380, 42 + 35 * len(events)))
    bottom.expander(f"Comments generation · {len(events)} recent recorded events", draw)


def _same_tab(source: Any, account: str) -> None:
    from ..agent.tab_context import source_context
    ctx = source_context(source, account)
    if not ctx:
        return
    def draw() -> None:
        st.caption(f"Main range: {ctx['main_range'] or 'not bound'} · adjacent: {ctx['rhs_range'] or 'none'} · excluded templates/empty headings: {ctx['excluded_templates_or_uninformative']}. An anchor is not evidence of adjusted composition.")
        if ctx.get('shared_sheet') or ctx.get('requires_main_range_binding'):
            st.warning("Account ownership or headline range requires confirmation; no automatic new support is filed from these leads.")
        notes = [n for n in source.contracts[account].notes if n.get('kind') == 'same_tab_note']
        if notes:
            st.markdown("**Citable source assertions · not an independent confirmation**")
            st.dataframe([{'Ref': n['ref'], 'Source': f"{n['sheet']}!{n['address']}", 'Original note': n['text']} for n in notes], hide_index=True)
        if ctx['rhs_cells']:
            st.markdown("**Right of main table · located cells**")
            st.dataframe([{'Cell': c, 'Text': t} for c, t in ctx['rhs_cells']], hide_index=True)
        if ctx['blocks']:
            st.markdown("**Elsewhere on this worksheet**")
            st.dataframe([{'Range': b['range'], 'Title': b['title'], 'Status': b['status'], 'Adjusted check': '; '.join(x['result'] for x in b['column_checks']) or 'not established', 'Preview': ' | '.join(f"{c}: {t}" for c,t in b['cells'][:3])} for b in ctx['blocks']], hide_index=True)
        st.caption(f"Not shown: {ctx['blocks_not_shown']} additional blocks; {ctx['rhs_cells_not_shown']} additional adjacent cells. Only a separately issued reference may support a claim.")
        if ctx.get('pictures'):
            st.markdown("**Embedded pictures · OCR transcription, unverified**")
            st.dataframe([{'Anchor': im['anchor'], 'Image': im['id'], 'OCR': im['ocr_status'], 'Preview': im['text']} for im in ctx['pictures']], hide_index=True)
        elif ctx.get('image_scan'):
            st.caption(f"Image scan: {ctx['image_scan']['status']}")
        else:
            st.caption("No supported image anchor was returned for this worksheet.")
        for warning in (ctx.get('image_scan') or {}).get('warnings', []):
            st.caption(str(warning))

    bottom.expander(f"Same-tab evidence and leads · {ctx['sheet']} · {len(ctx['blocks'])} blocks shown", draw)
