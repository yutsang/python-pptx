"""The agent workbench inside the app: ask, follow up, put it in the report, review the draft, accept, export.

A thin face over agent/workspace.WorkSession -- every rule (what carries between turns, what a changed workbook invalidates, what an
export refuses) lives there and is tested there; this file only shows it and passes clicks through. It works on the session the
commentary run left in session_state (agent_run.WORK_KEY), so a question is answered from the evidence the run already read, and a
draft accepted here goes into the same deck.

The session lives in st.session_state for as long as the browser tab does. Nothing is written to disk unless the user
presses "Save session", and then only to fdd_utils/output/agent_sessions/ (git-ignored).
"""
from __future__ import annotations

import os
from typing import Any, Callable, Dict, Optional

import streamlit as st


KEY = "agent_work"
TURN_KEY = "agent_last_turn"
EXPORT_KEY = "agent_last_export"


def _open_work(session_state: Any):
    """A WorkSession over what the app has loaded: the same workbook, entity, Financials source and the manual mapping overrides set in
    the app (used when the page has none yet, as after the replayed demo). agent.models in config.yml chooses the models when it is
    set; otherwise the sidebar's model."""
    from ..agent import book as B
    rollup = session_state.get("rollup_temp_path") if session_state.get("rollup_sheet") else None
    return B.open_book(
        session_state.get("temp_path"), entity=session_state.get("entity_name") or "",
        sheet=None if rollup else session_state.get("selected_sheet"), financials_from=rollup,
        financials_sheet=session_state.get("rollup_sheet") if rollup else None,
        mapping_overrides=dict(session_state.get("mapping_overrides") or {}) or None,
        layout_overrides=dict(session_state.get("layout_overrides") or {}) or None,
        model_type=session_state.get("model_type", "local"), model_name=session_state.get("model_name"),
        language=session_state.get("language") or "")


def _show_turn(turn: Any) -> None:
    if turn is None:
        return
    head = f"Turn {turn.n} ({turn.mode})"
    if turn.ok:
        st.success(head)
    else:
        st.warning(f"{head}: {turn.stop_reason or 'did not finish'}")
    if turn.text:
        st.markdown(turn.text)
    v = turn.verification or {}
    if v:
        st.caption(f"{v.get('verified', 0)} verified, {v.get('inference', 0)} marked as inference, {v.get('failed', 0)} failed")
    if turn.question:
        st.info(turn.question)
    for note in turn.notes:
        st.caption(note)
    routing = turn.report.get("routing") or {}
    for e in routing.get("escalations") or []:
        st.caption(f"The second model ({e['model']}) took over at step {e['step']}: {e['trigger']}.")
    if routing and not turn.ok and routing.get("stop_class") not in (None, "ok"):
        st.caption("Why it stopped: " + str(routing["stop_class"]).replace("_", " "))
    if turn.report.get("model_error"):
        st.error(f"model: {turn.report['model_error']}")
    elif turn.report.get("why_stopped"):
        st.caption("why it stopped: " + str(turn.report["why_stopped"]))
    from ..agent.chat_lookup import rejection_text, trace_text
    for detail in turn.report.get("rejected_sentences") or []:
        st.warning(rejection_text(detail))
    trace = trace_text(turn.report.get("source_reads") or [])
    if trace:
        st.markdown(trace)
    if turn.sources:
        st.dataframe([{"ref": s["ref"], "account": s["account"], "period": s.get("period"), "basis": s.get("basis"), "line": s.get("line"),
                       "where": f"{s.get('sheet')}!row {s.get('row')}" if s.get("row") is not None else s.get("sheet")} for s in turn.sources],
                     use_container_width=True, hide_index=True)
    for item in turn.unresolved:
        st.warning("Unresolved: " + item)


def _show_candidates(work: Any, can_export: bool) -> None:
    views = work.candidates_view()
    if not views:
        st.caption("No draft yet. Ask a question, then use 'Put into report'.")
        return
    for view in views:
        status = view["status"]
        label = {"accepted": "ACCEPTED", "validated": "draft, checked", "invalid": "NO LONGER STANDS", "failed": "FAILED CHECKS"}[status]
        if view.get("needs_review") and status == "validated":
            label = "still verifies, but the account moved: look again"
        with st.container(border=True):
            st.markdown(f"**{view['account']}** — {label}")
            if view["invalid_reason"]:
                st.error(view["invalid_reason"])
            for change in view.get("context_changes") or []:
                st.warning("The account moved around this draft: " + change)
            st.markdown(view["text"])
            v = view["verification"]
            st.caption(f"{v['verified']} verified, {v['inference']} inference, {v['failed']} failed, {v['unverified']} unverified"
                       + (" · carried over a change in the workbook" if view["carried"] else ""))
            if view["replaces"]:
                # shown inline: this panel is itself one expander, and Streamlit does not allow an expander inside an expander
                st.markdown(f"**What it replaces** ({len(view['changes']['added'])} added, {len(view['changes']['removed'])} removed, {view['changes']['kept']} kept)")
                st.markdown(view["replaces"])
            elif work.source.base_results:
                st.caption("Replaces nothing: the base run has no commentary for this account.")
            for item in view["unresolved"]:
                st.warning("Unresolved: " + item)
            cols = st.columns(2)
            accept_label = "Accept again, knowing what moved" if view.get("needs_review") else "Accept this draft"
            if status == "validated" and cols[0].button(accept_label, key=f"agent_accept_{view['account']}"):
                work.accept(view["account"])
                st.rerun()
            if status == "accepted" and cols[0].button("Take back acceptance", key=f"agent_unaccept_{view['account']}"):
                work.unaccept(view["account"])
                st.rerun()


def reading_text(lay: Dict[str, Any]) -> str:
    parts = []
    if lay.get("item_col"):
        parts.append(f"item column {lay['item_col']}" + (f", category column {lay['category_col']}" if lay.get("category_col") else ""))
    if lay.get("block_headings"):
        parts.append("the heading rows of the tab's ready-made table as categories")
    return " and ".join(parts) or "the tab as it is"


def reading_card(work: Any, key: str, session_state: Any, d: Dict[str, Any], prefix: str = "agent_layout") -> None:
    """The reading of an account's tab that can change: a suggestion, the one the agent proposed (with the labels it would give), the one in
    force. Only a click here applies or takes one back."""
    proposal = work.source.proposals.get(key)
    suggestion = d.get("suggestion")
    if not proposal and suggestion:
        st.caption("A reading that would fix this: " + reading_text(suggestion) + ".")
        if st.button("Preview that reading", key=f"{prefix}_preview_{key}"):
            work.propose_layout(key, suggestion.get("item_col", ""), suggestion.get("category_col", ""), bool(suggestion.get("block_headings")))
            st.rerun()
    cols = st.columns(4)
    item = cols[0].text_input("Item column (letter)", key=f"{prefix}_item_{key}", value=(proposal or {}).get("layout", {}).get("item_col", ""))
    cat = cols[1].text_input("Category column (letter, optional)", key=f"{prefix}_cat_{key}", value=(proposal or {}).get("layout", {}).get("category_col", ""))
    heads = cols[2].checkbox("Heading rows as categories", key=f"{prefix}_heads_{key}", value=bool((proposal or {}).get("layout", {}).get("block_headings")))
    if cols[3].button("Preview", key=f"{prefix}_try_{key}", disabled=not (item.strip() or heads)):
        try:
            work.propose_layout(key, item, cat, heads)
        except ValueError as exc:
            st.error(str(exc))
        else:
            st.rerun()
    if proposal:
        lay = proposal["layout"]
        st.markdown(f"**Proposed:** {reading_text(lay)} · {proposal['rows_relabelled']} rows get a new label · {proposal['headings']} heading(s) in the deck"
                    f" · labels that repeat: {proposal['repeated_before']} before, {proposal['repeated_after']} after · the figures do not change")
        st.dataframe([{"Excel row": x["excel_row"], "now": x["was"], "would be": x["becomes"]} for x in proposal["preview"]],
                     use_container_width=True, hide_index=True)
        a, b = st.columns(2)
        if a.button("Apply this reading", key=f"{prefix}_apply_{key}"):
            with st.spinner("Reading the workbook again…"):
                result = work.set_layout(key, lay.get("item_col", ""), lay.get("category_col", ""), bool(lay.get("block_headings")))
            session_state["layout_overrides"] = dict(work.layout_overrides)          # the next whole-book run in this tab reads the tab the same way
            session_state[f"{prefix}_notice"] = (f"{key} is read with {reading_text(lay)}"
                                                 + (". Write the account again to put the new labels into its commentary." if result.get("ok")
                                                    else f". The reading failed: {result.get('error')}"))
            st.rerun()
        if b.button("Discard", key=f"{prefix}_discard_{key}"):
            work.source.proposals.pop(key, None)
            st.rerun()
    if d.get("layout_in_force"):
        st.caption("Reading in force: " + reading_text(d["layout_in_force"]))
        if st.button("Take this reading back", key=f"{prefix}_clear_{key}"):
            work.clear_layout(key)
            session_state["layout_overrides"] = dict(work.layout_overrides)
            st.rerun()
    if session_state.get(f"{prefix}_notice"):
        st.success(session_state[f"{prefix}_notice"])
        if st.button(f"Write {key} again", key=f"{prefix}_redraft_{key}"):
            with st.spinner("Writing…"):
                work.draft_entity([key])
            session_state.pop(f"{prefix}_notice", None)
            st.rerun()


def _show_layout(work: Any, session_state: Any) -> None:
    """Where an account's figures come from, how its rows are grouped, and the decision a person can change here: how the tab is read."""
    from ..agent import layout as LY
    accounts = [k for k in work.source.contracts if k in work.source.dfs]
    if not accounts:
        return
    st.markdown("##### Where the figures come from and how the rows are grouped")
    pending = [k for k in accounts if k in work.source.proposals]
    if pending:
        st.info("The agent proposed a different reading of: " + ", ".join(pending) + ". Choose the account below to see it.")
    if st.session_state.get("agent_layout_account") not in accounts:
        st.session_state["agent_layout_account"] = pending[0] if pending else accounts[0]
    key = st.selectbox("Account", accounts, key="agent_layout_account")
    try:
        d = LY.describe_account(work.source, key, rows=14)
    except Exception as exc:                                              # noqa: BLE001
        st.warning(f"{type(exc).__name__}: {exc}")
        return
    tie = d.get("tie") or {}
    st.caption(f"Sheet {d['sheet']!r} · {d['rows_read']} rows read · figures in yuan as read · "
               + ("the rows add up to the tab's total" if tie.get("ties") else
                  f"the rows differ from the tab's total by {tie.get('difference'):,}" if tie.get("checked") else "no total row to check against")
               + (f" · reading in force: {reading_text(d['layout_in_force'])}" if d.get("layout_in_force") else ""))
    if d.get("columns"):
        st.dataframe([{"column": c["col"], "header": c["header"], "role": c["role"], "text rows": c["text_rows"], "figure rows": c["number_rows"],
                       "different texts": c["distinct_text"], "examples": ", ".join(c.get("examples") or [])} for c in d["columns"]
                      if c["text_rows"] or c["number_rows"]], use_container_width=True, hide_index=True)
    st.dataframe([{"Excel row": r["excel_row"], "label as read": r["label"], "latest figure": r["latest"]} for r in d["rows"]],
                 use_container_width=True, hide_index=True)
    if d["rows_not_shown"]:
        st.caption(f"{d['rows_not_shown']} more rows not shown")
    rv = d.get("report_view")
    if rv:
        st.caption(f"The deck's table for this account is drawn from a block of the tab (label column {rv['label_col']}, rows {rv['header_row']} to "
                   f"{rv['last_row_read']}): {rv['rows_in_deck']} rows in the deck, {rv['headings_in_the_source']} heading row(s) in the source block.")
    if d["repeated_labels"]:
        st.warning(f"{len(d['repeated_labels'])} label(s) stand on several rows, e.g. {d['repeated_labels'][0]['label']!r} on "
                   f"{d['repeated_labels'][0]['times']} rows: the deck cannot tell them apart.")
    reading_card(work, key, session_state, d)


def _show_export(result: Optional[Dict[str, Any]], reasons: bool = True) -> None:
    if not result:
        return
    data = result.get("data") or {}
    error = result.get("error")
    if result.get("ok") and data.get("path"):
        status = (data.get("delivery") or {}).get("status")
        st.success(f"Deck written ({status}); slides touched: {data.get('touched_slide_numbers')}")
        if os.path.exists(data["path"]):
            with open(data["path"], "rb") as fh:
                st.download_button("Download the deck", fh.read(), file_name=os.path.basename(data["path"]),
                                   mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", key="agent_download")
    elif error:
        st.error(f"[{error['code']}] {error['message']}")
        for step in ((error.get("first_generation") or {}).get("steps") or []):
            st.caption(f"{step['what']}:")
            st.code(step["command"], language="bash")
        if data.get("path"):
            st.caption(f"A draft was still written: {os.path.basename(data['path'])}")
    for reason in (((data.get("delivery") or {}).get("findings") or [])[:6] if reasons else []):      # the review page puts them inside the accounts
        if reason.get("severity") in ("blocked", "review"):
            st.caption(f"[{reason['severity']}] {reason.get('account') or 'deck'}: {reason['message']}")


def render_agent_panel(session_state: Any, factory: Optional[Callable[[Any], Any]] = None) -> None:
    if not session_state.get("temp_path") or not os.path.exists(str(session_state.get("temp_path"))):
        return
    with st.expander("🧭 Agent workbench: investigate, put it in the report, export", expanded=bool(session_state.get(TURN_KEY))):
        work = session_state.get(KEY)
        if work is None:
            st.caption("An investigation session keeps what you asked, what the answers rested on, and the drafts you accept, until you close the tab. "
                       "Questions are answered by the model selected in the sidebar and are billed by the provider.")
            if st.button("Start a session on this workbook", key="agent_start"):
                with st.spinner("Reading the workbook…"):
                    try:
                        session_state[KEY] = (factory or _open_work)(session_state)
                    except Exception as exc:                                # noqa: BLE001
                        st.error(f"{type(exc).__name__}: {exc}")
                        return
                st.rerun()
            return
        status = work.status()
        if status.get("mapping_overrides"):
            st.caption("Manual mapping overrides in force (set in the app, read with the sources): "
                       + ", ".join(f"{k} → {v}" for k, v in status["mapping_overrides"].items()))
        if status.get("base_run_check") and status["base_run_check"] not in ("verified",):
            st.warning(f"The base run's check against this workbook: {status['base_run_check']}. An export is refused when it does not describe the workbook.")
        last_update = (work.deck or {}).get("last_update")
        if last_update and not last_update.get("complete"):
            st.warning(f"The last deck update was PARTIAL: {len(last_update.get('unfinished') or [])} item(s) left as returned. "
                       + " ".join(last_update.get("next_steps") or []))
        st.caption(f"Session {status['id']} · source version {status['source_version']} · base run {status['base_run'] or 'none'} · "
                   f"model calls {status['model_calls']}" + (f" of {status['max_model_calls']}" if status["max_model_calls"] else "")
                   + f" · tokens charged {status['budget']['charged_tokens']:,}"
                   + (f" of {status['budget']['limits']['max_tokens']:,}" if status["budget"]["limits"].get("max_tokens") else "")
                   + f" · routing {status['routing']}")
        if status["stale"]:
            st.warning(status["stale"] + ". It is read again before the next step; drafts that cite a figure that moved will stop standing.")
            if st.button("Read the workbook again now", key="agent_refresh"):
                result = work.refresh()
                st.session_state["agent_notice"] = work._effects_line(result.get("candidate_effects")) if result.get("ok") else str(result.get("error"))
                st.rerun()
        if st.session_state.get("agent_notice"):
            st.info("The workbook was read again: " + st.session_state.pop("agent_notice"))
        text = st.text_area("Ask a question, or say what to put in the report", key="agent_request", height=90,
                            placeholder="e.g. Why did this account move? / put that in the report / shorten it and put it in the report")
        a, b, c = st.columns(3)
        if a.button("Ask", key="agent_ask", disabled=not text.strip()):
            with st.spinner("Investigating…"):
                session_state[TURN_KEY] = work.ask(text.strip())
        if b.button("Put into report", key="agent_report"):
            with st.spinner("Making the draft…"):
                session_state[TURN_KEY] = work.report(text.strip())
        if c.button("Save session to a local file", key="agent_save"):
            st.caption("Saved to " + work.save())
        _show_turn(session_state.get(TURN_KEY))
        _show_layout(work, session_state)
        st.markdown("##### Drafts")
        _show_candidates(work, bool(work.source.base_results))
        accepted = [v for v in work.candidates_view() if v["status"] == "accepted"]
        if st.button(f"Export a deck from {len(accepted)} accepted draft(s)", key="agent_export", disabled=not accepted):
            with st.spinner("Writing the deck and checking the slides…"):
                # the session decides: one that wrote the whole book exports every accepted draft, one over a base run its edits,
                # and one with neither is refused in words (what to run first)
                session_state[EXPORT_KEY] = work.export()
        _show_export(session_state.get(EXPORT_KEY))
        open_items = work.unresolved()
        if open_items:
            st.markdown(f"##### Open items ({len(open_items)})")
            for item in open_items:
                st.write(f"({item['from']}) {item['account'] or 'workbook'}: {item['message']}")
