"""The workspace: every account of the workbook as a tab, the tab's cells on the left, what was read from them on the right, a chat under them.

    step 2, data      one tab per account: left the cells of the workbook's tab as Excel shows them, right what was read (the table the deck
                      draws), under them a chat with the agent. Tell it what is wrong. One OK for the whole list writes the comments.
    step 3, comments  the same tabs: left the comment, right the table, a chat under them. Tell the agent what to change. One OK writes the deck.

The only other controls are the Apply under a different reading of a tab the agent proposed (a person applies it, the agent never does) and
the Undo of one that was applied. The mapping of tabs to accounts and the drawing of the deck are the code that was there. The commentary of
the whole book is written when the person says OK in step 2, not when the file is processed. Everything runs on the session in
session_state (agent_run.WORK_KEY), so a reading applied here is the one the whole-book run reads.
"""
from __future__ import annotations

import os
import re
from typing import Any, Callable, Dict, List, Optional

import pandas as pd
import streamlit as st

from .agent_panel import EXPORT_KEY, KEY, _open_work, _show_export, reading_text


def workspace_on(session_state: Any) -> bool:
    """The workspace is the page of a single file. A batch of entities and the replayed demo keep the page they had."""
    if not session_state.get("workspace_mode", True) or session_state.get("batch_entity_order"):
        return False
    from .ai_panel import _is_demo_file
    return not _is_demo_file(session_state)


def writing_all(session_state: Any) -> bool:
    """The whole-book run is asked for and has not finished: the page below is busy and typing here would stop it."""
    return bool(session_state.get("ai_run_requested")) and session_state.get("ai_results") is None and not session_state.get("book_error")


def stage(session_state: Any) -> str:
    """'data' until the comments exist, then 'comments'."""
    return "comments" if session_state.get("ai_results") else "data"


def _say(scope: str, role: str, text: str) -> None:
    st.session_state.setdefault(f"ws_chat_{scope}", []).append({"role": role, "text": text})


def _turn_text(turn: Any) -> str:
    lines: List[str] = []
    if turn.text:
        lines.append(str(turn.text))
    lines += [f"- {u}" for u in turn.unresolved]
    if turn.question:
        lines.append(str(turn.question))
    if (turn.report or {}).get("model_error"):
        lines.append(f"The model did not answer: {turn.report['model_error']}")
    elif not turn.ok and turn.stop_reason:
        lines.append(f"(it stopped: {str(turn.stop_reason).replace('_', ' ')})")
    return "\n".join(lines) or "I found nothing to change."


def _k(value: Any) -> Any:
    try:
        return None if value is None or pd.isna(value) else round(float(value) / 1000.0, 1)
    except (TypeError, ValueError):
        return None


def _scrape_rows(df: Any) -> List[Dict[str, Any]]:
    """What was read, as the deck will draw it (千元): the tab's ready-made block when it has one, else the schedule's rows, with the rows
    that share a category grouped under a heading by the deck's own rule."""
    from ..pptx.helpers import _group_plan_rows_by_category
    t = df.attrs.get("presentation_detail_table") or {}
    labels = t.get("period_labels") or {}
    if t.get("rows"):
        periods = list(t.get("periods") or [])
        entries = [{"kind": "data", "label": str(r.get("label")), "values": dict(r.get("values") or {}), "children": r.get("children")} for r in t["rows"]]
        total = t.get("total_row")
    else:
        periods = [c for c in df.columns if re.match(r"^\d{4}-\d{2}-\d{2}$", str(c))]
        rows = [(str(r[df.columns[0]]), {p: r.get(p) for p in periods}) for _, r in df.iterrows()]
        total = None
        entries = [{"kind": "data", "label": a, "values": b} for a, b in rows]
    if not any(e.get("children") for e in entries):
        entries = _group_plan_rows_by_category([{k: v for k, v in e.items() if k != "children"} for e in entries])
    out: List[Dict[str, Any]] = []
    for e in entries:
        kind = e.get("kind")
        head = {"": ("▸ " if kind == "group" else "      " if kind == "grouped" else "") + str(e.get("label"))}
        out.append({**head, **({} if kind == "group" else {labels.get(p, p): _k((e.get("values") or {}).get(p)) for p in periods})})
        for child in e.get("children") or []:
            out.append({"": "      " + str(child.get("label")), **{labels.get(p, p): _k((child.get("values") or {}).get(p)) for p in periods}})
    if total:
        out.append({"": str(total.get("label") or "合计"), **{labels.get(p, p): _k((total.get("values") or {}).get(p)) for p in periods}})
    return out


def _cell(value: Any) -> str:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, float):
        return f"{value:,.2f}".rstrip("0").rstrip(".")
    if isinstance(value, int) and not isinstance(value, bool):
        return f"{value:,}"
    return str(value)


def _excel_view(work: Any, df: Any, d: Dict[str, Any]) -> Optional[Any]:
    """The cells of the account's tab as Excel shows them (row numbers, column letters), a window around what was read, the rows of the
    schedule shaded yellow and the ready-made block the deck draws shaded blue."""
    from ..agent import layout as LY
    sheet, raw = LY._raw_of(work.source, df)
    if raw is None or raw.empty:
        return None
    rows = [int(x) for x in df.get("__source_row_idx", []) if x is not None and not pd.isna(x)]
    rv = d.get("report_view")
    first = min(rows + ([rv["header_row"] - 1] if rv else []) or [0])
    last = max(rows + ([rv["last_row_read"] - 1] if rv else []) or [0])
    r0 = max(first - 4, 0)
    r1 = min(raw.shape[0], max(last + 8, first + 40), first + 160)
    c1 = min(raw.shape[1], max(16, (LY.index_of(rv["label_col"]) + 8) if rv else 16), 48)
    view = raw.iloc[r0:r1, :c1].map(_cell)
    view.index = [r + 1 for r in range(r0, r1)]
    view.columns = [LY.letter(c) for c in range(c1)]
    shade = pd.DataFrame("", index=view.index, columns=view.columns)
    for r in rows:
        if r0 <= r < r1:
            shade.loc[r + 1, view.columns[: min(c1, 14)]] = "background-color: rgba(255, 200, 0, 0.22)"
    if rv:
        c0 = LY.index_of(rv["label_col"])
        for r in range(rv["header_row"], min(rv["last_row_read"], r1) + 1):
            if r0 < r <= r1:
                shade.loc[r, view.columns[c0: min(c1, c0 + 8)]] = "background-color: rgba(70, 150, 255, 0.25)"
    return view.style.apply(lambda _: shade, axis=None)


# ---------------------------------------------------------------------------------------------------------------------------

def _proposal(work: Any, key: str, session_state: Any) -> None:
    """A different reading of the tab the agent proposed. Typing something else in the chat leaves it unapplied; Apply is the person's."""
    proposal = work.source.proposals.get(key)
    if not proposal:
        return
    lay = proposal["layout"]
    with st.container(border=True):
        st.markdown(f"**The agent proposes:** read the tab with {reading_text(lay)}. {proposal['rows_relabelled']} rows get a new label, "
                    f"{proposal['headings']} heading(s) in the deck, the figures do not change.")
        st.dataframe([{"Excel row": x["excel_row"], "now": x["was"], "would be": x["becomes"]} for x in proposal["preview"][:8]],
                     use_container_width=True, hide_index=True)
        if st.button("Apply", key=f"ws_apply_{key}"):
            with st.spinner("Reading the tab again…"):
                result = work.set_layout(key, lay.get("item_col", ""), lay.get("category_col", ""), bool(lay.get("block_headings")))
            session_state["layout_overrides"] = dict(work.layout_overrides)
            _say(key, "assistant", f"Done: {key} is read with {reading_text(lay)}." if result.get("ok") else f"The reading failed: {result.get('error')}")
            st.rerun()


def _comment(work: Any, key: str) -> None:
    view = next((v for v in work.candidates_view() if v["account"] == key), None)
    if view is None:
        st.caption("No comment was written for this account. Tell the agent what to write.")
        return
    st.markdown(view["text"])
    v = view["verification"]
    st.caption(f"{v['verified']} verified, {v['inference']} inference, {v['failed']} failed, {v['unverified']} unverified"
               + (f" · {view['invalid_reason']}" if view["invalid_reason"] else ""))
    candidate = work.source.candidates.get(key)
    for verdict in (candidate.outcome.get("verdicts") if candidate else None) or []:
        if verdict.get("verdict") in ("failed", "unverified"):
            finding = next((f for f in verdict.get("findings") or [] if f.get("severity") in ("failed", "review")), {})
            st.warning(f"Refused: {verdict.get('text')}  \n{finding.get('message') or verdict.get('verdict')}")


def _scrape(df: Any, caption: str = "") -> None:
    rows = _scrape_rows(df)
    if rows:
        st.dataframe(rows, use_container_width=True, height=340, hide_index=True)
    if caption:
        st.caption(caption)


def _digest(work: Any, key: str) -> Any:
    candidate = work.source.candidates.get(key)
    return (candidate.claims_digest, bool(candidate.accepted)) if candidate else None


def _reply(work: Any, key: str, text: str, comments: bool) -> str:
    """What the agent answers. In step 2 anything typed is a question about the tab (a different reading comes back as a proposal). In step 3
    it is an instruction for the comment, unless it ends with a question mark: the agent rewrites the paragraph from the evidence it has, the
    verifier checks it, and only a paragraph that passes replaces the comment."""
    if not comments or text.strip().endswith(("?", "？")):
        return _turn_text(work.ask(f"[{key}] {text}"))
    before = _digest(work, key)
    turn = work.edit(text, key, accept=True)
    after = _digest(work, key)
    if after is not None and after != before and after[1]:
        return "Changed. The comment on the left is the new one." + "".join(f"\n- {u}" for u in turn.unresolved)
    return _turn_text(turn) + "\n\nThe comment stays as it was."


def _chat(work: Any, key: str, session_state: Any, comments: bool) -> None:
    for message in st.session_state.get(f"ws_chat_{key}", []):
        with st.chat_message(message["role"]):
            st.markdown(message["text"])
    _proposal(work, key, session_state)
    text = st.chat_input("Tell the agent what to change in this comment" if comments else "Tell the agent what is wrong with this tab", key=f"ws_input_{key}")
    if not text:
        return
    _say(key, "user", text)
    try:
        with st.spinner("The agent is working on it…" if comments else "The agent is looking at the tab…"):
            _say(key, "assistant", _reply(work, key, text, comments))
        if comments:
            session_state["pptx_ready"] = False
    except Exception as exc:                                                # noqa: BLE001
        _say(key, "assistant", f"I could not run: {type(exc).__name__}: {exc}")
    st.rerun()


def _data_tab(work: Any, key: str, session_state: Any) -> None:
    from ..agent import layout as LY
    df = work.source.dfs[key]
    try:
        d = LY.describe_account(work.source, key, rows=200)
    except Exception as exc:                                                # noqa: BLE001
        st.warning(f"{type(exc).__name__}: {exc}")
        return
    tie = d.get("tie") or {}
    left, right = st.columns(2)
    with left:
        st.markdown(f"**Excel tab** `{d['sheet']}`")
        view = _excel_view(work, df, d)
        if view is not None:
            st.dataframe(view, use_container_width=True, height=340)
            st.caption("Yellow: the rows read as the schedule" + (" · blue: the ready-made table the deck draws" if d.get("report_view") else ""))
    with right:
        st.markdown("**Read from it** (千元, as the deck will draw it)")
        _scrape(df, ("the rows add up to the tab's total" if tie.get("ties") else f"the rows differ from the tab's total by {tie.get('difference'):,}"
                     if tie.get("checked") else "no total row to check against")
                + (f" · read with {reading_text(d['layout_in_force'])}" if d.get("layout_in_force") else ""))
        if d["repeated_labels"]:
            st.caption(f"⚠ {len(d['repeated_labels'])} label(s) stand on several rows: the deck cannot tell them apart")
        rv = d.get("report_view")
        if rv and rv["headings_in_the_source"] and not (d.get("layout_in_force") or {}).get("block_headings"):
            st.caption(f"⚠ the tab's table has {rv['headings_in_the_source']} heading row(s) the deck does not show")
        if d.get("layout_in_force") and st.button("Undo the new reading of this tab", key=f"ws_undo_{key}"):
            work.clear_layout(key)
            session_state["layout_overrides"] = dict(work.layout_overrides)
            st.rerun()
    _chat(work, key, session_state, comments=False)


def _comment_tab(work: Any, key: str, session_state: Any) -> None:
    left, right = st.columns(2)
    with left:
        st.markdown("**Comment**")
        _comment(work, key)
    with right:
        st.markdown("**Read from the tab** (千元)")
        _scrape(work.source.dfs[key])
    _chat(work, key, session_state, comments=True)


def render_workspace(session_state: Any, factory: Optional[Callable[[Any], Any]] = None) -> None:
    if not session_state.get("temp_path") or not os.path.exists(str(session_state.get("temp_path"))):
        return
    if writing_all(session_state):
        st.info("Writing the comments of every account… the workspace opens when it is done (typing now would stop the run).")
        return
    work = session_state.get(KEY)
    if work is None:
        if session_state.get("workspace_error"):
            st.error(session_state["workspace_error"])
            if st.button("Try again", key="ws_retry"):
                session_state.pop("workspace_error", None)
                st.rerun()
            return
        try:
            with st.spinner("Reading the workbook for the agent…"):
                session_state[KEY] = work = (factory or _open_work)(session_state)
        except Exception as exc:                                            # noqa: BLE001
            session_state["workspace_error"] = f"{type(exc).__name__}: {exc}"
            st.rerun()
            return
    accounts = [k for k in work.source.contracts if k in work.source.dfs]
    if not accounts:
        st.info("The agent found no account to work on in this workbook.")
        return

    comments = stage(session_state) == "comments"
    words, ok = st.columns([5, 2])
    words.markdown("**Step 3 · Comments.** Left the comment, right the table it rests on. Tell the agent what to change in a tab; OK when every comment is right."
                   if comments else
                   "**Step 2 · Data.** Left the workbook's tab as Excel shows it, right what was read from it. Tell the agent what is wrong in a tab; "
                   "OK when every tab is right (it then writes every comment, which is a paid run).")
    if ok.button("OK, make the deck" if comments else "OK, write the comments", type="primary", key="ws_ok", use_container_width=True):
        if comments:
            with st.spinner("Writing the deck and checking the slides…"):
                session_state[EXPORT_KEY] = work.export()
        else:
            session_state["ai_run_requested"] = True
            session_state["ai_results"] = None
        st.rerun()
    if comments:
        decision = session_state.get("delivery_decision")
        if decision and decision.get("status") != "ready" and not session_state.get(EXPORT_KEY):     # what the run found, until a deck made now replaces it
            from ..delivery import DeliveryDecision, banner
            (st.error if decision.get("status") == "blocked" else st.warning)(banner(DeliveryDecision.from_dict(decision), limit=3).replace("\n", "\n\n"))
        _show_export(session_state.get(EXPORT_KEY))

    for key, tab in zip(accounts, st.tabs(accounts)):
        with tab:
            (_comment_tab if comments else _data_tab)(work, key, session_state)
