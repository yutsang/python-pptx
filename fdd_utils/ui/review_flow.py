"""The workspace: the workbook's tab on the left, what was read from it on the right, and a chat with the agent under them.

    pick an account  ->  left: the cells of its tab in Excel (the rows read are shaded)    right: the table the deck will draw from them
    type what is wrong ("the suppliers are missing", "group these", "write this one shorter")
    the agent looks at the tab with its tools and answers; a different reading of the tab comes as a preview with Apply / Discard,
    a paragraph it wrote and the verifier accepted comes with "Use this as the comment"

Nothing else changes: the mapping of tabs to accounts and the drawing of the deck are the code that was there. The commentary of the whole
book is written when the person asks for it (Write the comments), not when the file is processed. Everything runs on the session in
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
    return bool(session_state.get("workspace_mode", True))


def writing_all(session_state: Any) -> bool:
    """The whole-book run is asked for and has not finished: the page below is busy and typing here would stop it."""
    return bool(session_state.get("ai_run_requested")) and session_state.get("ai_results") is None and not session_state.get("book_error")


def _say(scope: str, role: str, text: str, **extra: Any) -> None:
    st.session_state.setdefault(f"ws_chat_{scope}", []).append({"role": role, "text": text, **extra})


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
    proposal = work.source.proposals.get(key)
    if not proposal:
        return
    lay = proposal["layout"]
    with st.container(border=True):
        st.markdown(f"**The agent proposes:** read the tab with {reading_text(lay)}. {proposal['rows_relabelled']} rows get a new label, "
                    f"{proposal['headings']} heading(s) in the deck, the figures do not change.")
        st.dataframe([{"Excel row": x["excel_row"], "now": x["was"], "would be": x["becomes"]} for x in proposal["preview"][:8]],
                     use_container_width=True, hide_index=True)
        a, b, _ = st.columns([1, 1, 4])
        if a.button("Apply", key=f"ws_apply_{key}"):
            with st.spinner("Reading the tab again…"):
                result = work.set_layout(key, lay.get("item_col", ""), lay.get("category_col", ""), bool(lay.get("block_headings")))
            session_state["layout_overrides"] = dict(work.layout_overrides)
            _say(f"{key}", "assistant", f"Done: {key} is read with {reading_text(lay)}." if result.get("ok") else f"The reading failed: {result.get('error')}")
            st.rerun()
        if b.button("Discard", key=f"ws_discard_{key}"):
            work.source.proposals.pop(key, None)
            st.rerun()


def _comment(work: Any, key: str) -> None:
    view = next((v for v in work.candidates_view() if v["account"] == key), None)
    if view is None:
        st.caption("No comment for this account yet. Ask the agent to write one, or use “Write the comments” above.")
        return
    st.markdown(view["text"])
    v = view["verification"]
    st.caption(("accepted · " if view["status"] == "accepted" else "") + f"{v['verified']} verified, {v['inference']} inference, "
               f"{v['failed']} failed, {v['unverified']} unverified" + (f" · {view['invalid_reason']}" if view["invalid_reason"] else ""))
    candidate = work.source.candidates.get(key)
    for verdict in (candidate.outcome.get("verdicts") if candidate else None) or []:
        if verdict.get("verdict") in ("failed", "unverified"):
            finding = next((f for f in verdict.get("findings") or [] if f.get("severity") in ("failed", "review")), {})
            st.warning(f"Refused: {verdict.get('text')}  \n{finding.get('message') or verdict.get('verdict')}")


def render_workspace(session_state: Any, factory: Optional[Callable[[Any], Any]] = None) -> None:
    from ..agent import layout as LY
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

    top, write_all, deck = st.columns([5, 2, 2])
    key = top.selectbox("Account", accounts, key="ws_account", label_visibility="collapsed",
                        format_func=lambda k: k + ("   ⚑ proposal waiting" if k in work.source.proposals else ""))
    if write_all.button("Write the comments", key="ws_write_all", help="The agent writes every account (a paid run)"):
        session_state["ai_run_requested"] = True
        session_state["ai_results"] = None
        st.rerun()
    if deck.button("Make the deck", key="ws_deck", disabled=not work.candidates_view()):
        with st.spinner("Writing the deck and checking the slides…"):
            session_state[EXPORT_KEY] = work.export()
        st.rerun()
    _show_export(session_state.get(EXPORT_KEY))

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
        rows = _scrape_rows(df)
        if rows:
            st.dataframe(rows, use_container_width=True, height=340, hide_index=True)
        st.caption(("the rows add up to the tab's total" if tie.get("ties") else f"the rows differ from the tab's total by {tie.get('difference'):,}"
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
    with st.expander("Comment", expanded=work.source.candidates.get(key) is not None):
        _comment(work, key)

    thread = st.session_state.get(f"ws_chat_{key}", [])
    for n, message in enumerate(thread):
        with st.chat_message(message["role"]):
            st.markdown(message["text"])
            if message.get("can_use") and n == len(thread) - 1:
                if st.button("Use this as the comment", key=f"ws_use_{key}_{n}"):
                    turn = work.report("", key)
                    thread[n]["can_use"] = False
                    _say(key, "assistant", "It is now the comment of this account." if getattr(turn, "ok", True) else "I could not put it in.")
                    if work.first_generation_accounts():
                        from ..agent import book as B
                        session_state["ai_results"] = B.results_for_deck(work)
                        session_state["pptx_ready"] = False
                    st.rerun()
    _proposal(work, key, session_state)
    text = st.chat_input("Tell the agent what is wrong with this account, or what to write", key="ws_input")
    if text:
        _say(key, "user", text)
        try:
            with st.spinner("The agent is looking at the tab…"):
                turn = work.ask(f"[{key}] {text}")
            _say(key, "assistant", _turn_text(turn), can_use=bool(turn.ok and turn.text))
        except Exception as exc:                                            # noqa: BLE001
            _say(key, "assistant", f"I could not run: {type(exc).__name__}: {exc}")
        st.rerun()
