"""The review workspace: step by step over what the run produced, with the agent beside each step.

    ② Data        where each account's figures come from and how the rows are grouped; say what is wrong, the agent looks at the tab and
                  proposes a different reading, you see the labels it would give and apply it
    ③ Commentary  each account's paragraph with what the verifier refused; say what to change, or let the agent fix a refused sentence
                  from the verifier's own words; accept what you are satisfied with
    ④ Deck        the existing export and its delivery decision (the deck is drawn by code that does not change)

The mapping of tabs to accounts and the drawing of the deck are not touched here. Everything runs on the session the commentary run left
in session_state (agent_run.WORK_KEY), the same one the Agent workbench below it uses, so a reading applied here is the one the next run
reads. Nothing is written by a model until a message is sent or a button that says so is pressed.
"""
from __future__ import annotations

from typing import Any, Callable, Dict, List, Optional

import streamlit as st

from .agent_panel import EXPORT_KEY, KEY, _open_work, _show_export, reading_card, reading_text

STAGES = ("data", "comment", "deck")
LABELS = {"data": "② Data", "comment": "③ Commentary", "deck": "④ Deck"}


def _go(stage: str) -> None:
    st.session_state["review_stage"] = stage


def _say(scope: str, role: str, text: str) -> None:
    st.session_state.setdefault(f"review_chat_{scope}", []).append({"role": role, "text": text})


def _chat(scope: str, placeholder: str, on_message: Callable[[str], None]) -> None:
    """The thread of this scope and the box under it. on_message(text) answers (it calls _say) and the page runs again."""
    for message in st.session_state.get(f"review_chat_{scope}", []):
        with st.chat_message(message["role"]):
            st.markdown(message["text"])
    text = st.chat_input(placeholder, key=f"review_input_{scope}")
    if text:
        _say(scope, "user", text)
        on_message(text)
        st.rerun()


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


def _thousands(value: Any) -> Any:
    try:
        return None if value is None else round(float(value) / 1000.0, 1)
    except (TypeError, ValueError):
        return None


def _deck_table(df: Any) -> List[Dict[str, Any]]:
    """The rows the deck's table is drawn from, in 千元 as the deck shows them: the tab's ready-made block when there is one, else the schedule."""
    import re
    t = df.attrs.get("presentation_detail_table") or {}
    if t.get("rows"):
        labels = t.get("period_labels") or {}
        periods = list(t.get("periods") or [])
        rows: List[Dict[str, Any]] = []

        def add(entry: Dict[str, Any], indent: str) -> None:
            rows.append({"": indent + str(entry.get("label")), **{labels.get(p, p): _thousands((entry.get("values") or {}).get(p)) for p in periods}})
            for child in entry.get("children") or []:
                add(child, "    ")

        for entry in t["rows"]:
            add(entry, "")
        if t.get("total_row"):
            add(t["total_row"], "")
        return rows
    periods = [c for c in df.columns if re.match(r"^\d{4}-\d{2}-\d{2}$", str(c))]
    return [{"": str(row[df.columns[0]]), **{p: _thousands(row.get(p)) for p in periods}} for _, row in df.iterrows()]


# ---------------------------------------------------------------------------------------------------------------------------
# ② data
# ---------------------------------------------------------------------------------------------------------------------------

def _stage_data(work: Any, session_state: Any) -> None:
    from ..agent import layout as LY
    accounts = [k for k in work.source.contracts if k in work.source.dfs]
    if not accounts:
        st.info("This workbook gave no account to review.")
        return
    in_force = {sheet for sheet in work.layout_overrides}

    def label(k: str) -> str:
        sheet = str(work.source.dfs[k].attrs.get("source_sheet_name") or "")
        return k + ("  ⚑ proposal waiting" if k in work.source.proposals else "  ✎ read your way" if sheet in in_force else "")

    key = st.selectbox("Account", accounts, key="review_account", format_func=label)
    try:
        d = LY.describe_account(work.source, key, rows=200)
    except Exception as exc:                                                # noqa: BLE001
        st.warning(f"{type(exc).__name__}: {exc}")
        return
    tie = d.get("tie") or {}
    st.caption(f"Read from sheet {d['sheet']!r}, {d['rows_read']} rows · "
               + ("the rows add up to the tab's total" if tie.get("ties") else
                  f"the rows differ from the tab's total by {tie.get('difference'):,}" if tie.get("checked") else "no total row to check against")
               + (f" · read with {reading_text(d['layout_in_force'])}" if d.get("layout_in_force") else ""))
    first, second, third = st.tabs(["The table the deck draws (千元)", "Rows of the schedule (yuan)", "Columns of the tab"])
    with first:
        rows = _deck_table(work.source.dfs[key])
        st.dataframe(rows, use_container_width=True, hide_index=True) if rows else st.caption("Nothing to draw for this account.")
        rv = d.get("report_view")
        if rv:
            st.caption(f"Drawn from a block of the tab: label column {rv['label_col']}, rows {rv['header_row']} to {rv['last_row_read']}, "
                       f"{rv['headings_in_the_source']} heading row(s) in the source block.")
    with second:
        st.dataframe([{"Excel row": r["excel_row"], "label as read": r["label"], "latest figure": r["latest"]} for r in d["rows"]],
                     use_container_width=True, hide_index=True)
    with third:
        st.dataframe([{"column": c["col"], "header": c["header"], "role": c["role"], "text rows": c["text_rows"], "figure rows": c["number_rows"],
                       "different texts": c["distinct_text"], "examples": ", ".join(c.get("examples") or [])}
                      for c in d.get("columns") or [] if c["text_rows"] or c["number_rows"]], use_container_width=True, hide_index=True)
    if d["repeated_labels"]:
        st.warning(f"{len(d['repeated_labels'])} label(s) stand on several rows, e.g. {d['repeated_labels'][0]['label']!r} on "
                   f"{d['repeated_labels'][0]['times']} rows: the deck cannot tell them apart.")
    if rv and rv["headings_in_the_source"] and not (d.get("layout_in_force") or {}).get("block_headings"):
        st.warning(f"The source block has {rv['headings_in_the_source']} heading row(s) over its items that the deck does not show.")

    def on_message(text: str) -> None:
        try:
            with st.spinner("The agent is looking at the tab…"):
                turn = work.ask(f"[{key}] {text}")
            _say(f"data_{key}", "assistant", _turn_text(turn))
        except Exception as exc:                                            # noqa: BLE001
            _say(f"data_{key}", "assistant", f"I could not run: {type(exc).__name__}: {exc}")

    st.markdown("**Tell the agent what is wrong with this account's data**")
    _chat(f"data_{key}", "e.g. the suppliers are missing / group these under their category / why is this row here?", on_message)
    reading_card(work, key, session_state, d, prefix="review_layout")
    st.button("The data is right → ③ Commentary", key="review_to_comment", on_click=_go, args=("comment",))


# ---------------------------------------------------------------------------------------------------------------------------
# ③ commentary
# ---------------------------------------------------------------------------------------------------------------------------

def _refused(work: Any, key: str) -> List[Dict[str, str]]:
    candidate = work.source.candidates.get(key)
    out = []
    for v in (candidate.outcome.get("verdicts") if candidate else None) or []:
        if v.get("verdict") in ("failed", "unverified"):
            finding = next((f for f in v.get("findings") or [] if f.get("severity") in ("failed", "review")), {})
            out.append({"text": str(v.get("text") or ""), "why": str(finding.get("message") or v.get("verdict")), "code": str(finding.get("code") or "")})
    return out


def _sync_results(work: Any, session_state: Any) -> None:
    """What the commentary tabs and the deck button read follows the session after an edit."""
    from ..agent import book as B
    if work.first_generation_accounts():
        session_state["ai_results"] = B.results_for_deck(work)
        session_state["pptx_ready"] = False


def _stage_comment(work: Any, session_state: Any) -> None:
    views = {v["account"]: v for v in work.candidates_view()}
    accounts = [k for k in work.source.contracts if k in work.source.dfs]
    if not accounts:
        return

    def label(k: str) -> str:
        v = views.get(k)
        if v is None:
            return k + "  – no draft"
        refused = bool(_refused(work, k)) and v["status"] != "accepted"
        return k + ("  ✔ accepted" if v["status"] == "accepted" and not refused else "  ⚠ refused sentences" if refused
                    else "  ✎ draft" if v["status"] == "validated" else "  ✗ no longer stands" if v["status"] == "invalid" else "  ✗ failed checks")

    key = st.selectbox("Account", accounts, key="review_comment_account", format_func=label)
    view = views.get(key)
    if view is None:
        st.info("No paragraph yet for this account.")
        if st.button(f"Write {key}", key=f"review_write_{key}"):
            with st.spinner("Writing…"):
                work.draft_entity([key])
            _sync_results(work, session_state)
            st.rerun()
    else:
        if view["invalid_reason"]:
            st.error(view["invalid_reason"] + ". Write it again from the data as it is now.")
        st.markdown(view["text"])
        v = view["verification"]
        st.caption(f"{v['verified']} verified, {v['inference']} inference, {v['failed']} failed, {v['unverified']} unverified")
        for item in view["unresolved"]:
            st.warning("Open: " + item)
        refused = _refused(work, key)
        for n, r in enumerate(refused):
            with st.container(border=True):
                st.markdown(f"**Refused:** {r['text']}")
                st.caption(r["why"])

                def fix(r=r) -> None:
                    try:
                        with st.spinner("The agent is correcting the sentence…"):
                            turn = work.edit(f"Correct this sentence so the verifier accepts it, changing nothing else. Sentence: {r['text']} "
                                             f"Verifier: {r['why']}", key)
                        _say(f"comment_{key}", "assistant", _turn_text(turn))
                        _sync_results(work, session_state)
                    except Exception as exc:                                # noqa: BLE001
                        _say(f"comment_{key}", "assistant", f"I could not run: {type(exc).__name__}: {exc}")

                if st.button("Let the agent correct this sentence from the verifier's words", key=f"review_fix_{key}_{n}"):
                    fix()
                    st.rerun()
        a, b, c = st.columns(3)
        if view["status"] == "validated" and a.button("Accept this paragraph", key=f"review_accept_{key}"):
            work.accept(key)
            _sync_results(work, session_state)
            st.rerun()
        if view["status"] == "accepted" and a.button("Take back acceptance", key=f"review_unaccept_{key}"):
            work.unaccept(key)
            st.rerun()
        if b.button("Write it again from the data", key=f"review_again_{key}"):
            with st.spinner("Writing…"):
                work.draft_entity([key])
            _sync_results(work, session_state)
            st.rerun()

    def on_message(text: str) -> None:
        try:
            with st.spinner("The agent is rewriting the paragraph…"):
                turn = work.edit(text, key)
            _say(f"comment_{key}", "assistant", _turn_text(turn))
            _sync_results(work, session_state)
        except Exception as exc:                                            # noqa: BLE001
            _say(f"comment_{key}", "assistant", f"I could not run: {type(exc).__name__}: {exc}")

    st.markdown("**Tell the agent what to change in this paragraph**")
    _chat(f"comment_{key}", "e.g. shorter / name the three largest suppliers / drop the sentence about ageing", on_message)
    st.button("The commentary is right → ④ Deck", key="review_to_deck", on_click=_go, args=("deck",))


# ---------------------------------------------------------------------------------------------------------------------------
# ④ deck
# ---------------------------------------------------------------------------------------------------------------------------

def _stage_deck(work: Any, session_state: Any) -> None:
    views = work.candidates_view()
    accepted = [v for v in views if v["status"] == "accepted"]
    marked = [v["account"] for v in views if v["status"] != "accepted" and _refused(work, v["account"])]
    st.markdown(f"{len(accepted)} paragraph(s) accepted" + (f" · {len(marked)} with sentences the verifier refused ({', '.join(marked[:6])}), "
                                                            "which go into the deck marked and hold its delivery" if marked else ""))
    st.caption("The deck is drawn by the same code as before; this step only writes it from what you accepted.")
    if st.button("Write the deck", key="review_export", disabled=not (accepted or work.first_generation_accounts())):
        with st.spinner("Writing the deck and checking the slides…"):
            session_state[EXPORT_KEY] = work.export()
        st.rerun()
    _show_export(session_state.get(EXPORT_KEY))


# ---------------------------------------------------------------------------------------------------------------------------

def render_review_workspace(session_state: Any, factory: Optional[Callable[[Any], Any]] = None) -> None:
    import os
    if not session_state.get("temp_path") or not os.path.exists(str(session_state.get("temp_path"))):
        return
    st.markdown("### Review step by step")
    work = session_state.get(KEY)
    if work is None:
        st.caption("Look at what was read from the workbook, and tell the agent what to change, before and after the commentary is written. "
                   "Opening it reads the workbook and asks no model anything.")
        if st.button("Open the review", key="review_open"):
            with st.spinner("Reading the workbook…"):
                try:
                    session_state[KEY] = (factory or _open_work)(session_state)
                except Exception as exc:                                    # noqa: BLE001
                    st.error(f"{type(exc).__name__}: {exc}")
                    return
            st.rerun()
        return
    st.session_state.setdefault("review_stage", "data")
    st.radio("Step", STAGES, key="review_stage", horizontal=True, format_func=lambda s: LABELS[s])
    stage = st.session_state["review_stage"]
    (_stage_data if stage == "data" else _stage_comment if stage == "comment" else _stage_deck)(work, session_state)
