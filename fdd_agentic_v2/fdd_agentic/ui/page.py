"""The page of FDD Agent 2.0.

It looks and is worked the way the first product's page is: the model and the databook on the left with the "inc NAV&QoE" tick box; the entity,
the Financials sheet and the language, then Process Data; and after that the steps Financials, Supporting, Comments and NAV & QoE, with the deck
at the right end of the bar. What is behind it is different: Process Data reads the workbook and hands the report to one agent, the page
shows what the agent is doing while it works (and can stop it), and the review is of the agent's report: its marks, what it left open, the
person's remarks, a partial rewrite of the sections the person names, and the deck with its delivery status.

Everything the page does goes through fdd_agentic.product; the page itself calls no model and holds no figure."""
from __future__ import annotations

import html
import inspect
import os
import re
import time
import traceback
from typing import Any, Dict, List, Optional

import pandas as pd
import streamlit as st

from .. import product
from ..report import checks as K
from ..report.state import ACCOUNT, BAND, BODY, BRIDGE, ITEM, SUMMARY
from . import runner

STEPS = {"1": "Financials", "2": "Supporting", "3": "Comments", "5": "NAV & QoE", "6": "Review"}
NAV_QOE_KEY = "include_nav_qoe"
#: what the page itself last put in the entity box and in its dropdown: a value that still equals it was not chosen by a person
ENTITY_AUTO, ENTITY_DROPDOWN_AUTO = "_entity_auto", "_entity_dropdown_auto"
#: words of a file name that say what the file is, not whose it is (the first product's list, in its fdd_app.py)
_FILENAME_STRIP_WORDS = {"project", "databook", "data", "book", "workbook", "fdd", "template", "final", "draft", "copy", "v1", "v2", "v3", "xlsx", "xls", "confidential"}


def entity_from_filename(filename: str) -> str:
    """The name a file's own name gives, as the first product read it: "Project Alder_databook_final.xlsx" -> "Alder"."""
    stem = os.path.splitext(os.path.basename(str(filename or "")))[0]
    return " ".join(t for t in re.sub(r"[._-]+", " ", stem).split() if t.lower() not in _FILENAME_STRIP_WORDS).strip()
_MARK = {"blocked": "🔴", "review": "🟠"}
_CLASS = {K.RED: "fdd-hallucination-clause", K.ORANGE: "fdd-reasoning-clause", K.BLUE: "fdd-inference-clause"}
_PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

CSS = """
<style>
.block-container {padding-top: 4.5rem; max-width: 100% !important;}
.stTabs [data-baseweb="tab-list"] {gap: 2px;}
.stTabs [data-baseweb="tab"] {padding: 10px 20px;}
.main .block-container {max-width: 100%; padding-left: 2rem; padding-right: 2rem;}
[data-testid="stAppViewContainer"] {max-width: 100%;}
footer {visibility: hidden;}
footer:after {content: 'Made with Yuu, D&A Hub, TRNS, HK'; visibility: visible; display: block; text-align: center; padding: 5px;
              color: rgba(120, 120, 120, 0.6); font-size: 0.8rem;}
.fdd-final-commentary {padding: 0.9rem 1rem; border-radius: 0.75rem; border: 1px solid rgba(120, 120, 120, 0.22); background: rgba(120, 120, 120, 0.06);
                       color: inherit; line-height: 1.65; max-height: 420px; overflow-y: auto;}
.fdd-final-commentary p {margin: 0 0 0.8rem 0;}
.fdd-final-commentary p:last-child {margin-bottom: 0;}
.fdd-hallucination-clause {background-color: rgba(248, 113, 113, 0.22); color: inherit; font-weight: 600; padding: 1px 6px; border-radius: 999px;
                           border: 1px solid rgba(248, 113, 113, 0.38);}
.fdd-reasoning-clause {background-color: rgba(251, 146, 60, 0.22); color: inherit; font-weight: 600; padding: 1px 6px; border-radius: 999px;
                       border: 1px solid rgba(251, 146, 60, 0.38);}
.fdd-inference-clause {background-color: rgba(96, 165, 250, 0.20); color: inherit; padding: 1px 6px; border-radius: 999px; border: 1px solid rgba(96, 165, 250, 0.38);}
.fdd-person {border-left: 3px solid rgba(120, 120, 120, 0.5); padding-left: 0.6rem;}
div[role="radiogroup"] {gap: 0.35rem; flex-wrap: nowrap; overflow-x: auto;}
</style>
"""


def _wide(widget: Any) -> Dict[str, Any]:
    """Full width, in the spelling this Streamlit takes (`width="stretch"` replaced `use_container_width=True`; a machine may have either)."""
    try:
        return {"width": "stretch"} if "width" in inspect.signature(widget).parameters else {"use_container_width": True}
    except (TypeError, ValueError):
        return {}


def _plain(frame: Any) -> Any:
    """A frame as text for display, built from its cells and nothing else. The frames the reader makes carry other frames in `.attrs`, and
    pandas 3 compares attrs when it copies (`astype` raised "the truth value of a DataFrame is ambiguous"); a missing cell shows as nothing,
    whichever string dtype the machine's pandas uses."""
    if frame is None:
        return None
    columns, seen = [], {}
    for name in [str(c) for c in frame.columns]:
        seen[name] = seen.get(name, 0) + 1
        columns.append(name if seen[name] == 1 else f"{name} ({seen[name]})")

    def cell(value: Any) -> str:
        if value is None or (isinstance(value, float) and value != value):
            return ""
        text = str(value)
        return "" if text in ("nan", "NaN", "None", "<NA>", "NaT") else text

    return pd.DataFrame({name: [cell(v) for v in frame.iloc[:, i].tolist()] for i, name in enumerate(columns)})


def _busy(session: Any) -> bool:
    run = runner.current(session)
    return run is not None and run.running


# -- the left column ----------------------------------------------------------------------------------------------------------------

def _sidebar() -> None:
    state = st.session_state
    with st.sidebar:
        try:
            choices = product.page_model_choices()
            default = product.default_model()
        except product.ProductError as exc:
            st.error(str(exc))
            choices, default = [{"key": product.OFFLINE_DEMO, "label": product.OFFLINE_DEMO_LABEL, "ready": True}], product.OFFLINE_DEMO
        by_key = {c["key"]: c for c in choices}
        if state.get("model_choice_key") not in by_key:
            state["model_choice_key"] = default
        st.markdown("**🤖 AI Model**")
        keys = list(by_key)
        chosen = st.selectbox("AI Model", options=keys, index=keys.index(state["model_choice_key"]), label_visibility="collapsed",
                              format_func=lambda k: by_key[k]["label"] + ("" if by_key[k]["ready"] else " ⚠️ not configured"))
        state["model_choice_key"] = chosen
        if not by_key[chosen]["ready"]:
            st.caption(f"⚠️ {by_key[chosen]['label']} is not configured — set its api_key in config.yml. A run on it stops at once (it is never sent to another model).")
        elif chosen == product.OFFLINE_DEMO:
            st.caption("🤖 AI Mode: the offline scripted analyst. No model is called; the deck says so.")
        else:
            st.caption(f"🤖 AI Mode: {by_key[chosen]['label']}")
        st.markdown("**📁 Databook File(s)**")
        uploaded = st.file_uploader("Upload Excel file(s)", accept_multiple_files=False, key="file_uploader",
                                    help="Upload one databook (.xlsx). The agent writes the report of the entity you choose.")
        if uploaded is not None:
            name = str(uploaded.name)
            if not name.lower().endswith((".xlsx", ".xlsm")):
                st.error("Please upload an Excel workbook (.xlsx or .xlsm).")
            else:
                path = product.keep_upload(name, uploaded.getvalue())
                if state.get("temp_path") != path:
                    _new_workbook(path, name)
                st.success(f"✅ File loaded: {name}")
        elif not state.get("temp_path"):
            st.warning("⚠️ Please upload a databook file to begin")
        st.checkbox("inc NAV&QoE", value=True, key=NAV_QOE_KEY,
                    help="Also add the quality-of-earnings (QoE) and net-asset (NAV) tables of the databook as two pages at the end of the deck, when the workbook has them.")
        with st.expander("📂 Saved reports"):
            rows = product.list_sessions(20)
            if not rows:
                st.caption("No saved report yet.")
            else:
                labels = {r["id"]: f"{r.get('saved') or ''} · {r.get('workbook')} · {r.get('entity') or '-'} · {r.get('outcome') or 'not run'}" for r in rows}
                picked = st.selectbox("Saved report", options=list(labels), format_func=lambda k: labels[k], label_visibility="collapsed", key="saved_pick")
                if st.button("Open", key="saved_open", **_wide(st.button)):
                    try:
                        state["report"] = product.open_report(picked)
                        state["deck"] = None
                        state["temp_path"] = str(state["report"].source.workbook_path)
                        state["uploaded_filename"] = os.path.basename(state["temp_path"])
                        st.rerun()
                    except product.ProductError as exc:
                        st.error(str(exc))


def _new_workbook(path: str, name: str) -> None:
    state = st.session_state
    state["temp_path"], state["uploaded_filename"] = path, name
    for key in ("report", "deck", "workbook_info", "entity_name", "entity_text_input", "entity_dropdown", "selected_sheet", "language_user_set",
                "prev_entity_dropdown", ENTITY_AUTO, ENTITY_DROPDOWN_AUTO):
        state.pop(key, None)


# -- before Process Data --------------------------------------------------------------------------------------------------------------

def _controls() -> None:
    state = st.session_state
    path = state.get("temp_path")
    have_file = bool(path and os.path.exists(path))
    if have_file and (state.get("workbook_info") or {}).get("workbook") != path:
        with st.spinner("Reading the workbook's sheets…"):
            try:
                state["workbook_info"] = product.open_workbook(path)
            except Exception as exc:                                         # noqa: BLE001
                state["workbook_info"] = {"workbook": path, "entities": [], "financials_sheets": [], "language": "Eng", "error": f"{type(exc).__name__}: {exc}"}
    info = state.get("workbook_info") or {}
    unreadable = info.get("error") or (info.get("entities_error") if have_file and not info.get("financials_sheets") else "")
    if have_file and unreadable:
        product.note_error("reading the workbook's sheets", str(unreadable))
        st.error(f"This file could not be read as a workbook ({str(unreadable)[:200]}). Upload the databook as an .xlsx file.")
    label_entity, label_sheet = st.columns(2)
    label_entity.markdown("**🏢 Entity Name**")
    label_sheet.markdown("**📊 Financial Statement Sheet**")
    pick_entity, pick_sheet = st.columns(2)
    with pick_entity:
        if not have_file:
            st.info("👈 Please upload a databook file first")
        else:
            # 2026-12-22, the owner on the first run: the entity was no longer found by itself. Three things were short of the first
            # product's page. The name read off the file was not offered, so a workbook that names no entity left the box empty. The
            # language was set further down the page, after this, so the half of a two-language name was never chosen. And the box was
            # filled once and never again. Now: the workbook's names and the file's; the box holds the suggestion until a person picks or
            # types something else (the first product's batch page does the same); with several names the first is filled in and the
            # page says to check it.
            from .views import build_entity_selector_model
            if not state.get("language_user_set"):
                state["language"] = info.get("language") or "Eng"
            found = list(info.get("entities") or [])
            from_file = entity_from_filename(state.get("uploaded_filename") or "")
            stored = str(state.get("entity_text_input") or "")
            still_auto = not stored or stored == state.get(ENTITY_AUTO, "")
            model = build_entity_selector_model(found + ([from_file] if from_file and from_file not in found else []),
                                                current_entity_name="" if still_auto else stored, preferred_language=state.get("language"))
            suggested = model["text_value"] or (model["dropdown_options"][0] if model["dropdown_options"] else "")
            if still_auto:
                state["entity_text_input"], state[ENTITY_AUTO] = suggested, suggested
            if model["show_dropdown"]:
                options = [""] + model["dropdown_options"]
                if state.get("entity_dropdown") not in options or state.get("entity_dropdown") == state.get(ENTITY_DROPDOWN_AUTO):
                    state["entity_dropdown"] = state[ENTITY_DROPDOWN_AUTO] = suggested if (still_auto and suggested in options) else ""
                picked = st.selectbox("Select entity", options=options, help="Auto-detected entities from the databook", label_visibility="collapsed", key="entity_dropdown")
                if picked and picked != state.get("prev_entity_dropdown", ""):
                    state["entity_text_input"], state["prev_entity_dropdown"] = picked, picked
                if len(found) > 1 and still_auto:
                    st.caption(f"{len(found)} entities were found in the workbook. Check that the one below is the one this report is about.")
            else:
                st.caption("No entity names were detected from the workbook. Enter one manually below.")
    with pick_sheet:
        if not have_file:
            st.info("👈 Please upload a databook file first")
        else:
            sheets = list(info.get("financials_sheets") or [])
            if sheets:
                if state.get("selected_sheet") not in sheets:
                    state["selected_sheet"] = sheets[0]
                state["selected_sheet"] = st.selectbox("Select sheet", options=sheets, index=sheets.index(state["selected_sheet"]), help="Sheet containing both BS and IS",
                                                       label_visibility="collapsed", key="sheet_select")
            else:
                st.warning("No sheets found")
                state["selected_sheet"] = None
    type_entity, pick_language = st.columns(2)
    with type_entity:
        if have_file:
            typed = st.text_input("Entity name input", placeholder="Type or modify entity name...", help="Type a custom entity name or modify the selected one",
                                  label_visibility="collapsed", key="entity_text_input")
            state["entity_name"] = str(typed or "").strip()
    with pick_language:
        if have_file:
            if not state.get("language_user_set"):
                state["language"] = info.get("language") or "Eng"
            label_col, radio_col = st.columns([2, 3])
            label_col.markdown("<div style='padding-top: 8px'>🌐 Language</div>", unsafe_allow_html=True)
            with radio_col:
                picked = st.radio("🌐 Language", options=["Eng", "Chn"], format_func=lambda x: "Eng" if x == "Eng" else "中文",
                                  index=0 if state.get("language", "Eng") == "Eng" else 1, horizontal=True, label_visibility="collapsed")
            if picked != state.get("language"):
                state["language"], state["language_user_set"] = picked, True
    if have_file:
        with st.expander("📎 Advanced: roll-up file (if this databook has no Financials tab)"):
            st.caption("Upload the workbook that holds this entity's Financials, and choose its sheet.")
            rollup = st.file_uploader("Roll-up workbook", key="rollup_uploader", label_visibility="collapsed")
            if rollup is not None:
                state["rollup_temp_path"] = product.keep_upload(rollup.name, rollup.getvalue())
                try:
                    sheets = product.open_workbook(state["rollup_temp_path"]).get("financials_sheets") or []
                except Exception:                                            # noqa: BLE001
                    sheets = []
                if sheets:
                    state["rollup_sheet"] = st.selectbox("Roll-up sheet", options=sheets, key="rollup_sheet_select")
                    st.caption(f"✅ Will use {state['rollup_sheet']!r} from {rollup.name!r} as the Financials.")
                else:
                    st.warning("No sheets found in the roll-up file")
            else:
                state["rollup_temp_path"], state["rollup_sheet"] = None, None
        with st.expander("✍️ Instructions for this report (optional)"):
            st.text_area("Instructions", key="instructions", height=90, label_visibility="collapsed",
                         placeholder="What you want from this report, in your own words. The agent reads it as yours: a focus, something to check, a length, a view on an account…")
    if st.button("🚀 Process Data", type="primary", key="process_data_main", **_wide(st.button)):
        has_financials = bool(state.get("selected_sheet")) or (bool(state.get("rollup_temp_path")) and bool(state.get("rollup_sheet")))
        if not have_file:
            st.error("⚠️ Please upload a file first")
        elif not state.get("entity_name"):
            st.warning("⚠️ Please enter an entity name")
        elif not has_financials:
            st.warning("⚠️ Please select a financial statement sheet (from this databook, or from an uploaded roll-up file under 'Advanced' above)")
        else:
            _process()
    elif have_file:
        paid = state.get("model_choice_key") != product.OFFLINE_DEMO
        st.info("Process Data reads the workbook, then the agent writes the whole report with the model chosen on the left"
                + (" (a paid run, several minutes)." if paid else " (the offline scripted analyst: no model is called).") + " The review opens when it is done.")
    else:
        st.info("👈 Upload a databook, set entity name and sheet, then click 'Process Data' to begin")


def _process() -> None:
    state = st.session_state
    started = time.time()
    with st.spinner("Processing..."):
        try:
            session = product.start_report(
                state["temp_path"], entity=state.get("entity_name") or "", sheet=None if state.get("rollup_temp_path") else state.get("selected_sheet"),
                financials_from=state.get("rollup_temp_path"), financials_sheet=state.get("rollup_sheet"), language=state.get("language") or "Eng",
                include_bridges=bool(state.get(NAV_QOE_KEY, True)), instructions=state.get("instructions") or "")
        except Exception as exc:                                             # noqa: BLE001
            product.note_error("reading the workbook", f"{type(exc).__name__}: {exc}", trace=traceback.format_exc())
            st.error(f"❌ Error processing data: {type(exc).__name__}: {exc}")
            return
    state["report"], state["deck"] = session, None
    state["read_seconds"] = time.time() - started
    runner.start(session, state["model_choice_key"])
    st.rerun()


# -- while the agent works ------------------------------------------------------------------------------------------------------------

def _progress(session: Any, run: Any) -> None:
    sections = session.report.sections
    done = sum(1 for s in sections.values() if s.dealt_with())
    what = "Rewriting " + ", ".join(run.sections) if run.sections else "The agent is writing the report"
    st.markdown(f"**{what}** · {session.model or run.model} · {int(time.time() - run.started)}s")
    st.progress(min(1.0, done / max(1, len(sections))), text=f"{done} of {len(sections)} sections dealt with · {len(session.trace)} tool calls")
    lines = product.trajectory(session, 10)
    if lines:
        st.code("\n".join(lines), language="text")
    if st.button("⏹ Stop", key="stop_run", help="The agent stops after the tool call it is in; what it has written is kept and can be exported or continued."):
        runner.stop(session)
        st.caption("Stopping…")
    time.sleep(1.0)
    st.rerun()


def _collect(session: Any, run: Any) -> None:
    """A run that has ended becomes the page's state, once: its error is shown, and the deck is made (no model call)."""
    state = st.session_state
    run.collected = True
    if run.error:
        state["run_error"] = run.error
    else:
        state.pop("run_error", None)
    _make_deck(session)


def _make_deck(session: Any) -> None:
    state = st.session_state
    try:
        exported = product.export_report(session)
        with open(exported["deck"], "rb") as handle:
            state["deck"] = {"data": handle.read(), "name": os.path.basename(exported["deck"]), "status": exported["status"], "delivery": exported["delivery"],
                             "revision": session.report.revision, "path": exported["deck"]}
    except Exception as exc:                                                 # noqa: BLE001
        product.note_error("making the deck", f"{type(exc).__name__}: {exc}", session=session, trace=traceback.format_exc())
        state["deck"] = {"error": f"{type(exc).__name__}: {exc}"}


# -- the review -----------------------------------------------------------------------------------------------------------------------

def _bar(session: Any) -> None:
    state = st.session_state
    if state.get("ws_step") not in STEPS:
        state["ws_step"] = "3"
    steps = [k for k in STEPS if k != "5" or any(s.kind == BRIDGE for s in session.report.sections.values())]
    if state["ws_step"] not in steps:
        state["ws_step"] = "3"
    steps_bar, make_slot, download_slot = st.columns([6, 1.3, 1.3])
    with steps_bar:
        st.radio("Step", steps, horizontal=True, key="ws_step", label_visibility="collapsed", format_func=lambda k: STEPS[k])
    deck = state.get("deck") or {}
    stale = bool(deck.get("data")) and deck.get("revision") != session.report.revision
    with make_slot:
        if st.button("📄 Make the deck" if not deck.get("data") or stale else "📄 Make again", key="make_deck", **_wide(st.button),
                     help="Checks every paragraph against the workbook, draws the deck on the template and measures it. No model is called."):
            with st.spinner("Making the deck…"):
                _make_deck(session)
            st.rerun()
    with download_slot:
        if deck.get("data"):
            st.download_button("Download", data=deck["data"], file_name=deck["name"], mime=_PPTX, key="ws_bar_download", **_wide(st.download_button))
        else:
            st.button("Download", key="ws_bar_download_off", disabled=True, **_wide(st.button))
    if deck.get("error"):
        st.error(f"The deck could not be made: {deck['error']}")
    elif deck.get("data"):
        status = deck.get("status")
        line = {"ready": "✓ The deck is ready.", "review_required": "🟠 The deck is for review: a person has to read the points listed under Review.",
                "blocked": "🔴 The deck is a blocked draft: something in it does not hold. See Review."}.get(status, str(status))
        st.caption(line + (" The report changed since this deck was made." if stale else "") + f"  ·  {deck['name']}")


def _about(finding: Dict[str, Any], key: str) -> bool:
    """Whether a finding is about this section: its own, or one of the several a page problem names (a slot that overflows holds more than one)."""
    return finding.get("section") == key or key in (finding.get("sections") or [])


def _worst(findings: List[Dict[str, Any]], key: str) -> str:
    severities = {f["severity"] for f in findings if _about(f, key)}
    return next((_MARK[s] for s in ("blocked", "review") if s in severities), "")


def _choose(session: Any, findings: List[Dict[str, Any]], kinds: tuple, prefix: str) -> Optional[str]:
    """BS or IS, then the section: two rows of radio buttons, as the first product's page has them, each carrying the worst mark of what is under it."""
    state = st.session_state
    groups: Dict[str, List[str]] = {}
    for key, section in session.report.sections.items():
        if section.kind in kinds:
            groups.setdefault(section.statement, []).append(key)
    if not groups:
        return None
    names = list(groups)
    if state.get(f"{prefix}_stmt") not in names:
        state[f"{prefix}_stmt"] = names[0]
    if len(names) > 1:
        st.radio("Statement", names, horizontal=True, key=f"{prefix}_stmt", label_visibility="collapsed",
                 format_func=lambda g: (next((m for m in ("🔴", "🟠") if any(_worst(findings, k) == m for k in groups[g])), "") + " " + g).strip())
    items = groups[state[f"{prefix}_stmt"]]
    row = f"{prefix}_acct_{state[f'{prefix}_stmt']}"
    if state.get(row) not in items:
        state[row] = items[0]
    st.radio("Account", items, horizontal=True, key=row, label_visibility="collapsed",
             format_func=lambda a: (_worst(findings, a) + " " + ("Summary" if a.startswith("summary:") else a)).strip())
    return state[row]


def _paragraph_html(paragraph: Any) -> str:
    text = html.escape(paragraph.rendered)
    for mark in sorted(paragraph.marks, key=lambda m: -len(str(m.get("clause") or ""))):
        css = _CLASS.get(mark.get("colour"))
        clause = html.escape(str(mark.get("clause") or ""))
        if not css or mark.get("accepted") or not clause or clause not in text or "<span" in text:
            continue
        text = text.replace(clause, f'<span class="{css}" title="{html.escape(str(mark.get("message") or ""), quote=True)}">{clause}</span>', 1)
    label = {BAND: "<b>Band</b> · ", ITEM: f"<b>{html.escape(paragraph.item)}</b> · "}.get(paragraph.role, "")
    return f'<p class="{"fdd-person" if paragraph.by == "person" else ""}">{label}{text}</p>'


def _account_table(session: Any, key: str) -> None:
    from .views import build_account_display_dataframe
    frame = (session.source.dfs or {}).get(key)
    if frame is None:
        return
    try:
        shown = build_account_display_dataframe(frame, split_rhs=True, with_breakdown=True)
    except Exception:                                                        # noqa: BLE001 -- a table that cannot be arranged for display is shown as it was read
        shown = frame
    st.caption(f"Excel · {frame.attrs.get('source_sheet_name') or key} · as Python read it")
    st.dataframe(_plain(shown), height=420, **_wide(st.dataframe))


def _bridge_table(session: Any, section: Any) -> None:
    from ..pptx.bridge_slides import display_rows, format_value
    bridge = (getattr(session.source, "bridges", None) or {}).get(section.statement)
    if bridge is None:
        return
    rows = [{"": row.label, "Note": row.note or "", **{bridge.periods.get(col, col): format_value(row, col) for col in bridge.value_cols}} for row in display_rows(bridge)]
    st.caption(f"Excel · {bridge.sheet} · the table the page draws ({bridge.unit or 'unit as the sheet states'})")
    st.dataframe(_plain(pd.DataFrame(rows)), height=420, **_wide(st.dataframe))


def _section_panel(session: Any, key: str, findings: List[Dict[str, Any]]) -> None:
    state = st.session_state
    section = session.report.sections[key]
    left, right = st.columns([1, 1])
    with left:
        if section.kind == ACCOUNT:
            _account_table(session, key)
        elif section.kind == BRIDGE:
            _bridge_table(session, section)
        else:
            st.caption("The band under the title of the statement's first page. It is written from the accounts of the statement.")
    with right:
        st.caption("Agent · " + ("Summary band" if section.kind == SUMMARY else key))
        if section.paragraphs:
            st.markdown('<div class="fdd-final-commentary">' + "".join(_paragraph_html(p) for p in section.paragraphs) + "</div>", unsafe_allow_html=True)
        elif section.skipped:
            st.info(f"Left without commentary by the agent: {section.skipped}")
        else:
            st.info("Nothing is written for this section.")
        if section.kind == ACCOUNT and section.table != "auto":
            st.caption(f"Breakdown table: the agent chose to {section.table} it.")
        for item in section.open_items:
            st.warning(f"Open item: {item}")
        mine = [f for f in findings if _about(f, key) and f["code"] not in ("OPEN_ITEM",)]
        if mine:
            with st.expander(f"{_worst(findings, key)} {len(mine)} point(s) on this section".strip(), expanded=any(f["severity"] == "blocked" for f in mine)):
                for f in mine:
                    st.markdown(f"- **{f['severity']}** · `{f['code']}` · {f['message']}")
                for p in section.paragraphs:
                    for m in p.marks:
                        if m.get("severity") == "review" and not m.get("accepted"):
                            if st.button(f"Accept {m['code']} on {p.id}", key=f"accept_{key}_{p.id}_{m['code']}",
                                         help="You read the marked sentence and accept it as it stands. It holds until the paragraph is written again."):
                                product.accept_mark(session, key, p.id, m["code"], by="reviewer")
                                st.rerun()
        with st.expander("✍️ Remarks, rewrite, or your own text", expanded=bool(section.remarks)):
            for remark in section.remarks:
                st.markdown(f"- {'🚩 ' if remark.get('flag') else ''}{html.escape(str(remark.get('text') or ''))}  \n  <small>{remark.get('at') or ''}</small>", unsafe_allow_html=True)
            note = st.text_area(f"User remarks for {key}", key=f"remark_{key}", height=80, placeholder="Add a remark for the agent or the reviewer: a reason you know, what to look at, what to change…")
            flag = st.checkbox("Flag this section for review in the delivery", key=f"flag_{key}")
            keep, rewrite, typed = st.columns(3)
            if keep.button("Save remark", key=f"keep_{key}", **_wide(st.button)):
                if str(note or "").strip():
                    product.add_remark(session, key, note, flag=flag, by="reviewer")
                    st.rerun()
                else:
                    st.warning("The remark is empty.")
            if rewrite.button("Rewrite with the agent", key=f"rewrite_{key}", **_wide(st.button),
                              help="The agent rewrites this section (and the summary of its statement) with your remarks in front of it. Everything else stays as it is."):
                if str(note or "").strip():
                    product.add_remark(session, key, note, flag=flag, by="reviewer")
                state["deck"] = None
                runner.start(session, state["model_choice_key"], sections=[key])
                st.rerun()
            if typed.button("Use my text instead", key=f"typed_{key}", **_wide(st.button),
                            help="What is in the box above replaces the section's commentary and is kept as typed. Python marks the figures in it that the evidence does not hold."):
                if str(note or "").strip():
                    product.type_paragraph(session, key, note, by="reviewer")
                    state["deck"] = None
                    st.rerun()
                else:
                    st.warning("Type the text in the box first.")


def _financials(session: Any) -> None:
    source = session.source
    results = source.bs_is_results or {}
    recon = source.reconciliation or (None, None)
    tabs = st.tabs(["Balance Sheet", "Income Statement"])
    for tab, frame_key, index in ((tabs[0], "balance_sheet", 0), (tabs[1], "income_statement", 1)):
        with tab:
            frame = results.get(frame_key)
            if frame is None or getattr(frame, "empty", True):
                st.info("Nothing was read for this statement.")
            else:
                st.caption(f"Financials · {source.financials_sheet or ''} · as Python read it; the report follows these figures")
                st.dataframe(_plain(frame), **_wide(st.dataframe))
            table = recon[index] if len(recon) > index else None
            if table is not None and not getattr(table, "empty", True):
                st.markdown("**Reconciliation** (each account's tab against its Financials line)")
                st.dataframe(_plain(table), **_wide(st.dataframe))
    selection = getattr(source, "selection", None)
    unmatched = list(getattr(selection, "unmatched_financials", None) or [])
    if unmatched:
        st.caption("Financials lines with a balance and no tab of their own: " + ", ".join(str(u.get("financials_account") if isinstance(u, dict) else u) for u in unmatched))


def _supporting(session: Any) -> None:
    from ..tools.workbook import book_map
    current = _choose(session, [], (ACCOUNT,), "sup")
    if current:
        _account_table(session, current)
        contract = (session.source.contracts or {}).get(current)
        notes = [str(n.get("text") or "") for n in (getattr(contract, "notes", None) or [])][:30]
        if notes:
            with st.expander(f"{len(notes)} note(s) and remark(s) Python read with this account"):
                for text in notes:
                    st.markdown(f"- {html.escape(text)}")
    with st.expander("Every sheet of the workbook, and what Python reads it as"):
        st.dataframe(_plain(pd.DataFrame(book_map(session, {})["sheets"])), **_wide(st.dataframe))


def _review(session: Any, check: Dict[str, Any]) -> None:
    state = st.session_state
    deck = state.get("deck") or {}
    findings = (deck.get("delivery") or {}).get("findings") if deck.get("data") and deck.get("revision") == session.report.revision else None
    if findings is None:
        findings = [{"severity": f["severity"], "code": f["code"], "account": f.get("section") or "", "message": f["message"]} for f in check["findings"]]
        st.caption("The report's own check (make the deck for the full delivery decision, which adds the layout and the reading of the workbook).")
    else:
        status = deck.get("status")
        (st.success if status == "ready" else st.warning if status == "review_required" else st.error)(f"Delivery: {status}")
    if findings:
        st.dataframe(pd.DataFrame([{"severity": f.get("severity"), "code": f.get("code"), "section": f.get("account") or "", "what": f.get("message")} for f in findings]),
                     hide_index=True, **_wide(st.dataframe))
    else:
        st.success("Nothing to review.")
    outcome = session.outcome or {}
    last = session.runs[-1] if session.runs else {}
    budget = session.budget or {}
    st.markdown("**The run**")
    st.caption(f"{session.model or 'no model yet'} · {last.get('protocol') or '-'} tool calls · ended: {outcome.get('status') or 'not run'} ({outcome.get('why') or ''}) · "
               f"{budget.get('calls', 0)} model calls · {budget.get('prompt_tokens', 0) + budget.get('completion_tokens', 0):,} tokens · {len(session.trace)} tool calls")
    submitted = (session.report.submitted or {}).get("note")
    if submitted:
        st.info(f"The agent's own note at hand-over: {submitted}")
    go_on, again, _ = st.columns([1.4, 1.4, 4])
    if outcome.get("status") not in ("submitted", None, "") and go_on.button("Continue the run", key="continue_run", **_wide(st.button),
                                                                             help="The agent goes on from where the run stopped, with a new budget."):
        state["deck"] = None
        runner.start(session, state["model_choice_key"])
        st.rerun()
    if again.button("Reprocess Data", key="reprocess_data_main", **_wide(st.button), help="Start over: back to the entity and sheet, then a new report."):
        state.pop("report", None)
        state["deck"] = None
        st.rerun()
    with st.expander(f"What the agent did: {len(session.trace)} tool calls", expanded=False):
        if session.trace:
            st.dataframe(pd.DataFrame([{"#": r["n"], "turn": r["turn"], "tool": r["tool"], "about": str((r.get("args") or {}).get("section") or (r.get("args") or {}).get("account")
                                        or (r.get("args") or {}).get("sheet") or (r.get("args") or {}).get("query") or ""), "result": "ok" if r["ok"] else f"refused: {r.get('code')}",
                                        "ms": r.get("ms")} for r in session.trace]), hide_index=True, height=360, **_wide(st.dataframe))
        st.caption(f"Every turn and every tool result in full: {session.folder / 'events.jsonl'}")


def _workspace(session: Any) -> None:
    state = st.session_state
    run = runner.current(session)
    if run is not None and run.running:
        _progress(session, run)
        return
    if run is not None and not run.collected:
        with st.spinner("Making the deck…"):
            _collect(session, run)
        st.rerun()
    if state.get("run_error"):
        st.error(f"The run stopped: {state['run_error']}")
    outcome = session.outcome or {}
    if outcome.get("status") not in (None, "", "submitted"):
        st.warning(f"The agent did not hand the report over ({outcome.get('status')}: {outcome.get('why')}). What it wrote is below; Review has Continue the run.")
    check = K.check_report(session)
    findings = check["findings"]
    _bar(session)
    step = state["ws_step"]
    if step == "1":
        _financials(session)
    elif step == "2":
        _supporting(session)
    elif step == "3":
        current = _choose(session, findings, (SUMMARY, ACCOUNT), "ws")
        if current is None:
            st.info("The agent found no account to work on in this workbook.")
        else:
            _section_panel(session, current, findings)
    elif step == "5":
        current = _choose(session, findings, (BRIDGE,), "br")
        if current:
            _section_panel(session, current, findings)
        for note in session.bridge_notes:
            st.caption(note.get("message") or "")
    else:
        _review(session, check)


def main() -> None:
    st.set_page_config(page_title="Financial Data Processing", page_icon="📊", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    try:
        from ..console_guard import keep_console_running
        keep_console_running()
    except Exception:                                                        # noqa: BLE001
        pass
    try:
        _sidebar()
        session = st.session_state.get("report")
        if session is None:
            _controls()
        else:
            st.caption(f"{os.path.basename(str(session.source.workbook_path))} · {getattr(session.source, 'entity_name', '') or ''} · "
                       f"{'中文' if session.evidence.chinese else 'Eng'} · report {session.id}")
            _workspace(session)
    except Exception as exc:                                                 # noqa: BLE001 -- written down, then shown by Streamlit as before
        product.note_error("the page", f"{type(exc).__name__}: {exc}", session=st.session_state.get("report"), trace=traceback.format_exc())
        raise
