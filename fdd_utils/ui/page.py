"""The page of FDD Agent 2.0.

A new report is one form: the databook, the entity, the Financials sheet, the language, then Process Data. The work is then done behind the page
(ui/runner.py) and shown as it goes on: how far it is, and the record of every step, scrolled back through at will, each marked as the LLM's or
the code's (ui/record.py). When it is over the steps are those the team knows: Financials, Supporting, Comments, NAV & QoE, Review, and the run's
record. There is one column: the owner found the left one, which listed the sections, of no use (2026-12-22, the third run).

The page shows the report it is working on and no other. It lists no saved reports (the owner, 2026-12-22: nobody may come upon another
person's report); its address carries a key of its own, so that a refresh finds the report again.

Everything goes through fdd_utils.product; the page itself calls no model and holds no figure. How it looks is in ui/look.py."""
from __future__ import annotations

import html
import inspect
import os
import re
import time
import traceback
from collections import Counter
from typing import Any, Dict, List

import pandas as pd
import streamlit as st

from .. import product
from ..report import checks as K
from ..report.state import ACCOUNT, BAND, BRIDGE, ITEM, SUMMARY
from ..runtime import loop as L
from . import look, runner, settings
from .record import ENDINGS, Record

STEPS = {"1": "Financials", "2": "Supporting", "3": "Comments", "5": "NAV & QoE", "6": "Review", "7": "Run log"}
#: which sections a step shows, for the steps that show one at a time
KINDS = {"2": (ACCOUNT,), "3": (SUMMARY, ACCOUNT), "5": (BRIDGE,)}
NAV_QOE_KEY = "include_nav_qoe"
BRIDGE_NAMES = {"QoE": "Quality of earnings", "NAV": "Net assets"}
#: what the page itself last put in the entity box and in the list of sheets: a value that still equals it was not chosen by a person
ENTITY_AUTO, SHEET_AUTO = "_entity_auto", "_sheet_auto"
#: the answer that none of the names the tables are titled with is the report's company
NONE_OF_THEM = ""
_CLASS = {K.RED: "red", K.ORANGE: "orange", K.BLUE: "blue"}
_KEY = {"red": "does not hold against the evidence", "orange": "for a person to read", "blue": "the LLM's own reading of the figures"}
_STATUS = {"ready": ("Ready", "good"), "review_required": ("For review", "warn"), "blocked": ("Blocked draft", "bad")}
_PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"


def _html(text: str) -> None:
    st.markdown(text, unsafe_allow_html=True)


def _wide(widget: Any) -> Dict[str, Any]:
    """Full width, in the spelling this Streamlit takes (`width="stretch"` replaced `use_container_width=True`; a machine may have either)."""
    try:
        return {"width": "stretch"} if "width" in inspect.signature(widget).parameters else {"use_container_width": True}
    except (TypeError, ValueError):
        return {}


def _no_select_all(widget: Any) -> Dict[str, Any]:
    """A newer Streamlit heads a list of choices with "Select all": one click, and every company's tables are this report's."""
    return {"select_all": False} if "select_all" in inspect.signature(widget).parameters else {}


# -- one report, and the page's address ---------------------------------------------------------------------------------------------------

def _names(session: Any) -> Dict[str, str]:
    """What each section is called on the page: an account by the name the deck prints."""
    from ..report.render import deck_names
    printed = deck_names(session)
    return {key: "Summary" if s.kind == SUMMARY else BRIDGE_NAMES.get(s.statement, s.title) if s.kind == BRIDGE else (printed.get(key) or {}).get("heading") or key
            for key, s in session.report.sections.items()}


def _full_names(session: Any) -> Dict[str, str]:
    """The same for a place where the statement is not said beside it."""
    return {**_names(session), **{k: s.title for k, s in session.report.sections.items() if s.kind == SUMMARY}}


def _record(session: Any) -> Record:
    """The record of a session's steps, read on from where the page had got to."""
    state = st.session_state
    kept = state.get("_record")
    if session is None:
        return Record("")
    if not kept or kept[0] != session.id:
        kept = state["_record"] = (session.id, Record(session.folder, _full_names(session)))
    return kept[1].follow()


def _restore() -> None:
    """A page that was refreshed, or opened from its address: the run or the report its key belongs to."""
    state = st.session_state
    key = str(st.query_params.get("report") or "")
    if not key or state.get("run") is not None or state.get("report") is not None:
        return
    run = runner.find(key)
    if run is not None:
        state["run"], state["model_choice_key"] = run, run.model
        return
    try:
        with st.spinner("Opening the report…"):
            state["report"] = product.report_of_page(key)
    except product.ProductError as exc:
        state["setup_error"] = str(exc)
    if state.get("report") is None:
        st.query_params.clear()
    else:
        state["deck"] = runner.last_deck(state["report"])


def _take(run: Any) -> None:
    """A run that has ended becomes what the page shows."""
    state = st.session_state
    state["taken"] = run
    if run.session is None:                                                  # the workbook could not be read: back to the form, with why
        state["setup_error"], state["run"] = f"The workbook could not be read: {run.error}", None
        st.query_params.clear()
        return
    state["report"], state["deck"], state["run_error"] = run.session, run.deck, run.error


def _kept(change: Any, *args: Any, **how: Any) -> bool:
    """A person's change of the report, made. False when it cannot be now, and the page says why when it is next drawn: an exception in what a button does would stand
    on the page as a traceback."""
    try:
        change(*args, **how)
        return True
    except product.ProductError as exc:
        st.session_state["not_kept"] = str(exc)
        return False


def _elsewhere(session: Any) -> Any:
    """What became of a report in another window or program: the run on it this server has, which the page then follows, or None, with what was saved taken over."""
    state = st.session_state
    going = runner.find(product.page_key(session))
    if going is not None and going.running:
        return going
    if product.catch_up(session):
        state["deck"] = runner.last_deck(session)
    return None


def _start(**what: Any) -> None:
    state = st.session_state
    state["run"], state["deck"] = runner.start(model=state["model_choice_key"], label=state.get("model_label") or "", **what), None
    st.query_params["report"] = state["run"].key


def _new_report() -> None:
    state = st.session_state
    for key in ("report", "run", "taken", "deck", "run_error", "setup_error", "ws_step", "ws_section", "_record"):
        state.pop(key, None)
    st.query_params.clear()


def _new_workbook(path: str, name: str) -> None:
    state = st.session_state
    state["temp_path"], state["uploaded_filename"] = path, name
    for key in ("workbook_info", "entity_name", "entity_text_input", "own_names", "sheet_select", "selected_sheet", "language_user_set", "setup_error", ENTITY_AUTO, SHEET_AUTO):
        state.pop(key, None)


# -- the LLM -------------------------------------------------------------------------------------------------------------------------

def _model(bare: bool = False) -> None:
    state = st.session_state
    try:
        choices, default = product.page_model_choices(), product.default_model()
    except product.ProductError as exc:
        st.error(str(exc))
        choices, default = [{"key": product.OFFLINE_DEMO, "label": product.OFFLINE_DEMO_LABEL, "ready": True}], product.OFFLINE_DEMO
    by_key = {c["key"]: c for c in choices}
    if state.get("model_choice_key") not in by_key:
        state["model_choice_key"] = default
    keys = list(by_key)
    chosen = st.selectbox("LLM", options=keys, index=keys.index(state["model_choice_key"]), label_visibility="collapsed" if bare else "visible",
                          format_func=lambda k: by_key[k]["label"] + ("" if by_key[k]["ready"] else " (not configured)"))
    state["model_choice_key"], state["model_label"] = chosen, by_key[chosen]["label"]
    if bare:
        return
    if not by_key[chosen]["ready"]:
        st.caption("Not configured: set its api_key in config.yml. A run on it stops at once; it is never sent to another model.")
    elif chosen == product.OFFLINE_DEMO:
        st.caption("A scripted analyst. No model is called, and the deck says so.")


# -- a new report ---------------------------------------------------------------------------------------------------------------------

def _setup() -> None:
    state = st.session_state
    with st.container(key="fa_setup"):
        _html('<div class="fa-h1">New report</div><div class="fa-lead">Upload a databook. Code reads it and ties every account to the Financials, the LLM looks into it and '
              'writes the commentary, and code checks each figure and makes the deck.</div>')
        if state.get("setup_error"):
            st.error(state["setup_error"])
        path = _databook()
        info = _look_into(path)
        names: Dict[str, Any] = {}
        if path:
            entity = st.container()
            sheet, model = st.columns(2)
            with model:
                _model()
            language, pages = st.columns(2, vertical_alignment="bottom")
            with language:
                _language(info)
            pages.checkbox("inc NAV&QoE", value=True, key=NAV_QOE_KEY,
                           help="Also add the quality-of-earnings (QoE) and net-asset (NAV) tables of the databook as two pages at the end of the deck, when the workbook has them.")
            with st.expander("Financials in another workbook"):
                _rollup()
            with entity:                                                     # drawn above, asked after: whose the tables are can stand on the other workbook's Financials
                names = _entity(info)
            with sheet:
                _sheet(info, names)
            st.text_area("Instructions (optional)", key="instructions", height=90,
                         placeholder="What you want from this report, in your own words: a focus, something to check, a length, a view on an account…")
        if st.button("Process Data", type="primary", key="process_data_main", **_wide(st.button)):
            has_financials = bool(state.get("selected_sheet")) or (bool(state.get("rollup_temp_path")) and bool(state.get("rollup_sheet")))
            if not path:
                st.error("Please upload a databook first.")
            elif names.get("ask") and not state.get("own_names"):
                st.warning("Please say which of the names found are this report's company.")
            elif not state.get("entity_name"):
                st.warning("Please enter the entity's name.")
            elif not has_financials:
                st.warning("Please choose the Financials sheet, from this databook or from another workbook above.")
            else:
                state.pop("setup_error", None)
                rollup = state.get("rollup_temp_path")
                _start(read=dict(workbook=path, entity=state["entity_name"], sheet=None if rollup else state.get("selected_sheet"), financials_from=rollup,
                                 financials_sheet=state.get("rollup_sheet"), language=state.get("language") or "Eng", include_bridges=bool(state.get(NAV_QOE_KEY, True)),
                                 instructions=state.get("instructions") or "", own=[n for n in state["own_names"] if n != NONE_OF_THEM] if names.get("ask") else None))
                st.rerun()
        if path:
            st.caption("The offline scripted analyst writes it: no model is called." if state.get("model_choice_key") == product.OFFLINE_DEMO
                       else f"A paid run on {state.get('model_label')}, several minutes. You can watch it, and stop it, as it goes on.")


def _databook() -> str:
    """The path of the workbook the report is to be written from, '' while there is none."""
    state = st.session_state
    uploaded = st.file_uploader("Databook (.xlsx)", accept_multiple_files=False, key="file_uploader")
    if uploaded is not None:
        name = str(uploaded.name)
        if name.lower().endswith(".txt") and uploaded.size < 200 and _owner(uploaded.getvalue().decode("utf-8-sig", "ignore")):
            return ""
        if not name.lower().endswith((".xlsx", ".xlsm")):
            st.error("Please upload an Excel workbook (.xlsx or .xlsm).")
        else:
            path = product.keep_upload(name, uploaded.getvalue())
            if state.get("temp_path") != path:
                _new_workbook(path, name)
    path = str(state.get("temp_path") or "")
    if not (path and os.path.exists(path)):
        return ""
    if uploaded is None:
        st.caption(f"Using {state.get('uploaded_filename') or product.file_name(path)}. Upload a file to use another.")
    return path


def _owner(code: str) -> bool:
    """The usage and the logs of this server, for whoever uploads today's code as a .txt. Anyone else is told what a wrong file is told."""
    state = st.session_state
    if (state.get("owner") or {}).get("code") != code:
        state["owner"] = {"code": code, "files": product.owners_files(code)}
    files = state["owner"]["files"]
    if files:
        today = time.strftime("%Y%m%d")
        usage, logs = st.columns(2)
        usage.download_button("Usage (.xlsx)", data=files["usage"], file_name=f"fdd-usage-{today}.xlsx", key="owner_usage", **_wide(st.download_button))
        logs.download_button("Logs (.zip)", data=files["logs"], file_name=f"fdd-logs-{today}.zip", key="owner_logs", **_wide(st.download_button))
        st.caption("The logs hold client figures.")
    return bool(files)


def _look_into(path: str) -> Dict[str, Any]:
    """What the workbook offers before a report is started: names, Financials sheets, language. Read once per file."""
    state = st.session_state
    if not path:
        return {}
    if (state.get("workbook_info") or {}).get("workbook") != path:
        with st.spinner("Reading the workbook's sheets…"):
            try:
                state["workbook_info"] = product.open_workbook(path)
            except Exception as exc:                                         # noqa: BLE001
                state["workbook_info"] = {"workbook": path, "entities": [], "financials_sheets": [], "language": "Eng", "error": f"{type(exc).__name__}: {exc}"}
    info = state["workbook_info"]
    unreadable = info["unreadable"] = info.get("error") or ("" if info.get("financials_sheets") else info.get("entities_error"))
    if unreadable:
        product.note_error("reading the workbook's sheets", str(unreadable))
        st.error(f"This file could not be read as a workbook ({str(unreadable)[:200]}). Upload the databook as an .xlsx file.")
    if not state.get("language_user_set"):
        state["language"] = info.get("language") or "Eng"
    return info


def _entity(info: Dict[str, Any]) -> Dict[str, Any]:
    """Whose report it is: a box that fills itself in until a person writes something else, and, where the workbook leaves open whose its tables are, the
    question which of its names are this report's. Returns what product.names_in says of the workbook.

    2026-12-22, the owner on the first run: the entity was no longer found by itself. The name read off the file was not offered, so a workbook that names no
    entity left the box empty; the language was not known yet, so the half of a two-language name was never chosen; the box was filled once and never
    again. The review of e862eaa, the same day: with several names the first of the alphabet was filled in, and passed on as if a person had chosen it.
    What the page puts in the box by itself settles nothing now: a question that is open stays open until a person answers it."""
    from ..workbook.titles import name_in_filename, name_meant
    from .views import build_entity_selector_model
    state = st.session_state
    stored = str(state.get("entity_text_input") or "")
    still_auto = not stored or stored == state.get(ENTITY_AUTO, "")
    other = state.get("rollup_temp_path")
    chosen_sheet = state.get("sheet_select") if state.get("sheet_select") != state.get(SHEET_AUTO) else None
    own = [n for n in state.get("own_names") or [] if n != NONE_OF_THEM]
    names = {"names": [], "ask": False, "company": "", "suggested": "", "beside": [], "financials": ""}
    if not info["unreadable"]:
        try:
            names = product.names_in(str(info["workbook"]), "" if still_auto else stored, own, sheet=chosen_sheet, financials_from=other, financials_sheet=state.get("rollup_sheet") if other else None)
        except Exception as exc:                                             # noqa: BLE001 -- the reading of the workbook says why, when it is started
            product.note_error("reading the names in the workbook", f"{type(exc).__name__}: {exc}", trace=traceback.format_exc())
    if still_auto:
        # a name on one tab only is as often a bank's or a phase's: its table can be the report's, and the report is not on it
        companies = [c["name"] for c in names["names"] if c["shown"] and len(c["tabs"]) > 1]
        said = own if state.get("own_names") else [names["suggested"]]
        name = names["company"] or next((n for n in [names["suggested"], *companies] if n in said and n in companies), "") or name_in_filename(state.get("uploaded_filename") or "")
        name = build_entity_selector_model([name] if name else [], "", state.get("language"))["text_value"] or name
        state["entity_text_input"], state[ENTITY_AUTO] = name, name
    state["entity_name"] = str(st.text_input("Entity", placeholder="The company this report is about", key="entity_text_input") or "").strip()
    if names["ask"]:
        _whose(names)
    elif names["company"] and state["entity_name"] and not still_auto and not name_meant(state["entity_name"], [names["company"]]):
        st.caption(f"The tables of the workbook are titled for {names['company']}. They are read as this report's, and the deck carries the name in the box.")
    return names


def _whose(names: Dict[str, Any]) -> None:
    state, found = st.session_state, {c["name"]: c for c in names["names"]}
    if state.get("own_names"):                                               # another Financials was chosen since: a name can be gone
        state["own_names"] = [n for n in state["own_names"] if n in found or n == NONE_OF_THEM]

    def said(name: str) -> str:
        if name == NONE_OF_THEM:
            return "None of these"
        c = found[name]
        return f"{name} ({', '.join(t or 'the Financials' for t in c['tabs']) if len(c['tabs']) < 3 else str(c['tables']) + ' tables'}{'' if c['shown'] else ', on hidden rows only'})"
    st.multiselect("Whose tables are this report's?", options=[*found, NONE_OF_THEM], format_func=said, key="own_names", placeholder="Choose the company this report is about",
                   help="Choose the company itself, and any heading that is no company but stands over its tables: a bank, a phase, an ageing.", **_no_select_all(st.multiselect))
    st.caption(("Tables of this workbook are titled with these names" if len(found) > 1 else "Some tables of this workbook are titled with this name")
               + ". The tables of a name you do not choose are not read." + (f" The Financials, or the number of its tables, point to {names['suggested']}." if names["suggested"] else "")
               + (f" {names['beside'][0]} stands over the company's own tables: choose it too when it is its group, or no company." if names["beside"] else ""))


def _sheet(info: Dict[str, Any], names: Dict[str, Any]) -> None:
    """The Financials sheet: the company's own while nobody has chosen another."""
    state = st.session_state
    sheets = list(info.get("financials_sheets") or [])
    if sheets:
        if state.get("sheet_select") not in sheets or state["sheet_select"] == state.get(SHEET_AUTO):
            state["sheet_select"] = state[SHEET_AUTO] = names.get("financials") if names.get("financials") in sheets else sheets[0]
        state["selected_sheet"] = st.selectbox("Financials sheet", options=sheets, key="sheet_select", help="The sheet that holds both the balance sheet and the income statement")
    else:
        st.warning("No sheets found")
        state["selected_sheet"] = None


def _language(info: Dict[str, Any]) -> None:
    state = st.session_state
    picked = st.radio("Report language", options=["Eng", "Chn"], format_func=lambda x: "English" if x == "Eng" else "中文", index=0 if state.get("language", "Eng") == "Eng" else 1,
                      horizontal=True)
    if picked != state.get("language"):
        state["language"], state["language_user_set"] = picked, True


def _rollup() -> None:
    state = st.session_state
    st.caption("For a databook with no Financials tab: upload the workbook that holds this entity's Financials, and choose its sheet.")
    rollup = st.file_uploader("Workbook with the Financials", key="rollup_uploader", label_visibility="collapsed")
    if rollup is None:
        state["rollup_temp_path"], state["rollup_sheet"] = None, None
        return
    state["rollup_temp_path"] = product.keep_upload(rollup.name, rollup.getvalue())
    try:
        sheets = product.open_workbook(state["rollup_temp_path"]).get("financials_sheets") or []
    except Exception:                                                        # noqa: BLE001
        sheets = []
    if sheets:
        state["rollup_sheet"] = st.selectbox("Its Financials sheet", options=sheets, key="rollup_sheet_select")
    else:
        st.warning("No sheets found in that workbook")


# -- while the work goes on -------------------------------------------------------------------------------------------------------------

def _facts(session: Any) -> List[str]:
    return [str(getattr(session.source, "entity_name", "") or ""), "中文" if session.evidence.chinese else "English"]


@st.fragment(run_every=1.0)
def _working(run: Any) -> None:
    """The run as it goes on. Drawn again every second, this part of the page only; the page itself comes to its end each time it is drawn."""
    if not run.running:
        st.rerun()
        return
    session, record = run.session, _record(run.session)
    title, stop = st.columns([7, 1])
    with title:
        if session is not None:
            _html(look.header(product.file_name(session.source.workbook_path), _facts(session) + [run.label]))
        else:
            _html(look.header(product.file_name(run.read["workbook"]), [run.read["entity"], run.label]))
    stop.button("Stop", key="stop_run", on_click=run.stop, disabled=run.stopping, **_wide(st.button),
                help="The run stops after the step it is in. What is written is kept: it can be exported, or gone on with.")
    _html(look.progress(run, record, time.time()))
    _steps(record, "fa_follow", look.now_line(run, record))


def _steps(record: Record, key: str, last: str = "") -> None:
    """The record in a box that scrolls. `fa_follow` stays at its newest line until a person scrolls back, and stays where they put it from then on.

    The style sheet does that (the box is laid out from its bottom up), not Streamlit: its own following (`autoscroll`, or a chat message in the
    box) takes a scroll that falls together with a new line for its own, and pulls the person who was reading back to the end. Seen on 1.68."""
    with st.container(height=520, key=key):
        with st.container(key=f"{key}_flow"):
            for piece in record.pieces() + ([last] if last else []):
                _html(piece)


# -- the review -----------------------------------------------------------------------------------------------------------------------

def _head(session: Any) -> None:
    state = st.session_state
    deck = state.get("deck") or {}
    stale = bool(deck.get("data")) and deck.get("revision") != session.report.revision
    title, model, new, make, download = st.columns([4.6, 2.1, 1.1, 1.25, 1.1])
    with title:
        _html(look.header(product.file_name(session.source.workbook_path), _facts(session), _STATUS.get(deck.get("status")) if deck.get("data") and not stale else None))
    with model:                                                              # what Continue and a rewrite go to
        _model(bare=True)
    new.button("New report", key="new_report", on_click=_new_report, **_wide(st.button))
    with make:
        if st.button("Make the deck" if not deck.get("data") or stale else "Make it again", key="make_deck", **_wide(st.button),
                     help="Checks every paragraph against the workbook, draws the deck on the template and measures it. No model is called."):
            with st.spinner("Making the deck…"):
                state["deck"] = runner.make_deck(session)
            st.rerun()
    with download:
        if deck.get("data"):
            st.download_button("Download", data=deck["data"], file_name=deck["name"], mime=_PPTX, key="ws_bar_download", type="primary", **_wide(st.download_button))
        else:
            st.button("Download", key="ws_bar_download_off", disabled=True, **_wide(st.button))
    if deck.get("error"):
        st.error(f"The deck could not be made: {deck['error']}")
    elif stale:
        st.caption("The report changed since this deck was made.")


def _ended(session: Any) -> None:
    """Why the run stopped short, how far it got, and the way on. Nothing when the report was handed over."""
    state = st.session_state
    outcome = session.outcome or {}
    status = str(outcome.get("status") or "")
    if status == L.SUBMITTED or not (status or state.get("run_error")):
        return
    done = sum(1 for s in session.report.sections.values() if s.dealt_with())
    why = state.get("run_error") or ("" if status == L.CANCELLED else outcome.get("why")) or ""
    say, go_on = st.columns([6, 1.25])
    say.warning(f"{ENDINGS.get(status, 'The run stopped.')} {done} of {len(session.report.sections)} sections are done." + (f"  \n{why}" if why else ""))
    go_on.button("Continue", key="continue_run", type="primary", on_click=_start, kwargs={"session": session}, **_wide(st.button),
                 help="The LLM goes on from where the run stopped, with a new budget. What is written stays.")


def _about(finding: Dict[str, Any], key: str) -> bool:
    """Whether a finding is about this section: its own, or one of the several a page problem names (a slot that overflows holds more than one)."""
    return finding.get("section") == key or key in (finding.get("sections") or [])


def _pick(session: Any, findings: List[Dict[str, Any]]) -> str:
    """The sections of the step in front, one of them chosen. A dot marks the ones a person has to look at: blocked, to review, nothing written yet."""
    state, names = st.session_state, _full_names(session)
    shown = _shown(session)
    if not shown:
        return ""
    keys = [k for k, s in session.report.sections.items() if s.kind in KINDS[state["ws_step"]]]

    def said(key: str) -> str:
        severities = {f["severity"] for f in findings if _about(f, key)}
        dot = ":red[●] " if "blocked" in severities else ":gray[○] " if not session.report.sections[key].dealt_with() else ":orange[●] " if "review" in severities else ""
        return dot + re.sub(r"([\\`*_\[\]$:~<>])", r"\\\1", names[key])

    def chosen() -> None:
        state["ws_section"] = state["ws_pick"]
    if len(keys) > 1:
        state["ws_pick"] = shown
        st.radio("Section", keys, horizontal=True, key="ws_pick", label_visibility="collapsed", format_func=said, on_change=chosen)
    return shown


def _shown(session: Any) -> str:
    """The section the step in front shows: the one chosen, when it is of the step's kind, else the first that is."""
    state = st.session_state
    kinds = KINDS.get(state.get("ws_step", "3"))
    if kinds is None:
        return ""
    keys = [k for k, s in session.report.sections.items() if s.kind in kinds]
    return state["ws_section"] if state.get("ws_section") in keys else next(iter(keys), "")


def _paragraph_html(paragraph: Any, bare: bool = False) -> str:
    text = html.escape(paragraph.rendered)
    for mark in sorted(paragraph.marks, key=lambda m: -len(str(m.get("clause") or ""))):
        css = _CLASS.get(mark.get("colour"))
        clause = html.escape(str(mark.get("clause") or ""))
        if not css or mark.get("accepted") or not clause or clause not in text or "<span" in text:
            continue
        text = text.replace(clause, f'<span class="fa-mark {css}" title="{html.escape(str(mark.get("message") or ""), quote=True)}">{clause}</span>', 1)
    if bare:
        return text
    label = {BAND: "<b>Band</b> · ", ITEM: f"<b>{html.escape(paragraph.item)}</b> · "}.get(paragraph.role, "")
    return f'<p class="{"fa-person" if paragraph.by == "person" else ""}">{label}{text}</p>'


def _items_html(session: Any, section: Any) -> str:
    """The items of a QoE or NAV page in the order the deck prints them, each with what the databook says beside it (code copies it) and what the LLM wrote of it.
    2026-12-23: only the LLM's paragraphs were here, so an item the databook explains by itself looked as if nobody had explained it."""
    from ..pptx.bridge_slides import item_schedule
    from ..report.render import is_its_remark
    bridge = (getattr(session.source, "bridges", None) or {}).get(section.statement)
    mine: Dict[str, List[Any]] = {}
    for p in section.paragraphs:
        if p.role == ITEM and not is_its_remark(session, section, p.item, p.rendered):       # as the deck prints it: the remark is above it, and is not said twice
            mine.setdefault(p.item, []).append(p)
    if bridge is None:
        return "".join(_paragraph_html(p) for some in mine.values() for p in some)
    language, out = "chinese" if session.evidence.chinese else "english", []
    said = {row["lead"]: str(row.get("why") or "") for row in item_schedule(bridge, language) if row["type"] in ("item", "child")}
    for row in item_schedule(bridge, language, causes={name: some[-1].rendered for name, some in mine.items()}):
        if row["type"] not in ("item", "child"):
            continue
        name = row["lead"]
        added = mine.pop(name, [])[-1:]
        parts = ([f'{look.tag("CODE")} {html.escape(said[name])}'] if said.get(name) else []) + [f'{look.tag("YOU" if p.by == "person" else "LLM")} {_paragraph_html(p, bare=True)}' for p in added]
        out.append(f'<p><b>{html.escape((row["no"] + ". " if row["no"] else "") + name)}</b><br>' + ("<br>".join(parts) or '<span class="fa-quiet">Nothing in the databook or from the LLM says why. The deck prints "to be added".</span>') + "</p>")
    return "".join(out) + "".join(_paragraph_html(p) for some in mine.values() for p in some)


def _account_table(session: Any, key: str, name: str) -> None:
    from .views import build_account_display_dataframe
    frame = (session.source.dfs or {}).get(key)
    if frame is None:
        _html(look.header(name, []))
        return
    try:
        shown = build_account_display_dataframe(frame, split_rhs=True, with_breakdown=True)
    except Exception:                                                        # noqa: BLE001 -- a table that cannot be arranged for display is shown as it was read
        shown = frame
    _html(look.header(name, [f"The databook, sheet {frame.attrs.get('source_sheet_name') or key}, as code read it"]))
    _html(look.table(shown))


def _bridge_table(session: Any, section: Any, name: str) -> None:
    from ..pptx.bridge_slides import display_rows, format_value
    bridge = (getattr(session.source, "bridges", None) or {}).get(section.statement)
    if bridge is None:
        _html(look.header(name, []))
        return
    rows = [{"": row.label, "Note": row.note or "", **{bridge.periods.get(col, col): format_value(row, col) for col in bridge.value_cols}} for row in display_rows(bridge)]
    _html(look.header(name, [f"The databook, sheet {bridge.sheet}: the table the page draws ({bridge.unit or 'unit as the sheet states'})"]))
    _html(look.table(pd.DataFrame(rows)))


def _comments(session: Any, findings: List[Dict[str, Any]]) -> None:
    key = _pick(session, findings)
    if not key:
        _html(look.note("The workbook gave no section of this kind."))
        return
    section, name = session.report.sections[key], _full_names(session)[key]
    left, right = st.columns(2)
    with left:
        if section.kind == ACCOUNT:
            _account_table(session, key, name)
        elif section.kind == BRIDGE:
            _bridge_table(session, section, name)
        else:
            _html(look.header(name, ["The band under the title of the statement's first page. The LLM writes it from the accounts of the statement."]))
            frame = (session.source.bs_is_results or {}).get({"BS": "balance_sheet", "IS": "income_statement"}.get(section.statement, ""))
            if frame is not None and not getattr(frame, "empty", True):
                _html(look.table(frame))
    with right:
        _commentary(session, key, section, [f for f in findings if _about(f, key)])


def _commentary(session: Any, key: str, section: Any, findings: List[Dict[str, Any]]) -> None:
    bridge = section.kind == BRIDGE
    if section.paragraphs or (bridge and _items_html(session, section)):
        typed = bool(section.paragraphs) and all(p.by == "person" for p in section.paragraphs)
        _html(f'<div class="fa-key"><span>{look.tag("YOU" if typed else "LLM")} wrote the text</span>' + ("" if typed else f'<span>{look.tag("CODE")} put in every figure, from the databook{", and copied the remarks beside the items" if bridge else ""}</span>') + "</div>")
        _html('<div class="fa-paper">' + "".join(_paragraph_html(p) for p in section.paragraphs if not (bridge and p.role == ITEM)) + (_items_html(session, section) if bridge else "") + "</div>")
        used = {_CLASS.get(m.get("colour")) for p in section.paragraphs for m in p.marks if not m.get("accepted")}
        if used - {None}:
            _html('<div class="fa-key">' + "".join(f'<span><span class="fa-mark {c}">Marked</span> {_KEY[c]}</span>' for c in _KEY if c in used) + "</div>")
    elif section.skipped:
        _html(look.note(f"The LLM left this section without commentary: {section.skipped}"))
    else:
        _html(look.note("Nothing is written for this section yet."))
    if section.kind == ACCOUNT and section.table != "auto":
        st.caption(f"Breakdown table: the LLM chose to {section.table} it.")
    if findings:
        with st.expander(f"{len(findings)} point{'s' if len(findings) > 1 else ''} on this section", expanded=any(f["severity"] == "blocked" for f in findings)):
            for f in findings:
                word, tone = {"blocked": ("Blocked", "bad"), "review": ("To review", "warn")}.get(f["severity"], ("To know", ""))
                _html(f'<div style="padding:.2rem 0">{look.pill(word, tone)} {html.escape(str(f["message"]))}</div>')
            for p in section.paragraphs:
                # a paragraph carries a mark for each figure it is about, and they are accepted together (2026-12-23: a button for each, with one key, took the page down)
                for code, times in Counter(m["code"] for m in p.marks if m.get("severity") == "review" and not m.get("accepted")).items():
                    st.button(f"Accept as it stands: {code.replace('_', ' ').lower()}, {p.id}" + (f" ({times} figures)" if times > 1 else ""), key=f"accept_{key}_{p.id}_{code}",
                              on_click=_kept, args=(product.accept_mark, session, key, p.id, code), kwargs={"by": "reviewer"},
                              help="You read what is marked and accept it. That holds until the paragraph is written again.")
    _remarks(session, key, section)


def _remarks(session: Any, key: str, section: Any) -> None:
    state = st.session_state
    with st.expander("Remark, rewrite, or your own text", expanded=bool(section.remarks)):
        for remark in section.remarks:
            _html(f"<div style='padding:.15rem 0'>{look.pill('Flagged', 'warn') if remark.get('flag') else ''} {html.escape(str(remark.get('text') or ''))} "
                  f"<small>{html.escape(str(remark.get('at') or '').replace('T', ' '))}</small></div>")
        note = st.text_area("Your words", key=f"remark_{key}", height=90, label_visibility="collapsed",
                            placeholder="A reason you know, what to look at, what to change, or the text as you want it…")
        flag = st.checkbox("Flag this section for review in the delivery", key=f"flag_{key}")
        words = str(note or "").strip()
        rewrite, keep, typed = st.columns(3)
        if rewrite.button("Rewrite with the LLM", key=f"rewrite_{key}", **_wide(st.button),
                          help="The LLM writes this section again, and the summary of its statement, with your remarks in front of it. Everything else stays as it is."):
            if not words or _kept(product.add_remark, session, key, note, flag=flag, by="reviewer"):
                _start(session=session, sections=[key])
            st.rerun()
        if keep.button("Save as a remark", key=f"keep_{key}", **_wide(st.button)):
            if words:
                _kept(product.add_remark, session, key, note, flag=flag, by="reviewer")
                st.rerun()
            else:
                st.warning("The remark is empty.")
        if typed.button("Use as the text", key=f"typed_{key}", **_wide(st.button),
                        help="What is in the box replaces the section's commentary and is kept as typed. Code marks the figures in it that the evidence does not hold."):
            if words:
                if _kept(product.type_paragraph, session, key, note, by="reviewer"):
                    state["deck"] = None
                st.rerun()
            else:
                st.warning("Type the text in the box first.")


def _financials(session: Any) -> None:
    source = session.source
    results = source.bs_is_results or {}
    recon = source.reconciliation or (None, None)
    for tab, frame_key, index in zip(st.tabs(["Balance sheet", "Income statement"]), ("balance_sheet", "income_statement"), (0, 1)):
        with tab:
            frame = results.get(frame_key)
            if frame is None or getattr(frame, "empty", True):
                _html(look.note("Nothing was read for this statement."))
            else:
                st.caption(f"Sheet {source.financials_sheet or ''}, as code read it. The report follows these figures.")
                _html(look.table(frame, 40))
            table = recon[index] if len(recon) > index else None
            if table is not None and not getattr(table, "empty", True):
                st.markdown("**Reconciliation**: each account's own tab against its line here")
                _html(look.table(table, 40))
    selection = getattr(source, "selection", None)
    unmatched = list(getattr(selection, "unmatched_financials", None) or [])
    if unmatched:
        st.caption("Lines with a balance and no tab of their own: " + ", ".join(str(u.get("financials_account") if isinstance(u, dict) else u) for u in unmatched))


def _supporting(session: Any, findings: List[Dict[str, Any]]) -> None:
    from ..tools.workbook import book_map
    key = _pick(session, findings)
    if key:
        _account_table(session, key, _names(session)[key])
        notes = [str(n.get("text") or "") for n in (getattr((session.source.contracts or {}).get(key), "notes", None) or [])][:30]
        if notes:
            with st.expander(f"{len(notes)} note{'s' if len(notes) > 1 else ''} code read with this account"):
                for text in notes:
                    st.markdown(f"- {html.escape(text)}")
    with st.expander("Every sheet of the workbook, and what code reads it as"):
        _html(look.table(pd.DataFrame(book_map(session, {})["sheets"])))


def _review(session: Any, check: Dict[str, Any]) -> None:
    deck = st.session_state.get("deck") or {}
    whole = deck.get("data") and deck.get("revision") == session.report.revision
    findings = (deck.get("delivery") or {}).get("findings") if whole else check["findings"]
    st.markdown({"ready": "**Ready.** Nothing in the deck is waiting for a person.", "review_required": "**For review.** A person has to read the points below before the deck goes out.",
                 "blocked": "**Blocked draft.** Something in the deck does not hold; the points marked Blocked say what."}.get(deck.get("status") if whole else check["status"], ""))
    if not whole:
        st.caption("This is the report's own check. Make the deck for the whole decision, which adds the layout and how the workbook was read.")
    submitted = (session.report.submitted or {}).get("note")
    if submitted:
        _html(f'<div class="fa-card" style="margin-bottom:.8rem">{look.tag("LLM")} <span class="fa-said">{html.escape(str(submitted))}</span></div>')
    order = {"blocked": 0, "review": 1}
    shown = sorted(findings or [], key=lambda f: order.get(f.get("severity"), 2))
    if shown:
        _html(look.findings_html(shown, _full_names(session)))
    else:
        _html(look.note("Nothing to review."))


def _log(session: Any) -> None:
    """The run's record after it, from the beginning, with what each side used."""
    record = _record(session)
    _html(f'<div class="fa-card">{look.sums(record)}</div>')
    if record.steps:
        _steps(record, "fa_record")
    else:
        _html(look.note("Nothing has been done on this report yet."))
    st.caption(f"Report {session.id}. Every answer in full is in its log, on the machine that ran it.")


def _workspace(session: Any, check: Dict[str, Any]) -> None:
    state = st.session_state
    _head(session)
    if state.get("not_kept"):
        st.warning(state.pop("not_kept"))
    _ended(session)
    steps = [k for k in STEPS if k != "5" or any(s.kind == BRIDGE for s in session.report.sections.values())]
    st.radio("Step", steps, horizontal=True, key="ws_step", label_visibility="collapsed", format_func=lambda k: STEPS[k])
    step = state["ws_step"]
    if step == "1":
        _financials(session)
    elif step == "2":
        _supporting(session, check["findings"])
    elif step == "6":
        _review(session, check)
    elif step == "7":
        _log(session)
    else:
        _comments(session, check["findings"])
        for note in session.bridge_notes if step == "5" else []:
            st.caption(note.get("message") or "")


def main() -> None:
    st.set_page_config(page_title="FDD Agent", layout="wide", initial_sidebar_state="collapsed")
    if settings.apply():
        st.rerun()
    _html(look.CSS + (look.ONLY_LIGHT if settings.one_look() else ""))
    try:
        from ..console_guard import keep_console_running
        keep_console_running()
    except Exception:                                                        # noqa: BLE001
        pass
    state = st.session_state
    try:
        _restore()
        run = state.get("run")
        if run is not None and not run.running and state.get("taken") is not run:
            _take(run)
        busy = run is not None and run.running
        if not busy and state.get("report") is not None and (going := _elsewhere(state["report"])) is not None:
            state["run"] = run = going
            busy = True
        session = None if busy else state.get("report")
        check: Dict[str, Any] = {"findings": [], "status": ""}
        if session is not None:
            check = K.check_report(session)
            if state.get("ws_step") not in STEPS:
                state["ws_step"] = "3"
        _html('<div class="fa-brand">FDD <span>Agent</span></div>')
        if busy:
            _working(run)
        elif session is not None:
            _workspace(session, check)
        else:
            _setup()
        _html('<div class="fa-made">Made with Yuu, D&amp;A Hub, TRNS, HK</div>')
    except Exception as exc:                                                 # noqa: BLE001 -- written down, then shown by Streamlit as before
        product.note_error("the page", f"{type(exc).__name__}: {exc}", session=state.get("report"), trace=traceback.format_exc())
        raise
