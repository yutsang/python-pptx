"""The agent's whole-databook run, as the app drives it: one entity in the single-file view, one after another in a batch.

No Streamlit call is made here. The panels (ai_panel.py, fdd_app.py) show progress and call this; the run itself is
fdd_utils/agent/book.py, the same path `fdd_agent.py book` and the trials take.
"""
from __future__ import annotations

import copy
import os
import re
import time
from collections import deque
from pathlib import Path
from typing import Any, Callable, Dict, Optional

PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
OUTPUT_DIR = Path(__file__).resolve().parents[1] / "output"
#: the key the working session lives under in session_state (the agent workbench panel reads the same one)
WORK_KEY = "agent_work"
#: the key the page files the reading of the file it has just processed under, for the whole-book run that follows (remember_extraction)
EXTRACTION_KEY = "extraction_ready"


def remember_extraction(session_state: Any, state: Dict[str, Any], key: str) -> None:
    """File what process_workbook_data made, taken before the page took its own pieces out of it, for the run that follows, so that run
    does not read the workbook a second time (8 s of a real book, before the first account). A private copy: the page shows the frames
    it took and may change them; the run owns this one. `key` is workbook.entity.extraction_key taken before the reading was made."""
    try:
        session_state[EXTRACTION_KEY] = {"key": key, "state": copy.deepcopy(state)} if key else None
    except Exception:
        session_state[EXTRACTION_KEY] = None            # nothing reused: the run reads the workbook itself, as it did before


def deck_out_path(entity_name: Any) -> str:
    """Where the app writes an entity's deck: fdd_utils/output/<entity>_<time>.pptx, as it always has (the delivery label is added to the name)."""
    entity = re.sub(r"[^\w\-_]", "_", str(entity_name or "")).strip("_") or "Entity"
    return str(OUTPUT_DIR / f"{entity}_{time.strftime('%Y%m%d_%H%M%S')}.pptx")


def book_state(result: Any) -> Dict[str, Any]:
    """What a finished run files in session_state (or in a batch entity's bundle): the commentary the tabs show, the statements'
    overviews, the delivery decision, the deck as bytes, and the working session behind them."""
    deck_bytes = b""
    if result.deck_path and os.path.exists(result.deck_path):
        with open(result.deck_path, "rb") as handle:
            deck_bytes = handle.read()
    state: Dict[str, Any] = {
        "ai_results": result.ai_results or None,
        "section_summaries": dict(result.overview),
        "reconciliation_selection": result.work.source.selection,
        "delivery_decision": result.delivery or None,
        WORK_KEY: result.work,
        "pptx_ready": bool(deck_bytes),
        "ai_run_events": list(getattr(result, "ui_events", []) or []),
    }
    if deck_bytes:
        state.update(pptx_download_data=deck_bytes, pptx_download_filename=os.path.basename(result.deck_path), pptx_download_mime=PPTX_MIME)
    return state


def run_for_state(session_state: Any, *, progress_callback: Optional[Callable[..., Any]] = None,
                  event_callback: Optional[Callable[[Dict[str, Any]], Any]] = None) -> Any:
    """Write the book the single-file view has loaded: the workbook, entity and Financials source the person chose, the manual mapping
    overrides, the language selector's choice, and the model the sidebar's dropdown names (agent.models in config.yml wins when set).

    progress_callback(done, total, account) is called as each account finishes.
    event_callback(event) receives actual survey/tool/account/export activity (no Streamlit)."""
    from ..agent import book as B
    rollup = session_state.get("rollup_temp_path") if session_state.get("rollup_sheet") else None
    # taken once, whatever comes of the run: a second try reads the workbook, and never meets frames the first run changed
    extraction = session_state.get(EXTRACTION_KEY)
    session_state[EXTRACTION_KEY] = None
    work = B.open_book(
        session_state.get("temp_path"), entity=session_state.get("entity_name") or "",
        sheet=None if rollup else session_state.get("selected_sheet"), financials_from=rollup,
        financials_sheet=session_state.get("rollup_sheet") if rollup else None,
        mapping_overrides=dict(session_state.get("mapping_overrides") or {}) or None,
        layout_overrides=dict(session_state.get("layout_overrides") or {}) or None,
        model_type=session_state.get("model_type", "local"), model_name=session_state.get("model_name"),
        language=session_state.get("language") or "", extraction=extraction)
    # the left panel's "inc NAV&QoE" box (2026-12-14): the choice of this book; agent.nav_qoe in config must be on as well, or nothing is added
    work.source.include_bridges = bool(session_state.get("include_nav_qoe"))
    remarks = {key: text for key, text in (session_state.get("account_comments") or {}).items() if str(text or "").strip()}
    return _run(work, progress_callback, deck_out_path(session_state.get("entity_name") or session_state.get("project_name")), remarks,
                event_callback=event_callback)


def _run(work: Any, progress_callback: Optional[Callable[..., Any]], out_path: str = "", guidance: Optional[Dict[str, str]] = None,
         event_callback: Optional[Callable[[Dict[str, Any]], Any]] = None) -> Any:
    from ..agent import book as B
    accounts = work.entity_accounts()
    done = [0]
    events = deque(maxlen=200)
    sequence = [0]

    def emit(event: Dict[str, Any]) -> None:
        sequence[0] += 1
        safe = {key: str(event[key])[:700] for key in ("kind", "text", "account", "tool", "phase", "status") if event.get(key) is not None}
        safe.update(seq=sequence[0], at=time.strftime("%H:%M:%S"))
        events.append(safe)
        if event_callback is not None:
            event_callback(safe)

    emit({"kind": "source", "text": f"Workbook opened; {len(accounts)} accounts in scope.", "phase": "comments"})

    def on_account(key: str, turn: Any) -> None:
        done[0] += 1
        emit({"kind": "account", "account": key, "text": f"{key}: {'completed' if getattr(turn, 'ok', False) else getattr(turn, 'stop_reason', '') or 'not accepted'}"})
        if progress_callback is not None:
            progress_callback(done[0], len(accounts), key)

    def on_survey(event: Dict[str, str]) -> None:
        # the survey runs before the first account (agent.survey or agent.explore): its steps are shown where the accounts' progress is
        emit({**event, "phase": "survey"})
        if progress_callback is not None:
            progress_callback(0, len(accounts), "survey · " + str(event.get("text") or "")[:70])

    from ..agent.activity import observing
    with observing(emit):
        result = B.run_book(work, accounts, on_account=on_account, out_path=out_path, guidance=guidance, on_survey=on_survey)
    emit({"kind": "export", "text": "Deck exported." if result.deck_path else "No deck was exported.", "status": result.delivery.get("status") or "not exported"})
    result.ui_events = list(events)
    return result


def run_for_entity(*, extracted: Dict[str, Any], model_type: str = "local", model_name: Optional[str] = None,
                   progress_callback: Optional[Callable[..., Any]] = None) -> Dict[str, Any]:
    """Phase 2 of the batch pipeline: write one entity's book from what the extraction phase left (batch_extract_entity_data), and return
    {"status", "entity_name", "state": the bundle the batch view swaps into session_state} or {"status": "failed", "error"}.

    progress_callback(done, total, account) is called as each account finishes."""
    from ..agent import book as B
    internal = extracted["_internal"]
    entity_name = internal["entity_name"]
    result: Dict[str, Any] = {"entity_name": entity_name, "status": "ok"}
    financials_from = internal["financials_from"]
    # the reading the first phase made, as a copy: the batch view still shows the frames of the bundle it came from
    extraction = {"key": internal["extraction_key"], "state": copy.deepcopy(internal["raw_state"])} if internal.get("extraction_key") else None
    work = B.open_book(
        internal["temp_path"], entity=entity_name, sheet=None if financials_from else internal["selected_sheet"], financials_from=financials_from,
        financials_sheet=internal["financials_sheet"] if financials_from else None, mapping_overrides=internal.get("mapping_overrides"),
        model_type=model_type, model_name=model_name, language=internal["effective_language"], extraction=extraction)
    accounts = work.entity_accounts()
    book = _run(work, progress_callback, deck_out_path(entity_name))
    if not book.deck_path:
        result.update(status="failed", error=f"no deck was written: [{book.error.get('code')}] "
                                             f"{str(book.error.get('message') or book.stopped or book.first_error)[:300]}")
        return result
    state = book_state(book)
    raw = internal["raw_state"]
    financials_workbook_path = financials_from or internal["temp_path"]
    state.update({
        "dfs": raw.get("dfs"), "display_dfs": raw.get("display_dfs"), "dfs_variants": raw.get("dfs_variants"),
        "display_df_variants": raw.get("display_df_variants"), "workbook_list": raw.get("workbook_list"),
        "display_workbook_list": raw.get("display_workbook_list"), "language": internal["effective_language"],
        "detected_language": internal["effective_language"], "bs_is_results": raw.get("bs_is_results"),
        "reconciliation": internal["reconciliation"], "resolution": internal["resolution"], "project_name": raw.get("project_name"),
        "entity_name": entity_name,
        # the financials source, so a later "Regenerate PPTX" from the reused single-file view reads the right sheet
        "temp_path": financials_workbook_path,
        "selected_sheet": internal["financials_sheet"] if financials_from else internal["selected_sheet"],
        "mapping_overrides": internal.get("mapping_overrides"), "model_type": model_type, "model_name": model_name,
    })
    result.update(state=state, output_path=book.deck_path, accounts_processed=len(accounts), accepted=len(book.finished),
                  delivery=book.delivery, issue_cases=book.issue_cases, stopped=book.stopped)
    return result


def export_deck(session_state: Any) -> Dict[str, Any]:
    """Write the deck again from the working session's drafts (after an account was written again). Returns the export record; the deck
    and its delivery decision are filed in session_state."""
    work = session_state.get(WORK_KEY)
    if work is None:
        return {"ok": False, "error": {"code": "NO_SESSION", "message": "generate the commentary first"}}
    exported = work.export(out_path=deck_out_path(session_state.get("entity_name") or session_state.get("project_name")), first_generation=True)
    data = exported.get("data") or {}
    path = str(data.get("path") or "")
    if path and os.path.exists(path):
        with open(path, "rb") as handle:
            session_state.pptx_download_data = handle.read()
        session_state.pptx_download_filename = os.path.basename(path)
        session_state.pptx_download_mime = PPTX_MIME
        session_state.pptx_ready = True
        session_state.delivery_decision = data.get("delivery") or None
    return exported
