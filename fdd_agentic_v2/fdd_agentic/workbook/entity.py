"""Read one entity's workbook and decide which accounts go to commentary: the extraction phase of a run, with no model and no UI.

Split out of the app's export module so the agent session (agent/session.py), the app and the command line read a workbook the same way.
"""
from __future__ import annotations

import hashlib
import json
from typing import Any, Dict, Optional

from . import find_mapping_key, get_effective_mappings, load_mappings
from .selection import detect_statement_mode, explain_reconciliation_selection, selection_without_financials


def _file_print(path: Any) -> str:
    digest = hashlib.sha256()
    with open(str(path), "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def extraction_key(*, temp_path: str, entity_name: str = "", selected_sheet: Optional[str] = None, financials_from: Optional[str] = None,
                   financials_sheet: Optional[str] = None, mapping_overrides: Optional[Dict[str, str]] = None,
                   layout_overrides: Optional[Dict[str, Dict[str, str]]] = None) -> str:
    """What the answer of process_workbook_data depends on, as one string: the bytes of the workbook and of the Financials source, the
    entity, the sheet the statements are read from (selected_sheet, or financials_sheet when a roll-up is the source, as flow.py reads
    them), a person's mapping and layout readings, mappings.yml and the one processing setting the extraction reads. Two readings with
    the same key are the same reading, so the second need not be made (2026-12-08: a single file was read twice before its first
    account, 8.3 s and 8.5 s on a real book, and a batch entity the same). '' when a file cannot be read: nothing is then reused."""
    try:
        from ..financial_common import package_file_path
        from .schedules import _cell_styles_enabled
        statements = financials_sheet if financials_from else selected_sheet
        parts = [str(temp_path), _file_print(temp_path), str(financials_from or ""), _file_print(financials_from) if financials_from else "",
                 str(entity_name or ""), "" if statements is None else "sheet:" + str(statements),
                 json.dumps(mapping_overrides or None, sort_keys=True, default=str, ensure_ascii=False),
                 json.dumps(layout_overrides or None, sort_keys=True, default=str, ensure_ascii=False),
                 _file_print(package_file_path("mappings.yml")), str(bool(_cell_styles_enabled()))]
    except Exception:
        return ""
    return hashlib.sha256("\x1f".join(parts).encode("utf-8")).hexdigest()[:24]


def batch_extract_entity_data(
    *,
    temp_path: str,
    entity_name: str,
    selected_sheet: Optional[str] = None,
    financials_from: Optional[str] = None,
    financials_sheet: Optional[str] = None,
    mapping_overrides: Optional[Dict[str, str]] = None,
    language: Optional[str] = None,
    layout_overrides: Optional[Dict[str, Dict[str, str]]] = None,
    state: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Phase 1 of the batch entity pipeline (process + reconcile -- fast).

    state: the answer of process_workbook_data for these same arguments, when the caller already holds one it owns (agent/session.py
    checks extraction_key before it hands one over); it is used as it is and the workbook is not read again. Left out, the workbook is read.

    Split out from what used to be one single batch_process_entity() call
    so a checkpoint-based batch UI can st.rerun() BETWEEN this and
    batch_run_ai_for_entity() (phase 2, slow). Streamlit only paints the
    browser once a script run returns control to it: an on_data_ready-style
    callback fired midway through one long blocking call can update
    session_state all it wants, but the switcher/data-view code living
    later in that SAME script run still can't actually render anything
    until the whole call returns -- and it doesn't return until AI
    generation is ALSO done, defeating the entire point of showing data
    before AI finishes. Only an actual rerun between two separately
    checkpointed phases makes the browser paint an intermediate state.

    financials_from/financials_sheet point BS/IS extraction at a sibling
    roll-up ("主表") workbook's named sheet when this entity's own file has
    no Financials-pattern sheet of its own — same mechanism
    process_workbook_data already exposes for the single-file flow.

    Returns {"status": "failed", "entity_name", "error"} on failure, or on
    success {"status": "ok", "entity_name", "data_summary": {the same
    "state"-shaped partial bundle a caller can swap into st.session_state
    and pass to render_data_tables_section for the full recon+breakdown
    view, plus match-count summaries}, "_internal": {everything
    batch_run_ai_for_entity needs to continue without re-deriving it}}.
    """
    from . import process_workbook_data

    result: Dict[str, Any] = {"entity_name": entity_name, "status": "ok"}

    key = ""
    try:
        if state is None:
            # taken before the workbook is read: a file saved while it is being read gives a key the reading no longer matches
            key = extraction_key(temp_path=temp_path, entity_name=entity_name, selected_sheet=selected_sheet, financials_from=financials_from,
                                 financials_sheet=financials_sheet, mapping_overrides=mapping_overrides, layout_overrides=layout_overrides)
            state = process_workbook_data(
                temp_path=temp_path,
                entity_name=entity_name,
                selected_sheet=selected_sheet,
                mapping_overrides=mapping_overrides,
                financials_from=financials_from,
                financials_sheet=financials_sheet,
                layout_overrides=layout_overrides,
            )
    except Exception as exc:
        result["status"] = "failed"
        result["error"] = f"Processing failed: {exc}"
        return result

    dfs = state.get("dfs") or {}
    if not dfs:
        result["status"] = "failed"
        result["error"] = "No schedule tabs could be extracted from this databook."
        return result

    reconciliation = state.get("reconciliation")
    resolution = state.get("resolution")
    mappings = get_effective_mappings(load_mappings(), resolution)

    # Raw process_workbook_data language is "Eng"/"Chi" (workbook.py's own
    # detection convention); normalise to the UI's "Eng"/"Chn" convention so
    # this matches every == "Chn" check generate_pptx_presentation makes,
    # unless the caller already passed an explicit override in that form.
    if language:
        effective_language = language
    else:
        raw_language = str(state.get("language") or "Eng").strip()
        effective_language = "Chn" if raw_language in ("Chi", "Chn", "chinese", "Chinese") else "Eng"

    statement_mode = detect_statement_mode(reconciliation)
    selection = None
    if statement_mode in ("is_only", "bs_only"):
        target_type = "IS" if statement_mode == "is_only" else "BS"
        matched_mapping_keys = [
            k for k in dfs
            if mappings.get(find_mapping_key(k, mappings) or k, {}).get("type") == target_type
        ]
        if not matched_mapping_keys:
            matched_mapping_keys = list(dfs.keys())
    else:
        selection = explain_reconciliation_selection(reconciliation, dfs.keys(), resolution, dfs=dfs)
        matched_mapping_keys = selection.admitted_keys
        has_reconciliation_data = bool(
            reconciliation and any(recon_df is not None and not recon_df.empty for recon_df in reconciliation)
        )
        if not has_reconciliation_data:
            matched_mapping_keys = list(dfs.keys())
            selection = selection_without_financials(matched_mapping_keys)

    if not matched_mapping_keys:
        result["status"] = "failed"
        result["error"] = "No eligible accounts after reconciliation filtering."
        return result

    bs_recon, is_recon = (list(reconciliation) + [None, None])[:2] if reconciliation else (None, None)
    result["data_summary"] = {
        "entity_name": entity_name,
        "accounts_total": len(dfs),
        "accounts_matched": len(matched_mapping_keys),
        "bs_match_counts": bs_recon["Match"].value_counts().to_dict() if bs_recon is not None and not bs_recon.empty else {},
        "is_match_counts": is_recon["Match"].value_counts().to_dict() if is_recon is not None and not is_recon.empty else {},
        # Raw per-account reconciliation breakdowns (same DataFrames
        # render_reconciliation_section uses in the interactive single-file
        # flow) -- so a caller can show the actual account-by-account
        # table, not just the match-status counts.
        "bs_recon_df": bs_recon,
        "is_recon_df": is_recon,
        # Full session_state-shaped (minus ai_results/pptx) partial bundle
        # -- lets a caller swap this into st.session_state and call
        # render_data_tables_section() for the complete per-account
        # breakdown view (cash, investment properties, etc., not just
        # reconciliation), the same rich view a fully-finished entity
        # gets, while AI is still running (or hasn't started yet).
        "state": {
            "dfs": dfs,
            "display_dfs": state.get("display_dfs"),
            "workbook_list": state.get("workbook_list"),
            "display_workbook_list": state.get("display_workbook_list"),
            "language": effective_language,
            "bs_is_results": state.get("bs_is_results"),
            "reconciliation": reconciliation,
            "resolution": resolution,
            "entity_name": entity_name,
            "reconciliation_selection": selection,
        },
    }
    result["_internal"] = {
        "raw_state": state,
        "dfs": dfs,
        "reconciliation": reconciliation,
        "resolution": resolution,
        "mappings": mappings,
        "matched_mapping_keys": matched_mapping_keys,
        "selection": selection,
        "effective_language": effective_language,
        "entity_name": entity_name,
        "temp_path": temp_path,
        "selected_sheet": selected_sheet,
        "financials_from": financials_from,
        "financials_sheet": financials_sheet,
        "mapping_overrides": mapping_overrides,
        # what the reading above depends on (extraction_key): the agent's session reads the workbook again only when this has changed
        "extraction_key": key,
        "layout_overrides": layout_overrides,
    }
    return result
