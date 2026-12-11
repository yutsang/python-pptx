from __future__ import annotations

from typing import Any


DEFAULT_SESSION_STATE = {
    "uploaded_file": None,
    "dfs": None,
    "display_dfs": None,
    "dfs_variants": {},
    "display_df_variants": {},
    "workbook_list": [],
    "display_workbook_list": [],
    "language": "Eng",
    # True once the project team manually picks a language in the sidebar, so the
    # auto-detected language stops overwriting their choice (until a new upload).
    "language_user_set": False,
    # What auto-detection actually found, kept even after a manual override
    # (it preselects the language radio; the page no longer says "Detected: ...", 2026-12-11).
    "detected_language": None,
    # Cheap pre-Process detection (sheet profiles only, no mapping resolution)
    # so the radio is on the right language BEFORE the user commits to a
    # full Process click, not just after -- see render_language_selector.
    "detected_language_preview": None,
    "_lang_preview_path": None,
    "bs_is_results": None,
    "ai_results": None,
    "reconciliation": None,
    "resolution": None,
    "model_type": "local",
    "model_name": None,          # specific model within the provider, e.g. GPT-5.5's id
    "model_choice_key": None,    # sidebar dropdown selection key
    "project_name": None,
    # the agent's working session over this workbook (agent/workspace.py): the run that wrote the commentary, and what a later turn builds on
    "agent_work": None,
    # why the last run produced no commentary; while it is set the next click does not start (and pay for) another one
    "book_error": None,
    "entity_name": None,
    "pptx_download_trigger": None,
    "button_click_counter": 0,
    "pptx_ready": False,
    "temp_path": None,
    "selected_sheet": None,
    # Optional sibling roll-up ("主表") workbook + its entity-specific sheet
    # name, used to source the Financials summary when this entity's own
    # databook has no Financials-pattern sheet of its own.
    "rollup_temp_path": None,
    "rollup_sheet": None,
    "prev_entity_dropdown": "",
    "extraction_ready": None,               # {"key", "state"}: the reading of the processed file, kept for the run that follows (agent_run.remember_extraction)
    "ai_run_requested": False,              # the workspace marks the whole-book run as asked for once the file is processed (the page then waits for it)
    "mapping_overrides": {},
    "layout_overrides": {},                 # {sheet: {"item_col": "C", "category_col": "B"}}: which column of a tab is the item and which the category
    "account_comments": {},
    "upload_cache_cleanup_removed": 0,
}

RESET_SESSION_KEYS = [
    "dfs",
    "display_dfs",
    "dfs_variants",
    "display_df_variants",
    "workbook_list",
    "display_workbook_list",
    "language",
    # Reset the manual-override flag on a new upload so the new databook is
    # auto-detected afresh; the team can re-override it for that file.
    "language_user_set",
    "detected_language",
    "detected_language_preview",
    "_lang_preview_path",
    "bs_is_results",
    "ai_results",
    "agent_work",
    "book_error",
    "reconciliation",
    "resolution",
    "entity_name",
    "project_name",
    "pptx_ready",
    "mapping_overrides",
    "ai_run_requested",
    "extraction_ready",
    "layout_overrides",
    "account_comments",
    "rollup_temp_path",
    "rollup_sheet",
]

DELETE_SESSION_KEYS = [
    "pptx_download_data",
    "pptx_download_filename",
    "pptx_download_mime",
    "prev_entity_dropdown",
    "selected_sheet",
    "entity_dropdown",
    "entity_text_input",
    "sheet_select",
]


def init_session_state(session_state: Any) -> None:
    for key, value in DEFAULT_SESSION_STATE.items():
        if key not in session_state:
            session_state[key] = value


initialize_app_state = init_session_state


def reset_processing_session_state(session_state: Any, clear_upload_reference: bool = False) -> None:
    for key in RESET_SESSION_KEYS:
        session_state[key] = DEFAULT_SESSION_STATE[key]

    delete_keys = list(DELETE_SESSION_KEYS)
    if clear_upload_reference:
        delete_keys.append("prev_uploaded_temp_path")
    for key in delete_keys:
        if key in session_state:
            del session_state[key]

    for key in list(session_state.keys()):
        if str(key).startswith("statement_variant_"):
            del session_state[key]
# --- end ui/state.py ---
