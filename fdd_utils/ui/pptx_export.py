"""The deck, in the app: export it from the agent's working session, or (the replayed demo) from recorded results; and the Bridge Lab page.

The agent's deck is written by the session itself (agent/export.py: the production exporter with its packing and splitting, the
delivery decision, the lineage manifest and the layout check), so the app only asks for it. The results-shaped export below it is
what the demo, which has no session, uses.
"""
from __future__ import annotations

import datetime as dt_module
import logging
import os
import re
from typing import Any

import pandas as pd
import streamlit as st

from ..pptx import build_pptx_structured_payloads
from ..workbook import resolved_mapping_keys
from ..workbook.entity import batch_extract_entity_data  # noqa: F401  (the app and the CLI take it from here)
from .ai_panel import build_selected_pipeline_dfs, effective_mappings_from_session

logger = logging.getLogger(__name__)


def generate_pptx_presentation(
    *,
    session_state: Any,
    pptx_available: bool,
) -> None:
    if not session_state.ai_results:
        st.error("❌ No AI results available. Generate AI content first.")
        return

    if not pptx_available:
        st.error("❌ PPTX generation not available. Missing required modules.")
        return

    if session_state.get("agent_work") is not None:
        from .. import usage_ledger
        from . import agent_run
        with st.spinner("Writing the deck and checking the slides…"):
            exported = agent_run.export_deck(session_state)
        if session_state.get("pptx_ready"):
            usage_ledger.record_event("export_pptx", mode="single", delivery=(session_state.get("delivery_decision") or {}).get("status"))
        else:
            error = exported.get("error") or {}
            st.error(f"❌ PPTX generation failed: [{error.get('code')}] {error.get('message')}")
        return

    project_name = session_state.get("project_name", "Project")
    entity_name = session_state.get("entity_name", project_name)
    language = session_state.get("language", "Eng")
    mappings = effective_mappings_from_session(session_state)

    template_path = None
    for template in ["fdd_utils/template.pptx", "template.pptx"]:
        if os.path.exists(template):
            template_path = template
            break
    if not template_path:
        st.error("❌ PowerPoint template not found. Please add `fdd_utils/template.pptx` or `template.pptx`.")
        return

    output_dir = "fdd_utils/output"
    os.makedirs(output_dir, exist_ok=True)

    timestamp = dt_module.datetime.now().strftime("%Y%m%d_%H%M%S")
    sanitized_entity = re.sub(r"[^\w\-_]", "_", str(entity_name)).strip("_") or "Project"
    selected_pipeline_dfs = build_selected_pipeline_dfs(session_state)

    try:
        combined_output_path = os.path.join(output_dir, f"{sanitized_entity}_{timestamp}.pptx")
        from fdd_utils.pptx import export_pptx_from_structured_data_combined

        structured_payloads = build_pptx_structured_payloads(
            ai_results=session_state.ai_results,
            mappings=mappings,
            bs_is_results=session_state.bs_is_results,
            dfs=selected_pipeline_dfs,
            resolved_keys=resolved_mapping_keys(session_state.get("resolution")),
        )
        bs_data = structured_payloads.get("BS", [])
        is_data = structured_payloads.get("IS", [])
        logger.debug("PPTX payload account counts | BS=%s | IS=%s", len(bs_data), len(is_data))

        if not bs_data and not is_data:
            st.error("❌ No content generated for PPTX")
            logger.debug(
                "PPTX payload is empty | ai_results_keys=%s | dfs_keys=%s",
                list(session_state.ai_results.keys())[:10] if session_state.ai_results else "None",
                list(selected_pipeline_dfs.keys())[:10] if selected_pipeline_dfs else "None",
            )
            return

        # embed_financial_tables reads (temp_path, selected_sheet) for its
        # currency-unit-label detection and as a fresh-extraction fallback --
        # when this entity's financials came from an uploaded roll-up
        # workbook (the "進階：主表" expander), that source -- not this
        # entity's own file/selected_sheet -- is the one that actually holds
        # them. Mirrors process_workbook_data's own precedence (financials_from
        # or temp_path).
        _rollup_temp_path = session_state.get("rollup_temp_path")
        _financials_workbook_path = _rollup_temp_path or session_state.get("temp_path")
        _financials_sheet_name = (
            session_state.get("rollup_sheet") if _rollup_temp_path else session_state.get("selected_sheet")
        )

        from .. import usage_ledger
        from ..delivery import decide_delivery, labelled_path
        delivery = decide_delivery(
            selection=session_state.get("reconciliation_selection"),
            ai_results=session_state.ai_results,
            bs_is_results=session_state.get("bs_is_results"),
        )
        combined_output_path = labelled_path(combined_output_path, delivery)
        session_state.delivery_decision = delivery.to_dict()
        usage_ledger.record_event("export_pptx", mode="single", delivery=delivery.status)
        with st.spinner("Generating PPTX…"):
            export_pptx_from_structured_data_combined(
                template_path,
                bs_data,
                is_data,
                combined_output_path,
                entity_name,
                language="chinese" if language == "Chn" else "english",
                temp_path=_financials_workbook_path,
                selected_sheet=_financials_sheet_name,
                is_chinese_databook=(language == "Chn"),
                bs_is_results=session_state.get("bs_is_results"),
                model_type=None,
                skip_summary_ai=True,
                pre_generated_summaries=session_state.get("section_summaries") or None,
                mappings=mappings,
                delivery=delivery,
            )
        if os.path.exists(combined_output_path):
            with open(combined_output_path, "rb") as handle:
                session_state.pptx_download_data = handle.read()
            session_state.pptx_download_filename = os.path.basename(combined_output_path)
            session_state.pptx_download_mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            session_state.pptx_ready = True

    except Exception as exc:
        st.error(f"❌ PPTX generation failed: {exc}")
        import traceback

        st.code(traceback.format_exc())
