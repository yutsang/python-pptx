from __future__ import annotations

# re-added: bound by an import in another section of the pre-split module
from typing import Any, Dict, Iterable, List, Optional


from .digest import DIGEST_KEY
from .inspector import build_workbook_semantic_profile, load_workbook_frames, profile_workbook
from .schedules import INTERNAL_ROW_KEY, _build_indent_signal_index, normalize_financial_schedule
from .resolver import resolve_workbook_mappings
import pandas as pd
import json
import warnings
import os
import re
import logging
import threading
import time
 
warnings.simplefilter(action='ignore', category=UserWarning)
logger = logging.getLogger(__name__)
from ..financial_common import clean_english_placeholders, load_yaml_file, normalize_financial_date_label, package_file_path
from ..financial_display_format import add_language_display_columns
 
def load_mapping(filename):
    return load_yaml_file(filename)
 
 
   
 
def _update_display_description_map(df: pd.DataFrame, mapping: dict[str, str]) -> None:
    existing = dict(df.attrs.get("display_description_map") or {})
    for source, target in mapping.items():
        source_text = str(source or "").strip()
        target_text = str(target or "").strip()
        if not source_text or not target_text:
            continue
        existing[source_text] = target_text
    df.attrs["display_description_map"] = existing


def filter_detail_accounts(df: pd.DataFrame, *, copy: bool = True) -> pd.DataFrame:
    """
    Filter out detail sub-account rows, keeping only main account totals.
    Removes rows with patterns like "应付利息_借款利息" or containing "  " (indentation).
    Also cleans English placeholders from descriptions.
    
    Args:
        df: DataFrame with account descriptions
        copy: False when the caller built df for this call alone (the variant builder): the copy taken first is skipped. The rows are
            then chosen by a mask, which makes a new frame before anything is assigned, so df itself is not written to either way.
        
    Returns:
        Filtered DataFrame with cleaned descriptions
    """
    if df is None or df.empty:
        return df
    
    df_filtered = df.copy() if copy else df
    
    # Get the first column name (description column)
    desc_col = df_filtered.columns[0]

    row_types_by_description = df_filtered.attrs.get("row_types_by_description", {})
    if row_types_by_description:
        df_filtered = df_filtered[
            ~df_filtered[desc_col].astype(str).map(
                lambda value: row_types_by_description.get(str(value), "") == "breakdown"
            )
        ]
    
    # Filter patterns that indicate detail sub-accounts
    filter_patterns = [
        r'_',  # Sub-account separator
        r'^\s{2,}',  # Multiple spaces at start (indentation)
        r'其中[：:]',  # "Including:" markers in Chinese
    ]
    
    for pattern in filter_patterns:
        df_filtered = df_filtered[~df_filtered[desc_col].astype(str).str.contains(pattern, regex=True, na=False)]
    
    original_descriptions = df_filtered[desc_col].astype(str).tolist()
    cleaned_descriptions = [clean_english_placeholders(value) for value in original_descriptions]

    # Clean English placeholders from descriptions
    df_filtered[desc_col] = cleaned_descriptions
    
    # Remove rows that became empty after cleaning
    df_filtered = df_filtered[df_filtered[desc_col].astype(str).str.strip() != '']

    cleaned_mapping = {}
    for original, cleaned in zip(original_descriptions, cleaned_descriptions):
        original_text = str(original or "").strip()
        cleaned_text = str(cleaned or "").strip()
        if not original_text or not cleaned_text:
            continue
        cleaned_mapping[original_text] = cleaned_text
        cleaned_mapping[cleaned_text] = cleaned_text
    _update_display_description_map(df_filtered, cleaned_mapping)
    
    return df_filtered


def filter_zero_value_rows(df: pd.DataFrame, tolerance: float = 0.01, *, copy: bool = True) -> pd.DataFrame:
    """
    Remove rows where the numeric value column is zero/insignificant or missing.

    A row is only dropped when its projection-period value AND every other
    period (per any_period_nonzero_by_description, set by
    normalize_financial_schedule from the full multi-period row values) are
    all ~0 -- an account that went quiet this period but had real activity
    earlier is kept, not silently skipped just because the single column
    this function can see happens to be 0.

    Args:
        df: DataFrame with description in the first column and a value column
            somewhere after it -- NOT necessarily immediately after: the real
            caller (build_dataframe_variants_from_normalized_results) passes
            projection_df, whose second column is INTERNAL_ROW_KEY
            ("__source_row_idx", a bookkeeping row index), with the actual
            value column third. Blindly taking columns[1] silently checked
            that row-index column instead -- always a small positive int, so
            every row passed the "non-zero" test regardless of its real
            value, making this filter a no-op for genuinely-zero rows in
            production. Now explicitly skips INTERNAL_ROW_KEY when picking
            the value column.
        tolerance: Absolute value threshold treated as zero
        copy: False when the caller built df for this call alone (the variant builder): the copy taken first is skipped; the rows are
            chosen with .loc, which makes the frame that is returned, so df is not written to either way.

    Returns:
        Filtered DataFrame containing only meaningful numeric rows
    """
    if df is None or df.empty or len(df.columns) < 2:
        return df

    filtered_df = df.copy() if copy else df
    desc_col = filtered_df.columns[0]
    value_col = next((c for c in filtered_df.columns[1:] if c != INTERNAL_ROW_KEY), None)
    if value_col is None:
        return filtered_df
    numeric_values = pd.to_numeric(filtered_df[value_col], errors='coerce')
    row_types_by_description = filtered_df.attrs.get("row_types_by_description", {})
    any_period_nonzero_by_description = filtered_df.attrs.get("any_period_nonzero_by_description", {})
    preserved_zero_rows = filtered_df[desc_col].astype(str).map(
        lambda value: row_types_by_description.get(str(value), "") in {"subtotal", "total"}
    )
    had_activity_some_period = filtered_df[desc_col].astype(str).map(
        lambda value: bool(any_period_nonzero_by_description.get(str(value), False))
    )
    keep_mask = (
        preserved_zero_rows
        | had_activity_some_period
        | (numeric_values.notna() & (numeric_values.abs() >= tolerance))
    )
    return filtered_df.loc[keep_mask].reset_index(drop=True)


def _detect_report_language_from_profiles(profiles):
    english_count = 0
    chinese_count = 0
    for profile in profiles.values():
        sample = " ".join(
            str(value or "")
            for value in (
                profile.get("sheet_name"),
                profile.get("title"),
                *profile.get("stage_labels", []),
            )
        )
        if re.search(r'[\u4e00-\u9fff]', sample):
            chinese_count += 1
        else:
            english_count += 1
    if english_count + chinese_count == 0:
        return None
    return 'Eng' if english_count >= chinese_count else 'Chi'


def detect_databook_language(databook_path: str) -> Optional[str]:
    """Cheap, deterministic language detection ('Eng'/'Chi') from sheet
    profiles alone -- the same signal extract_normalized_data_from_excel
    uses internally (see resolver_language above), but skips mapping
    resolution and row normalization so it's fast enough to run as soon as
    a file is selected, before the user commits to a full Process click.
    Returns None if profiling fails or no sheet has any title/stage-label
    text to go on."""
    try:
        profiles = profile_workbook(databook_path)
    except Exception:
        return None
    return _detect_report_language_from_profiles(profiles)


def build_dataframes_from_normalized_results(
    normalized_results,
    workbook_list,
    report_language,
    filter_details=True,
    keep_zero_rows=False,
    variant: str = "default",
):
    """Build legacy dataframe outputs from normalized schedule payloads."""
    variants = build_dataframe_variants_from_normalized_results(
        normalized_results=normalized_results,
        workbook_list=workbook_list,
        report_language=report_language,
        variant_specs=[
            {
                "name": variant,
                "variant": variant,
                "filter_details": filter_details,
                "keep_zero_rows": keep_zero_rows,
            }
        ],
    )
    result = variants.get(variant, {})
    return result.get("dfs", {}), result.get("workbook_list", [])


def build_dataframe_variants_from_normalized_results(
    normalized_results,
    workbook_list,
    report_language,
    variant_specs,
):
    """Build one or more dataframe variants while traversing normalized sheets once."""
    if not variant_specs:
        return {}

    prepared_specs = []
    for spec in variant_specs:
        spec_name = str(spec.get("name") or spec.get("variant") or "").strip()
        if not spec_name:
            continue
        prepared_specs.append(
            {
                "name": spec_name,
                "variant": str(spec.get("variant") or "default"),
                "filter_details": bool(spec.get("filter_details", True)),
                "keep_zero_rows": bool(spec.get("keep_zero_rows", False)),
                "dfs": {},
                "workbook_list": [],
            }
        )

    if not prepared_specs:
        return {}

    variant_key_map = {
        "default": "projection_df",
        "original": "projection_df_original",
        "annualized": "projection_df_annualized",
        "analysis": "prompt_analysis_df",
    }

    for sheet in workbook_list:
        normalized = normalized_results.get(sheet)
        if not normalized:
            continue
        display_key = str(normalized.get("display_key") or sheet).strip() or str(sheet)
        for spec in prepared_specs:
            projection_key = variant_key_map.get(spec["variant"], "projection_df")
            source_df = normalized.get(projection_key)
            if source_df is None:
                source_df = normalized.get("projection_df")
            if source_df is None:
                continue

            # extracted_df is this loop's own copy, so the three steps below need not copy it again (each copy of a frame whose attrs hold
            # other frames copies those as well: 5.0 s of the 5.4 s this function took on a real book, 2026-12-08)
            extracted_df = source_df.copy()
            if extracted_df is None or extracted_df.empty:
                continue

            if not spec["keep_zero_rows"]:
                extracted_df = filter_zero_value_rows(extracted_df, copy=False)

            if spec["filter_details"]:
                extracted_df = filter_detail_accounts(extracted_df, copy=False)

            if extracted_df is None or extracted_df.empty:
                continue

            derived_attrs = dict(extracted_df.attrs)
            extracted_df.attrs.update(source_df.attrs)
            extracted_df.attrs.update(derived_attrs)
            extracted_df.attrs["report_language"] = report_language
            extracted_df.attrs["source_sheet_name"] = str(sheet)
            extracted_df.attrs["display_key"] = display_key

            if report_language and len(extracted_df.columns) > 1:
                extracted_df = add_language_display_columns(extracted_df, report_language, copy=False)
                post_format_attrs = dict(extracted_df.attrs)
                extracted_df.attrs.update(source_df.attrs)
                extracted_df.attrs.update(post_format_attrs)
                extracted_df.attrs["report_language"] = report_language
                extracted_df.attrs["selected_variant"] = source_df.attrs.get(
                    "selected_variant",
                    spec["variant"],
                )
                extracted_df.attrs["source_sheet_name"] = str(sheet)
                extracted_df.attrs["display_key"] = display_key

            if spec["variant"] == "analysis" and normalized.get("prompt_analysis_df") is not None:
                # The analysis variant IS the prompt_analysis_df, so schedules.py
                # deliberately strips that key from its own attrs (see the comment at
                # the end of _build_normalized_schedule: a frame referencing ITSELF
                # made .copy() recurse forever on Python 3.13+). The side effect was
                # that everything gating on attrs["prompt_analysis_df"] -- the
                # analysis-periods section, trend_summary/significant_movements and
                # all of _composition_guidance -- rendered nothing for this variant.
                # Attaching the ORIGINAL unfiltered source_df is a different object
                # whose own attrs lack the key, so there is no cycle; detail_default
                # and detail_original have carried a nested frame in production for
                # a long time. Filtered rows must NOT be used here: filter_detail_
                # accounts drops exactly the component rows, and the *_formatted
                # string columns crash build_trend_summary's float().
                # Guarded on the key being present in the normalized payload because
                # source_df falls back to projection_df above, and projection_df's
                # attrs DO carry prompt_analysis_df -- attaching that would rebuild
                # the cycle. Measured on four real databooks (24/24, 26/26, 19/19,
                # 27/27 accounts): nothing was skipped. The "Non-operating income
                # has no prompt_analysis_df" case the plan predicted turned out to
                # be a probe artifact -- that sheet's display_key carries a
                # trailing space, which the probe did not strip and this function
                # does (:255) -- so the guard stays anyway, on the real condition.
                extracted_df.attrs["prompt_analysis_df"] = source_df
            spec["dfs"][display_key] = extracted_df.reset_index(drop=True)
            spec["workbook_list"].append(display_key)

    return {
        spec["name"]: {
            "dfs": spec["dfs"],
            "workbook_list": spec["workbook_list"],
        }
        for spec in prepared_specs
    }


def _merge_normalization_error_reasons(resolution: Dict[str, Any], profiles: Dict[str, Dict[str, Any]]) -> None:
    """Add a `normalization_error` entry to resolution["unresolved_sheets"] for
    every sheet that resolved to a mapping key and then failed to normalize.

    Done here rather than in resolve_workbook_mappings because
    normalization_errors does not exist yet when that function returns -- it is
    created and filled in by the ThreadPoolExecutor loop above. A sheet in this
    state is genuinely unresolved from the deliverable's point of view: it holds
    an account nobody will ever see.
    """
    errors = resolution.get("normalization_errors") or {}
    if not errors:
        return
    entries = list(resolution.get("unresolved_sheets") or [])
    already_listed = {
        entry.get("sheet_name") for entry in entries if isinstance(entry, dict)
    }
    sheet_to_mapping_key = {
        info.get("sheet_name"): mapping_key
        for mapping_key, info in (resolution.get("resolved") or {}).items()
    }
    for sheet_name, detail in errors.items():
        if sheet_name in already_listed:
            continue
        profile = profiles.get(sheet_name) or {}
        entries.append(
            {
                "sheet_name": sheet_name,
                "sheet_kind": profile.get("sheet_kind"),
                "title": profile.get("title"),
                "stage_labels": list(profile.get("stage_labels") or []),
                "date_labels": list(profile.get("date_labels") or []),
                "unit_markers": list(profile.get("unit_markers") or []),
                "is_hidden": bool(profile.get("is_hidden")),
                "best_candidate_key": sheet_to_mapping_key.get(sheet_name),
                "best_score": 0.0,
                "best_alias_score": 0.0,
                "floor_missed_by": 0.0,
                "taken_by_sheet": None,
                "reason": "normalization_error",
                "detail": str(detail),
            }
        )
    resolution["unresolved_sheets"] = sorted(entries, key=lambda entry: str(entry.get("sheet_name")))


#: Opt-in reuse of one extraction within a single caller's scope (see
#: reuse_extraction). Off by default: the app re-extracts on every Process Data.
#: Per thread, so --entity-workers entities never share or reset each other's.
_EXTRACTION_REUSE = threading.local()


class reuse_extraction:
    """Within this block, a second identical extract_normalized_data_from_excel
    call gets a deep copy of the first one's result instead of redoing it.

    inspect_databook extracts every workbook twice -- once for its free
    sections 1-4, once inside process_workbook_data for the AI run -- with the
    same path, entity, mode and overrides. On a real 49-tab databook that is the
    whole resolve/normalize/digest pass paid twice. A pristine copy is kept and
    a fresh deep copy handed out, so neither caller can see what the other
    mutates (authority overrides, digest reach marks).
    """

    def __enter__(self):
        self._previous = getattr(_EXTRACTION_REUSE, "cache", None)
        _EXTRACTION_REUSE.cache = {}
        return self

    def __exit__(self, *exc):
        _EXTRACTION_REUSE.cache = self._previous
        return False


def _with_layout(sheet_df, layout, probe=None):
    if sheet_df is None or not layout:
        return sheet_df
    from ..sources.layout import apply_layout
    return apply_layout(sheet_df, layout, probe)


def extract_normalized_data_from_excel(databook_path, mode="All", entity_name=None, mapping_overrides=None, layout_overrides=None):
    """
    Build integrity-aware normalized schedule payloads for the workbook.

    Returns:
        Tuple of (normalized_results, workbook_list, overall_result_type, report_language, resolution)
    """
    cache = getattr(_EXTRACTION_REUSE, "cache", None)
    if cache is None:
        return _extract_normalized_data_from_excel(databook_path, mode, entity_name, mapping_overrides, layout_overrides)
    import copy
    try:
        key = (os.path.abspath(str(databook_path)), os.path.getmtime(databook_path), mode,
               entity_name or "", repr(sorted((mapping_overrides or {}).items())), repr(sorted((layout_overrides or {}).items())))
    except OSError:
        return _extract_normalized_data_from_excel(databook_path, mode, entity_name, mapping_overrides, layout_overrides)
    if key in cache:
        result = copy.deepcopy(cache[key])
        timings = (result[4] or {}).get("timings") if isinstance(result[4], dict) else None
        if isinstance(timings, dict):
            result[4]["timings"] = {"reused_extraction": 0.0}
        return result
    result = _extract_normalized_data_from_excel(databook_path, mode, entity_name, mapping_overrides, layout_overrides)
    cache[key] = copy.deepcopy(result)
    return result


def _extract_normalized_data_from_excel(databook_path, mode="All", entity_name=None, mapping_overrides=None, layout_overrides=None):
    overall_started = time.perf_counter()
    profiles_started = time.perf_counter()
    # Read first, on its own clock: pandas parsing every sheet (a 科目余额表 of
    # ~12k rows included) is a separate cost from profiling them.
    load_workbook_frames(databook_path)
    _read_at = time.perf_counter()
    # FDD Agent 2.0 (2026-12-22): the frames of this report's own company, another company's cells emptied (workbook/scope.py). A tab that holds
    # no table of it was read from the first table on it, a sister company's; what a sister's table says beside an account became its notes.
    from .scope import own_frames
    workbook_frames, profiles = own_frames(databook_path, entity_name)
    _profiled_at = time.perf_counter()
    # Pre-warm the indent-signal index synchronously, in this (single) thread,
    # BEFORE the ThreadPoolExecutor below fans normalize_financial_schedule
    # out across worker threads -- normalize_financial_schedule's indent-based
    # reclassification reads this cache but must never be the one to trigger
    # its first (openpyxl-touching) computation from inside a worker thread.
    _build_indent_signal_index(databook_path)
    # Per-stage wall time, carried on `resolution` so every caller can print
    # where the pre-AI minutes went (a Portfolio III run spent ~30 of them here
    # with no way to tell which stage).
    timings: Dict[str, float] = {"read_sheets": _read_at - profiles_started,
                                 "profile": _profiled_at - _read_at,
                                 "style_index": time.perf_counter() - _profiled_at}
    logger.debug("Profiled workbook %s in %.2fs", os.path.basename(databook_path), timings["profile"])
    resolver_language = _detect_report_language_from_profiles(profiles) or "Eng"

    resolution_started = time.perf_counter()
    resolution = resolve_workbook_mappings(
        databook_path,
        profiles=profiles,
        workbook_frames=workbook_frames,
        mapping_overrides=mapping_overrides,
        language=resolver_language,
    )
    timings["resolve"] = time.perf_counter() - resolution_started
    logger.debug("Resolved workbook mappings for %s in %.2fs", os.path.basename(databook_path), timings["resolve"])
    mappings = load_mapping(package_file_path('mappings.yml'))
    dynamic_mappings = resolution.get("dynamic_mappings") or {}
    resolution.setdefault("normalization_errors", {})

    normalized_results = {}
    workbook_list = []
    entity_scopes = []

    # Build work items first, deduped by sheet_name. Then normalize in parallel —
    # each call is CPU-bound DataFrame work on independent sheets, so threads
    # scale well and the I/O (workbook_frames) is already cached.
    seen_sheets: set[str] = set()
    work_items: list[tuple[str, Dict[str, Any], Dict[str, Any], Optional[str]]] = []
    for mapping_key, resolved in resolution.get("resolved", {}).items():
        mapping_config = mappings.get(mapping_key, {}) or dynamic_mappings.get(mapping_key, {}) or {}
        mapping_type = mapping_config.get("type") or resolved.get("type")
        if mode != "All" and mapping_type != mode:
            continue
        sheet_name = resolved["sheet_name"]
        if sheet_name in seen_sheets:
            continue
        seen_sheets.add(sheet_name)

        statement_type = mapping_type
        if mapping_type == "IS" and not (
            resolved.get("matched_alias") or str(resolved.get("resolution_method") or "").startswith("manual_")
        ):
            statement_type = None
        work_items.append((mapping_key, resolved, mapping_config, statement_type))

    def _normalize_one(item):
        mapping_key, resolved, mapping_config, statement_type = item
        sheet_name = resolved["sheet_name"]
        def _normalize(frame):
            return normalize_financial_schedule(
                workbook_path=databook_path,
                sheet_name=sheet_name,
                profile=profiles.get(sheet_name),
                sheet_df=frame,
                statement_type=statement_type,
            )
        try:
            # a person's (or the agent's, approved) reading of the tab: which column is the item and which the category, and/or the heading
            # rows of its ready-made block as categories. Labels are rewritten in a copy of the cells, the figures are not touched
            # (agent/layout.py); block_headings first reads the tab as it is to find the block.
            frame = _with_layout(workbook_frames.get(sheet_name), (layout_overrides or {}).get(sheet_name),
                                 lambda f: ((_normalize(f) or {}).get("projection_df").attrs or {}).get("presentation_detail_table"))
            normalized = _normalize(frame)
            return mapping_key, sheet_name, normalized, mapping_config, resolved, None
        except Exception as exc:
            return mapping_key, sheet_name, None, mapping_config, resolved, str(exc)

    normalize_started = time.perf_counter()
    if work_items:
        import multiprocessing
        from concurrent.futures import ThreadPoolExecutor
        max_workers = max(1, min(multiprocessing.cpu_count(), len(work_items)))
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = [executor.submit(_normalize_one, item) for item in work_items]
            # read in the order the sheets were submitted, not the order they finished: as_completed made the account order of every
            # run depend on thread timing (the dict below, then dfs, the writing order and the summary band's first accounts)
            for future in futures:
                mapping_key, sheet_name, normalized, mapping_config, resolved, err = future.result()
                if err:
                    resolution["normalization_errors"][sheet_name] = err
                    continue
                mapping_type = mapping_config.get("type") or resolved.get("type")
                normalized_results[sheet_name] = {
                    **normalized,
                    "mapping_key": mapping_key,
                    "category": mapping_config.get("category") or resolved.get("category"),
                    "type": mapping_type,
                    "display_key": (
                        mapping_key
                        if (
                            str(resolved.get("resolution_method") or "").startswith("manual_")
                            or bool(resolved.get("dynamic_mapping") or mapping_config.get("dynamic_mapping"))
                        )
                        else sheet_name
                    ),
                    "dynamic_mapping_context": {
                        "dynamic_mapping": bool(resolved.get("dynamic_mapping") or mapping_config.get("dynamic_mapping")),
                        "accounting_nature": (
                            mapping_config.get("accounting_nature")
                            or resolved.get("accounting_nature")
                            or mapping_config.get("category")
                            or resolved.get("category")
                            or ""
                        ),
                        "category": mapping_config.get("category") or resolved.get("category"),
                        "type": mapping_type,
                    },
                }
                workbook_list.append(sheet_name)
                entity_scopes.append((profiles.get(sheet_name) or {}).get("entity_scope", "single"))

    timings["normalize"] = time.perf_counter() - normalize_started
    _merge_normalization_error_reasons(resolution, profiles)
    semantic_started = time.perf_counter()
    # Built HERE, not in process_workbook_data: the CLI's free diagnostic path
    # never calls process_workbook_data (that call sits inside `if run_ai:`), so
    # hanging the profile there would make it unbuildable without a ~12-minute
    # paid run. This function is crossed exactly once by both entry points, and
    # databook_path/profiles/workbook_frames/resolution are all already in scope.
    # Carried on `resolution` because it already rides everywhere the caller
    # needs it and the addition is purely additive -- nothing is written to disk,
    # and nothing here survives the run.
    resolution["workbook_profile"] = build_workbook_semantic_profile(
        workbook_path=databook_path,
        profiles=profiles,
        resolution=resolution,
        workbook_frames=workbook_frames,
    )
    # Every non-empty cell of every sheet, mapped or not (digest.py). Same seam
    # and the same reason as the profile above. Reach is marked later, once
    # the frames the model reads exist (flow.py, and again in the pipeline
    # after the subtable settlement).
    timings["semantic_profile"] = time.perf_counter() - semantic_started
    digest_started = time.perf_counter()
    try:
        from .digest import build_workbook_digest
        resolution[DIGEST_KEY] = build_workbook_digest(databook_path, profiles, resolution, workbook_frames)
    except Exception as exc:  # a record of the workbook, never a gate on reading it
        logger.warning("Workbook digest skipped for %s: %s", os.path.basename(databook_path), exc)

    # A tab that holds nothing of the report's company reads as an empty one: the map says why (V2, 2026-12-22).
    from .visibility import left_out
    for sheet_name, frame in workbook_frames.items():
        entry = ((resolution.get(DIGEST_KEY) or {}).get("sheets") or {}).get(sheet_name)
        theirs = left_out(frame).theirs
        if theirs and entry and not entry["texts"] and not entry["cells"]["r"]:
            whose = next((name for *_at, name in theirs if name), "another company")
            why = f"its tables are {whose}'s, and none of them the report's own company's"
            resolution["normalization_errors"][sheet_name] = why
            entry.update(status="unmapped", accounts=[], reason=why, other_entity=whose)

    timings["digest"] = time.perf_counter() - digest_started
    resolution["timings"] = timings
    overall_result_type = 'multiple' if any(scope == 'multiple' for scope in entity_scopes) else 'single'
    report_language = _detect_report_language_from_profiles(profiles)
    logger.debug(
        "Normalized %s sheets from %s in %.2fs",
        len(workbook_list),
        os.path.basename(databook_path),
        time.perf_counter() - overall_started,
    )
    return normalized_results, workbook_list, overall_result_type, report_language, resolution


def extract_data_from_excel(databook_path, entity_name, mode="All", filter_details=True, keep_zero_rows=False, return_resolution=False, mapping_overrides=None):
    """
    Extract data from Excel file and determine language.
    
    Args:
        databook_path: Path to Excel file
        entity_name: Name of entity to extract
        mode: Filter mode ('All', 'Assets', 'Liabilities', 'Equity', 'Income', 'Expenses')
        filter_details: Whether to filter out detail sub-accounts (default: True)
        keep_zero_rows: Whether to preserve zero-value and header/detail rows (default: False)
    
    Returns:
        Tuple of (final_dfs, final_workbook_list, overall_result_type, report_language)
    """
    normalized_results, workbook_list, overall_result_type, report_language, resolution = extract_normalized_data_from_excel(
        databook_path=databook_path,
        mode=mode,
        entity_name=entity_name,
        mapping_overrides=mapping_overrides,
    )

    final_dfs, final_workbook_list = build_dataframes_from_normalized_results(
        normalized_results=normalized_results,
        workbook_list=workbook_list,
        report_language=report_language,
        filter_details=filter_details,
        keep_zero_rows=keep_zero_rows,
    )

    if not final_workbook_list:
        overall_result_type = 'None'

    if return_resolution:
        return final_dfs, final_workbook_list, overall_result_type, report_language, resolution
    return final_dfs, final_workbook_list, overall_result_type, report_language
# --- end workbook/databook.py ---
