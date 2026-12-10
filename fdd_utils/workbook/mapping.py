from __future__ import annotations

from typing import Any, Dict, Iterable, List, Optional

import pandas as pd

from ..financial_common import load_yaml_file, package_file_path
from ..keyword_registry import SUMMARY_ACCOUNT_SKIP_KEYWORDS


def load_mappings(mappings_path: Optional[str] = None) -> Dict[str, Any]:
    return load_yaml_file(mappings_path or package_file_path("mappings.yml"))


def get_effective_mappings(
    base_mappings: Dict[str, Any],
    resolution: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    effective = dict(base_mappings or {})
    for mapping_key, config in ((resolution or {}).get("dynamic_mappings") or {}).items():
        if mapping_key and isinstance(config, dict):
            effective[mapping_key] = config
    return effective


def should_skip_account_label(account_name: str) -> bool:
    text = str(account_name or "").strip()
    if not text:
        return False

    lowered = text.lower()
    if text.endswith(("合计", "总计", "小计")):
        return True
    if lowered.startswith("total "):
        return True
    return any(keyword in lowered for keyword in SUMMARY_ACCOUNT_SKIP_KEYWORDS)


def normalize_mapping_label(account_name: str) -> str:
    normalized = (account_name or "").strip().lower()
    for suffix in ["：", ":", "（", "）", "(", ")"]:
        normalized = normalized.replace(suffix, "")
    return " ".join(normalized.split())


def iter_account_mappings(mappings: Dict[str, Any]) -> Iterable[tuple[str, Dict[str, Any]]]:
    for mapping_key, config in (mappings or {}).items():
        if str(mapping_key).startswith("_") or not isinstance(config, dict):
            continue
        yield str(mapping_key), config


def find_mapping_key(account_name: str, mappings: Dict[str, Any]) -> str | None:
    """Find the canonical mapping key for an account name or alias."""
    if account_name in mappings:
        return account_name

    normalized_account = normalize_mapping_label(account_name)
    for mapping_key, config in iter_account_mappings(mappings):
        aliases = config.get("aliases", [])
        if account_name in aliases:
            return mapping_key
        normalized_aliases = {normalize_mapping_label(alias) for alias in aliases}
        if normalized_account and normalized_account in normalized_aliases:
            return mapping_key
    return None


def resolved_mapping_keys(resolution: Optional[Dict[str, Any]]) -> Dict[str, str]:
    """{tab name: mapping key} as the resolver decided it. The deck is keyed by the tab (a tab called "S&D expenses", a 31-character tab cut
    short by Excel), and a tab name is not always an alias of the mapping it resolved to: find_mapping_key on the tab name alone drops the
    account from the deck (A portfolio book's "S&D expenses" -> "Selling cost", 2026-12-10)."""
    out: Dict[str, str] = {}
    for key, info in ((resolution or {}).get("resolved") or {}).items():
        if not isinstance(info, dict) or not info.get("mapping_key"):
            continue
        out[str(info.get("sheet_name") or key)] = str(info["mapping_key"])
    return out


def mapping_key_for_account(
    account_name: str,
    mappings: Dict[str, Any],
    resolved_keys: Optional[Dict[str, str]] = None,
    block_title: Optional[str] = None,
) -> str | None:
    """The mapping key of an account, in the order of what is known: the resolver's own answer for the tab, the tab name as a key or alias,
    then the title of the block the tab was read from (an alias such as "Selling and distribution expenses")."""
    resolved = (resolved_keys or {}).get(account_name)
    if resolved and resolved in (mappings or {}):
        return resolved
    found = find_mapping_key(account_name, mappings)
    if found:
        return found
    if block_title and str(block_title).strip():
        return find_mapping_key(str(block_title).strip(), mappings)
    return None


def split_accounts_by_type(
    account_names: List[str],
    mappings: Dict[str, Any],
    dfs: Dict[str, "pd.DataFrame"] | None = None,
) -> tuple[List[str], List[str], List[str]]:
    """Preserve account order while grouping by mapping type.

    Falls back to ``df.attrs["integrity"]["statement_type"]`` when the
    account cannot be found in *mappings*, so dynamically-resolved
    accounts are still classified as BS or IS instead of "other".
    """
    bs_accounts: List[str] = []
    is_accounts: List[str] = []
    other_accounts: List[str] = []

    for account_name in account_names:
        account_type = ""
        mapping_key = find_mapping_key(account_name, mappings)
        if mapping_key:
            account_type = mappings[mapping_key].get("type", "")

        # Fallback: read statement_type from the DataFrame attrs
        if account_type not in ("BS", "IS") and dfs and account_name in dfs:
            df = dfs[account_name]
            integrity = getattr(df, "attrs", {}).get("integrity") or {}
            account_type = integrity.get("statement_type", "")

        if account_type == "BS":
            bs_accounts.append(account_name)
        elif account_type == "IS":
            is_accounts.append(account_name)
        else:
            other_accounts.append(account_name)

    return bs_accounts, is_accounts, other_accounts


# --- end workbook/mapping.py ---
