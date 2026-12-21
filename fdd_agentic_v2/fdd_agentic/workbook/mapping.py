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


class ResolvedKeys(dict):
    """{tab name: mapping key} as the resolver decided it; `manual` is the set of tabs a person assigned by hand (those win over everything)."""
    manual: frozenset = frozenset()


def resolved_mapping_keys(resolution: Optional[Dict[str, Any]]) -> ResolvedKeys:
    """The deck is keyed by the tab (a tab called "S&D expenses", a 31-character tab cut short by Excel), and a tab name is not always an alias
    of the mapping it resolved to: find_mapping_key on the tab name alone dropped the account from the deck ("S&D expenses" -> "Selling cost",
    2026-12-10). Tab names are stripped, as the deck's own keys are (a tab "Non-operating income " is "Non-operating income" in the frames)."""
    out = ResolvedKeys()
    manual = set()
    for key, info in ((resolution or {}).get("resolved") or {}).items():
        if not isinstance(info, dict) or not info.get("mapping_key"):
            continue
        name = str(info.get("sheet_name") or key).strip()
        # "manual_override" and "manual_dynamic_override" (a Financials line with no mapping of its own) are both a person's choice.
        by_hand = str(info.get("resolution_method") or "").startswith("manual_")
        # One account per tab, the first the resolver listed: that is the one the workbook is read for (databook.py skips a tab it has seen), so
        # the deck's key for the tab is the same one. A person's choice for a tab takes it from an automatic one.
        if name in out and not (by_hand and name not in manual):
            continue
        out[name] = str(info["mapping_key"])
        if by_hand:
            manual.add(name)
    out.manual = frozenset(manual)
    return out


def mapping_key_for_account(
    account_name: str,
    mappings: Dict[str, Any],
    resolved_keys: Optional[Dict[str, str]] = None,
    block_title: Optional[str] = None,
) -> str | None:
    """The mapping key of an account. In this order: a tab a person assigned by hand; the tab's own name as a key or alias (what the deck did
    before, so nothing that matched changes); the resolver's answer for the tab (what it was dropped for); the title of the block the tab was
    read from. A tab the resolver answered for with a key that is not a mapping gets None, not a guess from its title: the title of a copied tab
    files it under another account (2026-12-10 review)."""
    name = str(account_name or "").strip()
    resolved = (resolved_keys or {}).get(name) or (resolved_keys or {}).get(account_name)
    if resolved and name in getattr(resolved_keys, "manual", ()) and resolved in (mappings or {}):
        return resolved
    found = find_mapping_key(account_name, mappings)
    if found:
        return found
    if resolved:
        return resolved if resolved in (mappings or {}) else None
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
