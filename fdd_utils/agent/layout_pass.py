"""agent.autoapply_wide: the book's tabs are read for a better layout before any paragraph is written (2026-12-12).

The harness's autoapply (harness.autoapply) applies a reading the agent proposed on the review page, when the tab already ties. In a whole-book run
nobody proposes anything before the paragraphs are written, so a tab whose first column repeats ("Group A" over twenty customers) is written about as
twenty rows of one label. The owner's direction (2026-12-12): let the agent take the decision a person would take on the page, and keep Python's check.

For each account in scope, before its paragraph:
  1. Python describes the tab (layout.describe_account). A tab that has a layout in force, or whose labels do not repeat, is left alone.
  2. Python's own suggestion (an item column and a category column) is the reading; with none, and with repeated labels, the agent is shown the columns
     and chooses the two (one call, the primary model); what it names is read by Python (layout.propose_layout), and a reading that does not take the
     repeats down is not applied.
  3. The reading is applied through harness.autoapply(wide=True): it moves labels only, every account's totals are read again after it, and the reading
     is taken back, with the reason, when any moved. A reading that was refused or taken back is not tried again in the session.
The agent decides which column is the item; Python decides whether the book still adds up. Nothing here writes a figure.
"""
from __future__ import annotations

import json
import re
from typing import Any, Dict, List, Optional

from . import harness as H
from . import layout as LY
from . import routing as R

MAX_COLUMNS_SHOWN = 14
MAX_ROWS_SHOWN = 12
MAX_OUT = 500

SYSTEM = (
    "You read the tab of a financial due diligence workbook before its paragraph is written. The tab's label column repeats (the same words on several\n"
    "rows), so the rows cannot be told apart in the report. Choose which column holds the ITEM (the thing each row is: a counterparty, a contract, a\n"
    "loan) and which holds the CATEGORY (the group it sits under), by column letter as the profile shows them. Choose an item column only when its\n"
    "text mostly differs from row to row; say none when no column does. Python reads what you choose and applies it only when it takes the repeats\n"
    'down and no total of the book moves. Reply with ONE JSON object: {"item_col": "C", "category_col": "B", "why": "..."} or {"none": true, "why": "..."}.\n'
    'category_col may be "" when there is no group column.'
)


def _profile(described: Dict[str, Any]) -> str:
    lines = [f"TAB {described.get('sheet')} (the account {described.get('account')}), {described.get('rows_read')} rows read, label column as read:"]
    for c in (described.get("columns") or [])[:MAX_COLUMNS_SHOWN]:
        lines.append(f"  {c['col']}: header {c.get('header')!r}, {c['text_rows']} text rows ({c['distinct_text']} different), {c['number_rows']} figures, "
                     f"{c['role'] or 'empty'}" + (f", e.g. {c['examples']}" if c.get("examples") else ""))
    repeated = described.get("repeated_labels") or []
    lines.append("REPEATED LABELS: " + ", ".join(f"{x['label']!r} x{x['times']}" for x in repeated[:6]))
    shown = (described.get("rows") or [])[:MAX_ROWS_SHOWN]
    lines.append("FIRST ROWS AS READ: " + "; ".join(f"r{r['excel_row']} {str(r['label'])[:24]!r}" for r in shown))
    return "\n".join(lines)


def _asked(work: Any, key: str, described: Dict[str, Any]) -> Optional[Dict[str, str]]:
    """The agent's choice of item and category column for `key`, or None (no model, no answer, or `none`)."""
    try:
        router = work._router()
        reply = router.call_as(R.ROLE_PRIMARY, SYSTEM, _profile(described) + "\n\nYour JSON object:", MAX_OUT, "layout")
    except Exception as exc:                                                 # noqa: BLE001 -- the pass is an addition: the paragraph is written without it
        H.log_event(work.source, "layout_pass", account=key, asked=True, error=f"{type(exc).__name__}: {str(exc)[:160]}")
        return None
    text = str((reply or {}).get("content") or "")
    match = re.search(r"\{.*\}", text, re.S)
    try:
        data = json.loads(match.group(0)) if match else {}
    except ValueError:
        data = {}
    if not isinstance(data, dict) or data.get("none") or not str(data.get("item_col") or "").strip():
        return None
    return {"item_col": str(data.get("item_col") or "").strip().upper(), "category_col": str(data.get("category_col") or "").strip().upper(),
            "block_headings": False}


def run(work: Any, accounts: List[str]) -> Dict[str, Any]:
    """{account: {"applied": bool, "by": "python"|"agent", "why": ...}} for the accounts that were looked at. Never raises."""
    out: Dict[str, Any] = {}
    for key in accounts:
        try:
            out[key] = _one(work, key)
        except Exception as exc:                                             # noqa: BLE001 -- one tab that cannot be read must not stop the book
            out[key] = {"applied": False, "why": f"{type(exc).__name__}: {str(exc)[:160]}"}
        if out[key].get("why") == "nothing to do":
            out.pop(key)
    H.log_event(work.source, "layout_pass_done", accounts=len(accounts), applied=sum(1 for v in out.values() if v.get("applied")),
                reverted=sum(1 for v in out.values() if v.get("reverted")), looked=len(out))
    return out


def _one(work: Any, key: str) -> Dict[str, Any]:
    source = work.source
    described = LY.describe_account(source, key, rows=40)
    if described.get("layout_in_force") or not described.get("columns"):
        return {"applied": False, "why": "nothing to do"}
    suggestion = described.get("suggestion")
    block_only = bool(suggestion and not suggestion.get("item_col") and suggestion.get("block_headings"))
    repeated = described.get("repeated_labels") or []
    if not suggestion and len(repeated) < 2:
        return {"applied": False, "why": "nothing to do"}
    by = "python"
    if not suggestion:
        by = "agent"
        suggestion = _asked(work, key, described)
        if not suggestion:
            H.log_event(source, "layout_pass", account=key, asked=True, applied=False, why="the agent chose no column")
            return {"applied": False, "by": by, "why": "the agent chose no column"}
    try:
        proposal = LY.propose_layout(source, key, suggestion.get("item_col", ""), suggestion.get("category_col", ""), bool(suggestion.get("block_headings")))
    except ValueError as exc:
        H.log_event(source, "layout_pass", account=key, by=by, applied=False, why=str(exc)[:160])
        return {"applied": False, "by": by, "why": str(exc)[:160]}
    if by == "agent" and not block_only and proposal["repeated_after"] >= proposal["repeated_before"]:
        # the agent's choice is held to the one thing Python can measure: the repeats must come down
        H.log_event(source, "layout_pass", account=key, by=by, applied=False, why="the reading does not take the repeated labels down")
        return {"applied": False, "by": by, "why": "the reading does not take the repeated labels down"}
    source.proposals[key] = proposal
    result = H.autoapply(work, key, wide=True)
    H.log_event(source, "layout_pass", account=key, by=by, applied=bool(result.get("applied")), reverted=bool(result.get("reverted")), why=result.get("why", ""))
    return {**result, "by": by}
