"""Python's first reading of the Financials, as the lines a report is about. Free, no model, and no search.

Lifted from the first product's `agent/graph.py` at 94c7f03 (inventory, support). What is NOT here is the rest of that module: there, Python searched
the workbook for every line that had no tab, and a second model was asked to supervise the search. Here a line with no tab is listed as exactly that,
and whether to look for it, where and with which words is the report agent's to decide, with the same search tools everything else uses.
"""
from __future__ import annotations

from typing import Any, Dict, List, Optional

from .state import NEW, SKIPPED, SUPPORTED, THIN
from .state import BookState as Survey
from .state import LineState as Line

NOT_FOUND = "Not Found"


def _clean(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _number(value: Any) -> Optional[float]:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def inventory(source: Any) -> List[Line]:
    """The Financials lines, from the reconciliation of the Financials against the tabs: one per row, totals marked skipped."""
    lines: List[Line] = []
    for position, frame in enumerate(getattr(source, "reconciliation", None) or ()):
        if frame is None or getattr(frame, "empty", True) or "Financials_Account" not in frame.columns:
            continue
        for _, row in frame.iterrows():
            name = _clean(row.get("Financials_Account"))
            if not name:
                continue
            tab = _clean(row.get("Tab_Account"))
            skipped = _clean(row.get("Mapping_Status")) == "Skipped" or tab == "-"
            lines.append(Line(statement="IS" if position == 1 else "BS", name=name, period=_clean(row.get("Date")), value=_number(row.get("Financials_Value")),
                              tab="" if skipped or tab == NOT_FOUND else tab, mapping_key=_clean(row.get("Mapping_Key")), match=_clean(row.get("Match")),
                              status=SKIPPED if skipped else NEW))
    return lines


def support(source: Any, line: Line) -> Dict[str, int]:
    """A line with a tab: what the tab holds under it, counted from the contract the session already built. Nothing is read again."""
    contract = (getattr(source, "contracts", None) or {}).get(line.tab)
    if contract is None:
        return {"detail_lines": 0, "supporting_lines": 0, "notes": 0}
    basis: Dict[str, int] = {}
    for fact in contract.facts:
        basis[str(fact.get("basis") or "")] = basis.get(str(fact.get("basis") or ""), 0) + 1
    return {"detail_lines": basis.get("raw_schedule", 0), "supporting_lines": basis.get("supporting_table", 0), "notes": len(contract.notes)}


def run_survey(source: Any, **_ignored: Any) -> Survey:
    """The lines of the Financials, each with what its tab holds. A line with no tab stays `new` and says so in its gaps: an observation, not a verdict."""
    survey = Survey(lines=inventory(source))
    for line in survey.lines:
        if line.status == SKIPPED:
            continue
        if not line.tab:
            line.gaps.append("no schedule tab was matched to this line: the Financials figure is all Python read for it")
            continue
        line.support = support(source, line)
        thin = line.support.get("detail_lines", 0) <= 2 and not line.support.get("supporting_lines") and not line.support.get("notes")
        line.status = THIN if thin else SUPPORTED
        if thin:
            line.gaps.append("the tab gives a total and little else: no composition and no note were read under it")
    survey.trail.append({"step": 0, "node": "inventory", "line": "", "did": f"listed {len(survey.lines)} rows of the Financials", "gate": ""})
    return survey
