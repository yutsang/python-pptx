"""The NAV and QoE pages of a book's deck (2026-12-14, agent.nav_qoe): when to make them, finding the tables, and what the delivery says about them.

The first end-to-end slice, so that a ticked box produces pages: the tables come off the databook (workbook/bridges.py), the pages are drawn from them
(pptx/bridge_slides.py) and added to the deck the generator saved. What is not here yet is the commentary: a page says so on its face, and the delivery
lists it, until the evidence contract, the verifier's bridge rules and the writer are in (PLAN_nav_qoe.md, phases 2 to 4).

Two switches, both needed. agent.nav_qoe (config, off) is the kill switch; the tick box "inc NAV&QoE" of the left panel (session.include_bridges) is the
person's choice for this book. With either off nothing here runs: no search, no page, no finding, and the deck is the one it always was.
"""
from __future__ import annotations

from typing import Any, Dict, List, Optional

KINDS = ("QoE", "NAV")


def enabled(session: Any) -> bool:
    """The flag as the session was run with (WorkSession.config; config.yml for a session with no workspace) and the person's tick."""
    if not getattr(session, "include_bridges", False):
        return False
    from . import flag as F
    return bool(F.nav_qoe(getattr(getattr(session, "workspace", None), "config", None)))


def ensure_bridges(session: Any) -> Any:
    """Search the workbook once per reading of it; the answer is kept on the session (bridges.Located). Where the workbook cannot be read there is none."""
    located = getattr(session, "bridge_located", None)
    if located is not None:
        return located
    from ..workbook import bridges as B
    try:
        located = B.locate(session.workbook_path, financials_sheet=str(getattr(session, "financials_sheet", "") or ""))
    except Exception:                                                  # noqa: BLE001 -- the pages are an addition: a book that cannot be searched has none
        located = B.Located()
    session.bridge_located, session.bridges = located, dict(located.bridges)
    return located


def findings_for(located: Any, added: List[Dict[str, Any]], failed: str = "") -> List[tuple]:
    """(code, severity, message) for what the person should know. Nothing is said about a table that was not asked for, because the box was ticked."""
    out: List[tuple] = []
    for kind in KINDS:
        if kind in located.ambiguous:
            out.append(("BRIDGE_AMBIGUOUS", "review", f"more than one tab reads as the {kind} table ({len(located.ambiguous[kind])} of them tie to the Financials); "
                        "no page was made for it, because choosing one would be a guess"))
        elif kind not in located.bridges:
            near = [c for c in located.candidates if c.kind == kind]
            out.append(("BRIDGE_NOT_FOUND", "review", f"no {kind} table was found in the workbook" + (
                " (a tab that looks like one has no CHECK row that reads 0, so it is not taken for one)" if near else "")))
    if failed:
        out.append(("BRIDGE_PAGES_FAILED", "review", f"the NAV and QoE pages could not be added to the deck: {failed}"))
    for page in added:
        if page["hidden_with_figures"]:
            out.append(("BRIDGE_HIDDEN_ROWS", "info", f"the {page['kind']} table hides {len(page['hidden_with_figures'])} row(s) that hold figures and are not on the page: "
                        + "; ".join(page["hidden_with_figures"][:6])))
        if page["commentary_pending"]:
            out.append(("BRIDGE_COMMENTARY_PENDING", "info", f"the {page['kind']} page has its table and no commentary yet"))
        if page["too_many_rows"]:
            out.append(("BRIDGE_TABLE_LONG", "review", f"the {page['kind']} table has {page['rows']} rows; check that it fits the page"))
    return out


def append_to_deck(session: Any, deck_path: str, template_path: str, delivery: Any, language: str, project_name: Optional[str] = None,
                   commentary: Optional[Dict[str, List[str]]] = None) -> List[Dict[str, Any]]:
    """Add the pages to the deck at `deck_path` and put what the person should know into `delivery`. Does nothing, and says nothing, when the box is not ticked
    or the flag is off. Never raises: a failure is a finding."""
    if not enabled(session):
        return []
    located = ensure_bridges(session)
    added: List[Dict[str, Any]] = []
    failed = ""
    if located.bridges:
        try:
            from ..pptx.bridge_slides import append_bridge_slides
            added = append_bridge_slides(deck_path, template_path, located.bridges, language=language, project_name=project_name, commentary=commentary)
        except Exception as exc:                                       # noqa: BLE001
            failed = f"{type(exc).__name__}: {exc}"[:200]
    for code, severity, message in findings_for(located, added, failed):
        delivery.add(code, severity, message)
    return added
