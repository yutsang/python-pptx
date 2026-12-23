"""Tools for the template, the layout, the check of the report and the handing over.

read_template says what the pages hold. preview_report renders a trial deck through the real renderer and measures it, so the agent can cut,
move or rearrange on evidence of the layout and not on a guess. check_report is the delivery check, run on request. submit_report hands the
report over: Python then decides the delivery status, whatever the agent thinks of its own work."""
from __future__ import annotations

import time
from pathlib import Path
from typing import Any, Dict, List

from ..errors import ToolError
from ..report import checks as K
from ..report import render as R
from ..runtime.registry import CONTROL, READ, Tool, obj

PLAYBOOKS = Path(__file__).resolve().parents[1] / "playbooks"


def read_template(session: Any, args: Dict[str, Any]) -> Dict[str, Any]:
    return R.template_facts(session)


def preview_report(session: Any, args: Dict[str, Any]) -> Dict[str, Any]:
    layout = R.preview(session)
    out = {k: layout[k] for k in ("slides", "pages", "tables", "bridge_pages", "problems", "measured_with", "note") if layout.get(k) not in (None, [], {})}
    out["problems"] = layout.get("problems") or []
    if layout.get("slides") and not layout.get("tables"):
        out["tables"] = "none: no account of this report has a breakdown table the renderer can draw"
    if not out["problems"] and layout.get("slides"):
        out["verdict"] = "no overflow and no overlap measured"
    return out


def check_report(session: Any, args: Dict[str, Any]) -> Dict[str, Any]:
    check = K.check_report(session)
    return {"status_if_exported_now": check["status"], "counts": check["counts"],
            "findings": [{k: f[k] for k in ("severity", "code", "section", "sections", "message") if f.get(k)} | ({"you_can_fix": True} if f.get("fixable") else {})
                         for f in check["findings"][:60]],
            "sections": check["sections"],
            "note": "blocked: a paragraph no longer holds; review: a person must look; info: recorded. Python decides the status, from this list."}


def submit_report(session: Any, args: Dict[str, Any]) -> Dict[str, Any]:
    check = K.check_report(session)
    scope = session.edit_scope

    def in_hand(finding: Dict[str, Any]) -> bool:
        # a partial rewrite can only put right what it may change: a section outside its scope is not in the agent's hands in this run
        if scope is None:
            return True
        return any(key in scope for key in [finding.get("section")] + list(finding.get("sections") or []) if key)

    fixable = [f for f in check["findings"] if f.get("fixable") and in_hand(f)]
    if fixable and not args.get("leave_open"):
        return {"accepted": False, "status_if_exported_now": check["status"],
                "still_in_your_hands": [{k: f[k] for k in ("code", "section", "sections", "message") if f.get(k)} for f in fixable[:30]],
                "note": "deal with these, or submit again with leave_open: true to hand the report over as it is (the delivery will list them)"}
    session.report.submitted = {"at": time.strftime("%Y-%m-%dT%H:%M:%S"), "note": str(args.get("note") or "")[:1200],
                                "left_open": [f"{f['code']} {f.get('section') or ''}".strip() for f in fixable], "revision": session.report.revision}
    return {"accepted": True, "status": check["status"], "counts": check["counts"],
            "note": "the report is handed over; Python exports it with this status and its reasons"}


def read_playbook(session: Any, args: Dict[str, Any]) -> Dict[str, Any]:
    names = sorted(p.stem for p in PLAYBOOKS.glob("*.md"))
    name = str(args.get("name") or "").strip()
    if not name:
        return {"playbooks": names, "account_reference": "name `account:<account>` for the team's reference sentences and usual length of one account's paragraph"}
    if name.lower().startswith("account:"):
        from ..financial_common import load_yaml_file
        from ..workbook import mapping_key_for_account
        account = session.evidence.account_key(name.split(":", 1)[1])
        mappings = session.source.mappings or {}
        try:
            key = mapping_key_for_account(account, mappings, None)
        except Exception:                                                    # noqa: BLE001
            key = None
        entry = mappings.get(key) if key else None
        out: Dict[str, Any] = {"account": account}
        if isinstance(entry, dict):
            patterns = entry.get("patterns")
            if patterns:
                out["reference_sentences"] = patterns if isinstance(patterns, (list, dict)) else str(patterns)
            out["type"], out["category"] = entry.get("type"), entry.get("category")
        try:
            lengths = (load_yaml_file(str(Path(__file__).resolve().parents[1] / "report_lengths.yml")) or {}).get("accounts") or {}
            sample = lengths.get(key) or lengths.get(account)
            if sample:
                out["characters_in_a_finished_chinese_report"] = sample
        except Exception:                                                    # noqa: BLE001
            pass
        out["note"] = "reference sentences show the kind of paragraph the team writes for this account: its shape, not its figures or its wording"
        return out
    # 2026-12-22, the review of 054aca1: the name was joined to the folder and read, so an absolute path (or one with ..) read any Markdown
    # file on the machine into the next request. A playbook is one of the names listed above, and nothing else.
    if name not in names:
        raise ToolError("UNKNOWN_PLAYBOOK", f"there is no playbook '{name[:80]}'", {"playbooks": names})
    path = (PLAYBOOKS / f"{name}.md").resolve()
    if path.parent != PLAYBOOKS.resolve():
        raise ToolError("UNKNOWN_PLAYBOOK", f"there is no playbook '{name[:80]}'", {"playbooks": names})
    return {"name": name, "text": path.read_text(encoding="utf-8")}


TOOLS: List[Tool] = [
    Tool("read_template", "The template the deck is drawn on: its pages, the commentary slots of each with the lines and characters they hold, and how accounts, "
                          "tables and the QoE/NAV pages are placed.", obj({}), read_template, READ),
    Tool("preview_report", "Render a trial deck of the report as it stands and measure it: how full every slot is, where each account landed, which tables were drawn, "
                           "and every overflow or overlap. Use it to decide what to shorten, which table to hide or show, and whether the pages work.",
         obj({}), preview_report, CONTROL),
    Tool("check_report", "The delivery check, on request: what would be blocked, what a person would have to review, what is recorded, and the state of every section.",
         obj({}), check_report, CONTROL),
    Tool("submit_report", "Hand the report over. If something is still in your hands (a section not dealt with, a paragraph that no longer holds, a layout problem) "
                          "the answer lists it and the report stays open; `leave_open: true` hands it over as it is. Python then decides the delivery status.",
         obj({"note": {"type": "string", "description": "what you did, what you could not establish, what a reviewer should look at first"},
              "leave_open": {"type": "boolean"}}), submit_report, CONTROL, hands_over=True),
    Tool("read_playbook", "Guidance to read when you want it: the house style, how the team writes an account, the summary, the QoE and NAV pages, the layout, "
                          "tracing a figure across tabs. No name lists them; `account:<account>` gives the team's reference sentences for one account.",
         obj({"name": {"type": "string"}}), read_playbook, READ),
]
