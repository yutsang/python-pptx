"""The tools an agent can call, each a wrapper over a capability that already exists.

Every tool takes JSON-able arguments and returns a ToolResult: the source version
it read, the facts it rests on (`basis`), any open issues, and an error when it did
not succeed. Three rules the wrappers enforce, because a model will not:

  * `ok` means the thing asked for HAPPENED. A validation that found a failed
    claim is `ok: false` with the verdicts in `data`; an exception is `ok: false`
    with its type and message; a stale session refuses to answer. Nothing that
    failed is returned as a success.
  * a tool that reads evidence refuses when the workbook has changed under the
    session (STALE_SOURCE) -- the figures it would return may no longer exist.
  * arguments are checked before the capability runs; an unknown tool or a
    missing argument is an error the caller can read, not an exception.
"""
from __future__ import annotations

import os
import contextlib
import threading
import time
import traceback
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, List, Optional

from ..ai import claims as cl
from ..ai import evidence_contract as ec
from ..delivery import decide_delivery
from . import harness as _harness
from . import investigate as I
from .session import account_profile, Candidate, SourceSession, capture_cite_ids, capture_context, claims_digest
from .summary import build_numerical_summary


@dataclass
class ToolResult:
    tool: str
    ok: bool
    data: Dict[str, Any] = field(default_factory=dict)
    error: Optional[Dict[str, str]] = None
    source_version: str = ""
    basis: List[str] = field(default_factory=list)
    issues: List[Dict[str, str]] = field(default_factory=list)
    seconds: float = 0.0

    def to_dict(self) -> Dict[str, Any]:
        # Order matters: a conversation truncates a long result from the END, so what a reader
        # must not lose (the verdict, the issues, the data) comes first and the ref list last.
        return {"tool": self.tool, "ok": self.ok, "error": self.error, "issues": self.issues, "data": self.data,
                "basis": self.basis, "source_version": self.source_version, "seconds": round(self.seconds, 3)}


class ToolError(Exception):
    def __init__(self, code: str, message: str, data: Optional[Dict[str, Any]] = None):
        super().__init__(message)
        self.code, self.message, self.data = code, message, data or {}


@dataclass
class Tool:
    name: str
    help: str
    args: Dict[str, Dict[str, Any]]            # arg -> {"type": str, "required": bool, "help": str}
    fn: Callable[..., Dict[str, Any]]
    reads_evidence: bool = True
    #: listed in the controller's prompt; False keeps a tool callable (CLI, call_tool) without costing every step its description
    in_prompt: bool = True


_TYPES = {"str": str, "list": list, "dict": dict, "int": int, "bool": bool}


def _account(session: SourceSession, name: Any) -> str:
    key = session.resolve_account(str(name or ""))
    if key is None:
        choices = [k for k in session.contracts if str(name or "").strip() and str(name).strip().lower() in k.lower()][:8]
        raise ToolError("UNKNOWN_ACCOUNT", f"no single account matches {name!r}",
                        {"accounts": choices or list(session.contracts)[:40]})
    return key


# ---------------------------------------------------------------------------
# The tools
# ---------------------------------------------------------------------------

#: Below this share of accounts tying to Financials on their latest period the sheet probably belongs to
#: another entity or period (workbook/authority.py uses the same floor before it will replace any total).
PAIRING_FLOOR = 0.7


def financials_pairing(session: SourceSession) -> Dict[str, Any]:
    compared = agreeing = 0
    for key, contract in session.contracts.items():
        if not contract.periods or str(key).startswith("__"):          # the QoE and NAV tables (agent.nav_qoe) are checked by their own CHECK row, not a statement's pairing
            continue
        check = contract.check(contract.periods[-1], ec.CHECK_TOTAL_VS_FINANCIALS) or {}
        if check.get("status") in (ec.PASS, ec.MISMATCH):
            compared += 1
            agreeing += check["status"] == ec.PASS
    ratio = (agreeing / compared) if compared else None
    return {"compared": compared, "agreeing_latest": agreeing, "ratio": ratio,
            "suspect": compared >= 3 and ratio is not None and ratio < PAIRING_FLOOR}


def inspect_sources(session: SourceSession) -> Dict[str, Any]:
    """What the session read, how far it can be trusted, and what is left out."""
    sheets_total = len((session.digest or {}).get("sheets") or {})   # digest-ok: counts, not evidence
    hidden = list((session.digest or {}).get("hidden_sheets") or [])
    accounts = []
    for key, contract in session.contracts.items():
        if str(key).startswith("__"):                    # the QoE and NAV tables are not tabs of the databook the session read
            continue
        decision = session.selection.by_key().get(key) if session.selection is not None else None
        matrix = contract.status_matrix()
        counts: Dict[str, int] = {}
        for row in matrix.values():
            for status in row.values():
                counts[status] = counts.get(status, 0) + 1
        accounts.append({
            "account": key, "in_scope": session.in_scope(key),
            "route": getattr(decision, "route", None), "reason": getattr(decision, "reason", None),
            "periods": contract.periods, "checks": counts,
            "replaced_periods": sorted({c["period"] for c in contract.checks if c.get("overridden")}),
            "issues": [i["code"] for i in contract.issues if i["severity"] != "info"],
        })
    selection = session.selection
    return {
        "financials_pairing": financials_pairing(session),
        "workbook": os.path.basename(session.workbook_path) or "(in memory)",
        "entity": session.entity_name, "language": session.language,
        "source_version": session.source_version, "statement_source": session.binding.statement_source or "unknown",
        "financials_sheet": session.financials_sheet, "sheets": {"total": sheets_total, "hidden": hidden},
        "stale": session.stale_reason(),
        "selection": None if selection is None else {
            "admitted": len(selection.admitted_keys),
            "excluded": [{"account": d.key, "reason": d.reason} for d in selection.excluded if d.reason != "no_activity"],
            "unmatched_financials": selection.unmatched_financials,
            "reconciliation_available": selection.reconciliation_available},
        "accounts": accounts,
        "base_commentary": sorted(k for k in (session.base_results or {}) if not str(k).startswith("__")) or None,
    }


def get_account_evidence(session: SourceSession, account: str, standard: bool = True) -> Dict[str, Any]:
    key = _account(session, account)
    contract = session.contracts[key]
    if standard:
        cl.standard_derived(contract)
    view = cl.evidence_view(contract)
    from .tab_context import review_signals, source_context
    context = source_context(session, key)
    if context:
        view["same_tab_leads_not_evidence"] = context
    signals = review_signals(view)
    if signals:
        view["review_signals_not_causes"] = signals
    view["in_scope"] = session.in_scope(key)
    return view


def compute_analysis(session: SourceSession, account: str, op: str, period: str = "", period_from: str = "",
                     line: str = "", refs: Optional[List[str]] = None) -> Dict[str, Any]:
    key = _account(session, account)
    contract = session.contracts[key]
    op = str(op or "").strip().lower()
    if op == "movement":
        item = cl.derive_movement(contract, period_from, period)
    elif op == "share":
        item = cl.derive_share(contract, line, period)
    elif op == "sum":
        item = cl.derive_sum(contract, list(refs or []))
    elif op == "difference":
        item = cl.derive_difference(contract, period)
    elif op == "annualized":
        item = cl.derive_annualized(contract, period)
    elif op == "standard":
        cl.standard_derived(contract)
        return {"derived": contract.derived}
    else:
        raise ToolError("BAD_ARGS", f"unknown op {op!r}", {"ops": ["movement", "share", "sum", "difference", "annualized", "standard"]})
    if not item.get("valid", True):
        raise ToolError("NOT_COMPUTABLE", item.get("invalid_reason") or "not computable", {"derived": item})
    return {"derived": item}


def trace_claim(session: SourceSession, account: str, ref: str = "", claim: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    key = _account(session, account)
    contract = session.contracts[key]
    if ref:
        note = contract.note(ref)
        if note is not None:
            return {"found": True, "note": note, "source": {"sheet": note.get("sheet"), "period": note.get("period")},
                    "binding": {"source_version": contract.source_version}}
        trace = ec.trace_fact(contract, ref)
        if not trace.get("found"):
            raise ToolError("UNKNOWN_REF", f"no fact {ref!r} for {key}")
        return trace
    if not claim:
        raise ToolError("BAD_ARGS", "give a ref or a claim")
    verdict = cl.verify_claim(dict(claim, account=key), session.contracts)
    chain = [ec.trace_fact(contract, r) for r in claim.get("cites", [])]
    return {"verdict": verdict, "chain": chain}


def without_verdicts(args: Dict[str, Any]) -> Dict[str, Any]:
    """A model's own tool call carries no verdict on its own sentences (2026-12-18). `judged` is what Python wrote after holding an agent's reading or
    verdict to the evidence; a claim the model hands to validate_candidate or verify_claim with a `judged` of its own would certify itself."""
    def clean(c: Any) -> Any:
        return {k: v for k, v in c.items() if k != "judged"} if isinstance(c, dict) else c
    out = dict(args or {})
    if isinstance(out.get("claims"), list):
        out["claims"] = [clean(c) for c in out["claims"]]
    if isinstance(out.get("claim"), dict):
        out["claim"] = clean(out["claim"])
    return out


def validate_candidate(session: SourceSession, account: str, claims: List[Dict[str, Any]]) -> Dict[str, Any]:
    """Independent verification: deterministic, and not the author grading itself."""
    key = _account(session, account)
    if not isinstance(claims, list) or not claims:
        raise ToolError("BAD_ARGS", "claims must be a non-empty list")
    stamped = [dict(c, account=key, source_version=c.get("source_version") or session.source_version) for c in claims]
    outcome = cl.verify_candidate(stamped, session.contracts, default_account=key)
    cite_ids = capture_cite_ids(session.contracts[key], stamped)
    session.candidates[key] = Candidate(key, stamped, outcome, session.source_version, claims_digest(stamped), cite_ids=cite_ids,
                                        context=capture_context(session.contracts[key], stamped, cite_ids, account_profile(session, key)))
    legacy = {key: cl.to_legacy_result(key, stamped, outcome, grade=_harness.on(session, "grade")),
              "__run_health__": {"zero_successful_calls": False, "accounts_on_fallback_bullet": [], "accounts_on_passthrough": [],
                                 "accounts_on_error_text": [], "accounts_without_prompt": []}}
    preview = decide_delivery(ai_results=legacy, scope="account")
    data = {"outcome": outcome, "text": cl.render_claims(stamped), "delivery_preview": preview.status,
            "claims_digest": session.candidates[key].claims_digest}
    if not outcome["ok"]:
        raise ToolError("VALIDATION_FAILED",
                        f"{outcome['failed']} claim(s) failed and {outcome['unverified']} could not be verified, of {len(outcome['verdicts'])}: " +
                        ", ".join(f"{c}x{n}" for c, n in outcome["by_code"].items()), data)
    return data


def numerical_summary(session: SourceSession, accounts: Optional[List[str]] = None) -> Dict[str, Any]:
    summary = build_numerical_summary(session, accounts)
    if not summary["traceability"]["complete"]:
        raise ToolError("UNTRACED_NUMBERS", "the summary prints a number nothing backs", summary)
    return summary


def drafts_to_mark(session: SourceSession) -> List[str]:
    """Drafts the gate did not accept that a first-generation deck still carries, rejected sentences marked: written against the
    current sources (not invalidated by a change to them) and with at least one verified sentence. That includes a draft whose
    every sentence verified but whose write ended unaccepted (a material note or the latest balance left unaddressed): two
    such paragraphs, all their sentences right, were left out of a deck (client file, 2026-11-10 review)."""
    out = []
    for account, c in session.candidates.items():
        if str(account).startswith("__"):                # the QoE and NAV pages' drafts (agent.nav_qoe) are not a statement's accounts
            continue
        verdicts = (c.outcome or {}).get("verdicts") or []
        if ((not c.validated or not c.accepted) and c.claims and c.source_version == session.source_version
                and not getattr(c, "invalid_reason", "")
                and any(v.get("verdict") in ("verified", "verified_inference") for v in verdicts)):
            out.append(account)
    return out


def export_candidate(session: SourceSession, out_path: str = "", accounts: Optional[List[str]] = None, first_generation: bool = False) -> Dict[str, Any]:
    """`first_generation` is passed only by export_first_generation (not a model-facing argument). A first generation may carry a
    draft the gate did not accept (drafts_to_mark): its rejected sentences are marked and the delivery decision blocks."""
    from .export import export_session_deck
    chosen = [_account(session, a) for a in accounts] if accounts else [a for a in session.candidates if not str(a).startswith("__")]
    if not chosen:
        raise ToolError("NO_CANDIDATE", "nothing to export: validate a candidate first")
    markable = set(drafts_to_mark(session)) if first_generation else set()
    unvalidated = [a for a in chosen if a not in markable and (a not in session.candidates or not session.candidates[a].validated
                   or session.candidates[a].source_version != session.source_version)]
    if unvalidated:
        raise ToolError("NOT_VALIDATED", "these candidates are not validated against the current sources: " + ", ".join(unvalidated),
                        {"accounts": unvalidated})
    return export_session_deck(session, chosen, out_path or "", first_generation=bool(first_generation))


def refresh_sources(session: SourceSession) -> Dict[str, Any]:
    """Read the same workbook again and say what is different from the reading before it."""
    from . import updates as U
    try:
        before = session.refresh()
    except RuntimeError as exc:
        raise ToolError("CANNOT_REFRESH", str(exc))
    diff = U.diff_sources(before, session.contracts)
    effects = session.workspace.after_refresh(before, diff) if session.workspace is not None else None
    return {"source_version": session.source_version, "diff": diff, "candidate_effects": effects,
            "candidates_to_redo": sorted(a for a, c in session.candidates.items() if not c.validated and not str(a).startswith("__"))}


def diff_sources(session: SourceSession, baseline_deck: str = "") -> Dict[str, Any]:
    """What changed in the sources against a baseline -- and an error, not a guess, when there is none."""
    from . import updates as U
    from ..pptx import lineage as L
    if baseline_deck:
        internal, public = L.read_internal(baseline_deck), L.read_manifest(baseline_deck)
        if internal and internal.get("baseline"):
            return U.diff_sources(internal["baseline"], session.contracts)
        if public:
            return U.diff_by_hash(public, session.contracts)
    elif session.baseline is not None:
        return U.diff_sources(session.baseline, session.contracts)
    raise ToolError("NO_BASELINE", "there is no baseline for these sources (no earlier reading in this session, and no deck "
                    "with a manifest or lineage sidecar was given), so what changed since an earlier upload cannot be said")


def read_deck(session: SourceSession, path: str) -> Dict[str, Any]:
    from . import updates as U
    if not os.path.exists(path):
        raise ToolError("NO_SUCH_FILE", f"no deck at {path}")
    return U.analyze_returned(path, session)


def update_deck(session: SourceSession, path: str, out_path: str = "") -> Dict[str, Any]:
    """Edit a returned deck in place (to a copy): only paragraphs the user left alone whose cited facts
    changed, and only from validated candidates. Conflicts and relink cases are reported, untouched."""
    from . import updates as U
    from .export import layout_problems
    from ..pptx import lineage as L
    if not os.path.exists(path):
        raise ToolError("NO_SUCH_FILE", f"no deck at {path}")
    report = U.analyze_returned(path, session)
    if report["mode"] == "none":
        raise ToolError("NO_MANIFEST", "the deck has no manifest: nothing can be edited with confidence; inspect and relink first", report)
    public = L.read_manifest(path)
    by_id = {e["id"]: e for e in public["elements"]}
    texts, claims_by_element = {}, {}
    for action in report["actions"]:
        if action["action"] != "auto_update":
            continue
        element = by_id[action["element"]]
        candidate = session.candidates.get(element["account"])
        if candidate is not None and candidate.validated and candidate.source_version == session.source_version:
            from ..ai.claims import render_claims
            texts[element["id"]] = render_claims(candidate.claims)
            claims_by_element[element["id"]] = candidate.claims
    target = out_path or os.path.splitext(path)[0] + "_updated.pptx"
    result = U.apply_updates(path, session, report, texts, target)
    waiting = [a for a in report["actions"] if a["action"] in ("conflict", "inspect_and_relink")] + \
        [a for a in report["actions"] if a["action"] == "auto_update" and a["element"] not in {x["element"] for x in result["applied"]}]
    if os.path.exists(path + L.INTERNAL_SUFFIX):
        import shutil
        shutil.copyfile(path + L.INTERNAL_SUFFIX, target + L.INTERNAL_SUFFIX)
    L.restamp(target, session, result["applied"], texts, claims_by_element, fully_reconciled=not waiting)
    layout = layout_problems(target, result.get("touched_slides") or [])
    out = {"report": report["summary"], "applied": result["applied"], "skipped": result["skipped"], "out_path": target,
           "touched_slides": result.get("touched_slides"), "layout": layout, "waiting_for_a_person": len(waiting),
           "needs_candidates": sorted({by_id[a["element"]]["account"] for a in report["actions"]
                                       if a["action"] == "auto_update" and a["element"] not in texts})}
    # Complete only when nothing was left: a skipped paragraph (a conflict with a person's edit, an account that runs across
    # paragraphs and needs the deck re-packed, a paragraph that could not be found), an edited table or a relink case means the
    # update is PARTIAL. The original deck is never written to; the copy says what it did and what it did not.
    unfinished = [{"element": x.get("element"), "account": (by_id.get(x.get("element")) or {}).get("account"),
                   "action": x.get("action") or "skipped", "reason": x.get("reason")} for x in result["skipped"]]
    unfinished += [{"element": a["element"], "account": (by_id.get(a["element"]) or {}).get("account"), "action": a["action"], "reason": a.get("reason")}
                   for a in report["actions"] if a["action"] in ("table_edited",) or (a["action"] == "inspect_and_relink" and a["element"] not in by_id)]
    unfinished += [{"element": None, "account": acct, "action": "needs_candidate", "reason": "its cited facts changed and no validated, accepted draft replaces it"}
                   for acct in out["needs_candidates"]]
    steps = []
    if any(x["action"] == "conflict" for x in unfinished):
        steps.append("conflicts: a person edited a paragraph whose figures changed; decide between their text and a new draft, then update again")
    if any("reflow_required" in str(x.get("reason")) for x in unfinished):
        steps.append("accounts that run across paragraphs or slides need the deck re-packed: export a fresh deck from the base run with the accepted drafts")
    if any(x["action"] == "needs_candidate" for x in unfinished):
        steps.append("draft, validate and accept the accounts listed as needs_candidate, then update again")
    if any(x["action"] in ("inspect_and_relink", "table_edited") for x in unfinished):
        steps.append("relink or check by hand the paragraphs and tables listed; they were left exactly as returned")
    out.update(complete=not unfinished, unfinished=unfinished, next_steps=steps, original_kept=path)
    if layout["problems"]:
        raise ToolError("LAYOUT_PROBLEM", f"{len(layout['problems'])} layout problem(s) on the updated slides", out)
    return out


def find_capability(session: SourceSession, query: str, k: int = 8) -> Dict[str, Any]:
    """Look up existing code by what it does, without reading files."""
    from . import codemap
    hits = codemap.get_map().find(str(query or ""), int(k or 8))
    return {"query": query, "hits": hits, "searched": "names, docstrings, comments and module summaries of fdd_utils and the root scripts",
            "limits": "English words match best (the code is documented in English); tests are looked for under ad-hoc/ only; "
                      "a hit is a lead, not a verdict: read explain_capability before relying on it"}


def explain_capability(session: SourceSession, name: str, source_lines: int = 0) -> Dict[str, Any]:
    from . import codemap
    return codemap.get_map().explain(str(name or ""), int(source_lines or 0))


def code_overview(session: SourceSession, package: str = "") -> Dict[str, Any]:
    from . import codemap
    return codemap.get_map().overview(str(package or ""))


def describe_account(session: SourceSession, account: str, rows: int = 60, shape: bool = False) -> Dict[str, Any]:
    from . import layout as LY
    key = _account(session, account)
    try:
        return LY.describe_account(session, key, rows=max(1, min(int(rows or 60), 200)), shape=bool(shape))
    except ValueError as exc:
        raise ToolError("BAD_ARGS", str(exc)) from exc


def propose_layout(session: SourceSession, account: str, item_col: str = "", category_col: str = "", block_headings: bool = False) -> Dict[str, Any]:
    from . import layout as LY
    key = _account(session, account)
    try:
        proposal = LY.propose_layout(session, key, item_col or "", category_col or "", bool(block_headings))
    except ValueError as exc:
        raise ToolError("BAD_ARGS", str(exc)) from exc
    session.proposals[proposal["account"]] = proposal
    session.prepare_reading(proposal["account"], proposal["layout"], proposal["sheet"])     # read ahead while the agent is still talking
    return proposal


_TOOLS: List[Tool] = [
    Tool("inspect_sources", "What was read: source version, statement source, which accounts are in scope and why not, hidden sheets, staleness.",
         {}, inspect_sources, reads_evidence=False),
    Tool("get_account_evidence", "One account's facts by basis (F refs), derived facts (D refs), notes (N refs), checks per period and what each period permits.",
         {"account": {"type": "str", "required": True, "help": "account key or a unique part of it"},
          "standard": {"type": "bool", "required": False, "help": "also compute each period-to-period movement"}}, get_account_evidence),
    Tool("compute_analysis", "Have Python compute a figure from facts: movement | share | sum | difference | annualized | standard. Returns a D ref to cite.",
         {"account": {"type": "str", "required": True, "help": ""}, "op": {"type": "str", "required": True, "help": "movement|share|sum|difference|annualized|standard"},
          "period": {"type": "str", "required": False, "help": "ISO period (the later one for movement)"},
          "period_from": {"type": "str", "required": False, "help": "movement: the earlier ISO period"},
          "line": {"type": "str", "required": False, "help": "share: the detail line"},
          "refs": {"type": "list", "required": False, "help": "sum: every F ref to add"}}, compute_analysis),
    Tool("trace_claim", "Trace a fact ref, or a claim, back to its sheet and row and the checks that touch it.",
         {"account": {"type": "str", "required": True, "help": ""}, "ref": {"type": "str", "required": False, "help": "F/D ref"},
          "claim": {"type": "dict", "required": False, "help": "a claim object to verify"}}, trace_claim),
    Tool("validate_candidate", "Check a paragraph of claims against what they cite. ok=false lists each failing claim and why.",
         {"account": {"type": "str", "required": True, "help": ""},
          "claims": {"type": "list", "required": True, "help": "[{kind, text, periods, cites, cause_cites, inference}]"}}, validate_candidate),
    Tool("numerical_summary", "Every account's latest balance and movement, each figure with its ref and check status.",
         {"accounts": {"type": "list", "required": False, "help": "default: all"}}, numerical_summary),
    Tool("export_candidate", "Export a deck from validated candidates (replacing those accounts in the base commentary). Refuses unvalidated or stale candidates.",
         {"out_path": {"type": "str", "required": False, "help": ""}, "accounts": {"type": "list", "required": False, "help": ""}},
         export_candidate),
    # the working session's whole-entity first draft (WorkSession.draft_entity / export(first_generation=True)); not offered to the
    # model, which edits accounts and never decides that a deck is a from-zero report
    Tool("export_first_generation", "A deck from the accepted drafts alone, with no base run; every in-scope account without one blocks it.",
         {"out_path": {"type": "str", "required": False, "help": ""}, "accounts": {"type": "list", "required": False, "help": ""}},
         lambda session, out_path="", accounts=None: export_candidate(session, out_path, accounts, first_generation=True), in_prompt=False),
]
_TOOLS += [
    Tool("refresh_sources", "Read the same workbook again (it changed on disk) and list what is different from the previous reading. Earlier drafts must be redone.",
         {}, refresh_sources, reads_evidence=False),
    Tool("diff_sources", "What changed in the sources against a baseline: the previous reading in this session, or an exported deck's lineage. Errors with NO_BASELINE if neither exists.",
         {"baseline_deck": {"type": "str", "required": False, "help": "an exported deck whose manifest/lineage is the baseline"}}, diff_sources),
    Tool("read_deck", "Read a returned deck against its manifest: what the user edited, moved, copied or deleted, and what the sources changed.",
         {"path": {"type": "str", "required": True, "help": "path to the .pptx"}}, read_deck),
    Tool("update_deck", "Update a returned deck's paragraphs whose cited facts changed (from validated candidates); conflicts and unlocated paragraphs are reported, not touched.",
         {"path": {"type": "str", "required": True, "help": ""}, "out_path": {"type": "str", "required": False, "help": ""}}, update_deck),
]
_TOOLS += [
    Tool("read_source_block", "The workbook's own cells around a fact (ref + account), a found remark, or a row of a visible sheet: sheet, cell range, "
         "values as saved, the sheet's header lines and the limits of the read. Context, not a citable fact.",
         {"account": {"type": "str", "required": False, "help": "needed with ref; alone it reads the top of the account's schedule", "default": ""},
          "ref": {"type": "str", "required": False, "help": "an F or N ref of that account", "default": ""},
          "sheet": {"type": "str", "required": False, "help": "a visible sheet, with row", "default": ""},
          "row": {"type": "int", "required": False, "help": "Excel row number (1-based)", "default": 0},
          "rows_before": {"type": "int", "required": False, "help": "default 2", "default": 2}, "rows_after": {"type": "int", "required": False, "help": "default 8", "default": 8},
          "start_col": {"type": "str", "required": False, "help": "Excel column letter, e.g. AX, to open a distant supporting range", "default": ""},
          "max_cols": {"type": "int", "required": False, "help": "default 14", "default": 14}}, I.read_source_block),
    Tool("search_notes", "Find remarks on the VISIBLE sheets that mention a word or phrase. Name the account and each hit is filed on it as a note "
         "(N ref) a cause can cite. Returns sheet, cell, the cell's text, and what was and was not searched.",
         {"query": {"type": "str", "required": True, "help": "words to find, e.g. a counterparty, a policy, 'adjustment'"},
          "account": {"type": "str", "required": False, "help": "file the hits on this account", "default": ""},
          "max_hits": {"type": "int", "required": False, "help": "default 12, at most 30", "default": 12},
          "skip_financials": {"type": "bool", "required": False, "help": "leave the Financials sheets out of the search (the survey does)", "default": False}}, I.search_notes),
    Tool("cross_account_evidence", "Which other accounts the numbers tie this one to (tie-outs, shared names, ratios), with the test and its evidence; "
         "and the relationships that were looked for and did NOT tie, with what was compared and why (failed_checks: they explain a gap, they never support a link).",
         {"account": {"type": "str", "required": True, "help": ""},
          "max_failed": {"type": "int", "required": False, "help": "failed checks to list, default 12, at most 40", "default": 12}}, I.cross_account_evidence),
    Tool("adjustment_evidence", "Per period: the tab's total, the Financials total, the one the deck uses, the difference, the adjustment entries (N refs) "
         "behind it, whether they add up, and whether the difference has no explanation on the visible sheets.",
         {"account": {"type": "str", "required": True, "help": ""}}, I.adjustment_evidence),
    Tool("get_account_components", "An account's detail lines (F refs) a page at a time, including those get_account_evidence left out (components_not_shown); "
         "each with period, basis, line, value, sheet and row.",
         {"account": {"type": "str", "required": True, "help": ""},
          "period": {"type": "str", "required": False, "help": "ISO date; default every period", "default": ""},
          "offset": {"type": "int", "required": False, "help": "default 0", "default": 0},
          "limit": {"type": "int", "required": False, "help": "default 20, at most 50", "default": 20}}, I.account_components),
    Tool("explain_mapping", "Why an account was read from its tab: the resolver's score and alias, the Financials comparison, the other candidates, "
         "whether the choice was ambiguous, and any manual override. Changes nothing; only the user changes a mapping.",
         {"account": {"type": "str", "required": True, "help": ""}}, I.explain_mapping),
    Tool("describe_account", "How an account's tab was read and what is in it: its columns (letter, header, how many rows of text and of figures, how many "
         "different texts), the rows as read with their Excel row and latest figure, labels that repeat on several rows, whether the rows add up to the tab's "
         "total, and a suggested item/category column when the label column repeats and another text column does not. Changes nothing.",
         {"account": {"type": "str", "required": True, "help": ""},
          "rows": {"type": "int", "required": False, "help": "rows to list, default 60, at most 200"},
          "shape": {"type": "bool", "required": False, "help": "true leaves out every text taken from the workbook (headers, labels, examples)"}}, describe_account),
    Tool("propose_layout", "Propose how an account's tab is read: which column is the ITEM (e.g. the counterparty) and which the CATEGORY, as column letters from "
         "describe_account; and/or block_headings=true when the tab's ready-made table (report_view) has heading rows over its items, so each item takes the "
         "heading above it as its category. Returns the labels the rows would have, next to the ones they have, and how many headings the deck would get. "
         "It applies nothing: the person sees the difference and applies it; figures never change.",
         {"account": {"type": "str", "required": True, "help": ""},
          "item_col": {"type": "str", "required": False, "help": "column letter of the item, e.g. C"},
          "category_col": {"type": "str", "required": False, "help": "column letter of the category, e.g. B; leave out for no category"},
          "block_headings": {"type": "bool", "required": False, "help": "true: carry the report_view's heading rows into the labels"}}, propose_layout),
    Tool("find_capability", "Look up code that already exists (wrapping, character counts, packing, verification, formatting) by what it does. Returns signature, "
         "what it touches, tests, callers and how many warning/measurement comments it carries. Use it before writing anything new.",
         {"query": {"type": "str", "required": True, "help": "English words, e.g. 'characters per line wrap width'"},
          "k": {"type": "int", "required": False, "help": "default 8, at most 20"}}, find_capability, reads_evidence=False, in_prompt=False),
    Tool("explain_capability", "One existing function, method or class in detail: docstring, the comments that record why it is that way, who calls it, "
         "what it calls and the tests that mention it; the source only if source_lines is set.",
         {"name": {"type": "str", "required": True, "help": "full name from find_capability, or an unambiguous short name"},
          "source_lines": {"type": "int", "required": False, "help": "lines of source to include, default 0, at most 120"}}, explain_capability, reads_evidence=False, in_prompt=False),
    Tool("code_overview", "The modules of the code, one line each (a package prefix narrows it).",
         {"package": {"type": "str", "required": False, "help": "e.g. 'fdd_utils/pptx'"}}, code_overview, reads_evidence=False, in_prompt=False),
]
# The agent's own hands on the workbook (explore.py, PLAN_agent_state.md S2-S3): not in the controller's prompt; the survey and the key findings list
# them in their own prompts when agent.explore is on.
def _x():
    from . import explore as X
    return X


def _book(session: SourceSession) -> Any:
    from . import state as S
    return S.attach(session)


_TOOLS += [
    Tool("map", "The workbook's map: every visible sheet, its kind, title, size, blocks of figures, who reads it; the Financials sheets.",
         {}, lambda session: _x().book_map(session), reads_evidence=False, in_prompt=False),
    Tool("grep", "Cells holding every word of a query, or a NUMBER (tried x1, x1,000 and x10,000, within the precision it is written to). Each hit has its "
         "cell, row and column labels, block, and the stage and period of its column. The Financials sheets are left out unless named.",
         {"query": {"type": "str", "required": False, "help": "words a cell would contain", "default": ""},
          "number": {"type": "str", "required": False, "help": "a figure as you saw it, e.g. '1,234.5'"},
          "unit": {"type": "str", "required": False, "help": "the unit of the number: yuan (default) | 千元 | 万元", "default": "yuan"},
          "sheet": {"type": "str", "required": False, "help": "only this sheet", "default": ""},
          "max_hits": {"type": "int", "required": False, "help": "default 20, at most 60", "default": 20},
          "include_financials": {"type": "bool", "required": False, "help": "search the Financials sheets too", "default": False}},
         lambda session, **kw: _x().grep(session, **kw), reads_evidence=False, in_prompt=False),
    Tool("stages", "One sheet's columns, block by block: the stage (audited, management, adjusted...) and the period of each, read as production reads them.",
         {"sheet": {"type": "str", "required": True, "help": ""}}, lambda session, sheet: _x().stage_columns(session, sheet), reads_evidence=False, in_prompt=False),
    Tool("read", "The cells of a range (A1, e.g. 'T5:W40'), of a block, or round a row of a visible sheet; no column limit, a limit in cells, and it says what it cut.",
         {"sheet": {"type": "str", "required": True, "help": ""}, "range": {"type": "str", "required": False, "help": "A1", "default": ""},
          "row": {"type": "int", "required": False, "help": "1-based; with around", "default": 0},
          "around": {"type": "int", "required": False, "help": "rows each side, default 8", "default": 8},
          "block": {"type": "int", "required": False, "help": "a block id from map/grep"}, "max_cells": {"type": "int", "required": False, "help": "default 600", "default": 600}},
         lambda session, sheet, range="", **kw: _x().read_range(session, sheet, cells=range, **kw), reads_evidence=False, in_prompt=False),
    Tool("bind", "Bind a range to a Financials line: as its headline (where its balance is read; a change is only proposed, a person decides) or as a "
         "support (its figures become facts you may cite). Python reads the range and says how it ties to the adjusted balance.",
         {"line": {"type": "str", "required": True, "help": "the Financials line, as the state names it"}, "sheet": {"type": "str", "required": True, "help": ""},
          "range": {"type": "str", "required": True, "help": "A1, the whole table with its header and labels"},
          "role": {"type": "str", "required": False, "help": "headline | support (default)", "default": "support"},
          "kind": {"type": "str", "required": False, "help": "breakdown | ageing | movement | terms | list | other", "default": "other"},
          "why": {"type": "str", "required": False, "help": "one sentence: why this is it", "default": ""}},
         lambda session, line, sheet, range, role="support", kind="other", why="": _x().bind(session, _book(session), line, sheet, range, role, kind, why),
         in_prompt=False),
    Tool("lookup", "A long table (one row per company, year and account, as a trial balance of a whole portfolio): the rows whose cells hold every "
         "value of where (column -> value; '=value' for the whole cell), the total of the sum column by the by column, and with line how that total "
         "compares with the line's balance. A column is its letter or its header. A ledger repeats a parent account's amount in its sub-accounts: "
         "keep one level (a leaf flag, a code length). Nothing is bound.",
         {"sheet": {"type": "str", "required": True, "help": ""},
          "where": {"type": "dict", "required": True, "help": "column -> value (or a list of values), e.g. {'B': '<company>', 'M': '=<account>'}"},
          "sum": {"type": "str", "required": False, "help": "the column to add up", "default": ""},
          "by": {"type": "str", "required": False, "help": "the column to total by, e.g. the year", "default": ""},
          "line": {"type": "str", "required": False, "help": "a Financials line to compare the total with", "default": ""}},
         lambda session, sheet, where, sum="", by="", line="": _x().lookup(session, _book(session), sheet, where, sum, by, line), reads_evidence=False, in_prompt=False),
    Tool("unbind", "Take back a binding you made (a B id).", {"id": {"type": "str", "required": True, "help": "B id"}},
         lambda session, id: _x().unbind(session, _book(session), id), in_prompt=False),
]

# agent.harness (harness.py, playbooks.py): the book's working notes, recall over the session's own work, and the playbooks. Not in the controller's
# prompt unless the harness is on (describe_tools(extra=...)); each says so when its part is off.
def _h(session: SourceSession, name: str, args: Dict[str, Any]) -> Dict[str, Any]:
    from . import harness as H
    provider = getattr(session, "history_source", None)
    out = H.run(session, name, args, history=provider() if callable(provider) else None, by="chat")
    if not out.get("ok"):                     # `ok` means the thing asked for happened: a note that was refused, a playbook that is not there
        text = str(out.get("text"))
        raise ToolError("HARNESS_OFF" if "not available" in text else "NO_PLAYBOOK" if name == "playbook" else "NOT_KEPT", text)
    return out


_TOOLS += [
    Tool("remember", "Write a lead about this workbook in the book notes (where something is, in what unit, what ties to what). 240 characters at most; "
         "the notes hold 2,400 in all. A lead, never a fact: the report does not show it.",
         {"text": {"type": "str", "required": True, "help": ""}, "scope": {"type": "str", "required": False, "help": "the line, sheet or account it is about"}},
         lambda session, text, scope="": _h(session, "remember", {"text": text, "scope": scope}), reads_evidence=False, in_prompt=False),
    Tool("forget", "Take a note out of the book notes (an M id).", {"id": {"type": "str", "required": True, "help": "M id"}},
         lambda session, id: _h(session, "forget", {"id": id}), reads_evidence=False, in_prompt=False),
    Tool("recall", "Your own earlier work in this session that holds the words: chat turns, notes, findings, steps of the survey.",
         {"query": {"type": "str", "required": True, "help": "words"}},
         lambda session, query: _h(session, "recall", {"query": query}), reads_evidence=False, in_prompt=False),
    Tool("playbook", "How to read a kind of tab (receivables, borrowings, ...), written by a person: where to look and what not to conclude.",
         {"name": {"type": "str", "required": True, "help": "a playbook name"}},
         lambda session, name: _h(session, "playbook", {"name": name}), reads_evidence=False, in_prompt=False),
]

TOOLS: Dict[str, Tool] = {t.name: t for t in _TOOLS}


def canonical_args(name: str, args: Dict[str, Any]) -> Dict[str, Any]:
    """A tool's arguments as one request of it: an argument given as null, or at the default the tool's definition states (`default` in its spec), is one not given, so the same
    request spelt two ways has one key; the tool runs the same either way, filling in what it is not given. A value of another type is kept (0 is not the False of a bool argument).
    The controller keys its lookups and its hands with it (AUDIT.md P1, 2026-12-18: the same search with max_hits 12 spelt out ran twice). Its second review the same day: the
    defaults were read from the signature of the function a tool runs, and grep and read run through a lambda whose `**kw` has none, so grep with max_hits 20 and unit yuan and
    read with around 8 spelt out ran a second time; the definition states them, and a test holds each to the function's own."""
    specs = getattr(TOOLS.get(str(name)), "args", None) or {}
    out: Dict[str, Any] = {}
    for key, value in args.items():
        spec = specs.get(key) or {}
        if value is None or ("default" in spec and type(value) is type(spec["default"]) and value == spec["default"]):
            continue
        out[key] = value
    return out


def describe_tools(extra: Any = ()) -> str:
    """The tools the prompt lists: those with in_prompt, and the names in `extra` (the harness's: they are in the registry for every caller but
    listed only where the part is on)."""
    lines = []
    for tool in TOOLS.values():
        if not tool.in_prompt and tool.name not in extra:
            continue
        args = ", ".join(f"{a}{'' if spec.get('required') else '?'}: {spec['type']}" for a, spec in tool.args.items())
        lines.append(f"  - {tool.name}({args}): {tool.help}")
    return "\n".join(lines)


#: tools that take the next binding id and the next fact ref of the book: accounts written side by side (agent.parallel) take them one at a time
_WRITES_THE_BOOKS_STATE = ("bind", "unbind")
_WRITE_LOCK = threading.RLock()


def call_tool(session: SourceSession, name: str, args: Optional[Dict[str, Any]] = None) -> ToolResult:
    """Run one tool. Never raises; never reports a failure as a success."""
    started = time.perf_counter()
    args = dict(args or {})
    result = ToolResult(tool=str(name), ok=False, source_version=session.source_version)
    from .activity import emit
    tool_name = str(name) if name in TOOLS else 'unknown_tool'
    account_label = str(args.get('account') or args.get('sheet') or '')[:100]
    label = f"{account_label + ': ' if account_label else ''}{tool_name}"


    def fail(code: str, message: str, data: Optional[Dict[str, Any]] = None) -> ToolResult:
        emit("tool_error", f"{label} · {code}", tool=tool_name, status="failed")
        result.error = {"code": code, "message": message}
        result.data = data or {}
        result.seconds = time.perf_counter() - started
        return result

    tool = TOOLS.get(str(name))
    if tool is None:
        return fail("UNKNOWN_TOOL", f"no tool {name!r}", {"tools": list(TOOLS)})
    unknown = [a for a in args if a not in tool.args]
    if unknown:
        return fail("BAD_ARGS", f"unknown argument(s) {unknown} for {tool.name}", {"expected": list(tool.args)})
    for arg, spec in tool.args.items():
        if spec.get("required") and arg not in args:
            return fail("BAD_ARGS", f"{tool.name} needs '{arg}'", {"expected": list(tool.args)})
        if arg in args and args[arg] is not None and not isinstance(args[arg], _TYPES[spec["type"]]):
            return fail("BAD_ARGS", f"'{arg}' must be a {spec['type']}")
    stale = session.stale_reason()
    if stale and tool.reads_evidence:
        return fail("STALE_SOURCE", stale, {"hint": "call refresh_sources"})
    emit("tool_start", label, tool=tool_name, account=account_label, status="started")
    try:
        with (_WRITE_LOCK if tool.name in _WRITES_THE_BOOKS_STATE else contextlib.nullcontext()):         # agent.parallel: one bind at a time (the next id, the next ref)
            data = tool.fn(session, **args)
    except ToolError as exc:
        result = fail(exc.code, exc.message, exc.data)
        session.log(tool=tool.name, ok=False, code=exc.code)
        return result
    except Exception as exc:                                   # noqa: BLE001 -- a tool crash is a result, not a crash
        session.log(tool=tool.name, ok=False, code="TOOL_EXCEPTION")
        return fail("TOOL_EXCEPTION", f"{type(exc).__name__}: {exc}", {"trace": traceback.format_exc()[-600:]})
    emit('tool', f"{account_label + ': ' if account_label else ''}{tool.name} · completed", tool=tool.name, account=account_label, status='completed')
    result.ok, result.data = True, data
    result.basis = sorted(_refs_in(data))  # every structured F/D/N actually shown, never a string in OCR or an unbound cell
    if stale:
        result.issues.append({"code": "STALE_SOURCE", "message": stale})
    result.seconds = time.perf_counter() - started
    session.log(tool=tool.name, ok=True)
    return result


def _refs_in(data: Any, depth: int = 0) -> set:
    """Fact/derived/note refs that appear in a tool's data."""
    found: set = set()
    if depth > 6:
        return found
    if isinstance(data, dict):
        for ref in [data.get("ref")] + list(data.get("refs") or [] if isinstance(data.get("refs"), list) else []):
            if isinstance(ref, str) and ref[:1] in "FDN" and ref[1:].isdigit():
                found.add(ref)      # "refs": one per period, the evidence view's detail rows
        for value in data.values():
            found |= _refs_in(value, depth + 1)
    elif isinstance(data, list):
        for value in data[:400]:
            found |= _refs_in(value, depth + 1)
    return found
