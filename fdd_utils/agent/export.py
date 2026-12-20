"""Export a deck from validated candidates, then look at the slides they touched.

Reuses the production path end to end -- build_pptx_structured_payloads, the
combined exporter with its packing and splitting, inspect_pptx -- and adds only
what an edit needs: the base commentary of the accounts nobody touched, the
delivery decision over the merged results, and the list of slides the edited
accounts landed on (a continuation slide has no account label of its own, so
slides are found by the text, not the heading).
"""
from __future__ import annotations

import copy
import importlib.util
import os
import re
import time
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

from ..ai import claims as cl
from ..delivery import Finding, apply_dismissals, banner, decide_delivery, labelled_path, relabel_deck
from . import harness as H
from .session import SourceSession

REPO_ROOT = Path(__file__).resolve().parents[2]

#: layout findings that make a touched slide a problem (inspect_databook._REEXPORT_BLOCKING)
BLOCKING_LAYOUT = (("overflow", "OVERFLOW RISK"), ("placeholder_leak", "PLACEHOLDER LEAKED"),
                   ("table_overlap", "table overlaps"), ("lr_collision", "L/R collision"))


def _load_inspect_pptx():
    try:
        import inspect_pptx                                    # repo root on sys.path (CLI, app)
        return inspect_pptx
    except ImportError:
        spec = importlib.util.spec_from_file_location("inspect_pptx", REPO_ROOT / "inspect_pptx.py")
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return module


def claims_digest(claims: List[Dict[str, Any]]) -> str:
    """What an account's paragraph says, as a short digest: the executive summary is current while the paragraphs it was written from still read the same."""
    import hashlib
    return hashlib.sha1(cl.render_claims(claims or []).encode("utf-8")).hexdigest()[:16]


def candidate_digest(candidate: Any) -> str:
    """What the overview rests on in one account: the paragraph and whether it is in the deck."""
    return claims_digest(getattr(candidate, "claims", None)) + (":in" if getattr(candidate, "accepted", True) else ":out")


def _has_overview_line(session: SourceSession, account: str) -> bool:
    """Would overview.py have a line for this account (a validated paragraph and a balance that is not nil)?"""
    from .overview import _account_line
    try:
        return _account_line(session, account, {}) is not None
    except Exception:
        return False


def _fit_changed(session: SourceSession) -> bool:
    """agent.overview_fit: an overview written to the size the template's band held is stale when the band holds another size now (another template, another
    setting). Only an overview that recorded its size is asked, and only while the flag is on, so one written without the flag is never made stale by it."""
    written = getattr(session, "overview_chars", None)
    if written is None:
        return False
    try:
        from . import flag as F
        from . import overview_fit as OF
        # the flag as the session was run with (WorkSession.config, e.g. a trial that overrides config.yml); config.yml only for a session with no workspace
        if not F.overview_fit(getattr(getattr(session, "workspace", None), "config", None)):
            return False
        now = OF.band(session.language)
        return bool(now) and now["chars"] != written
    except Exception:                                               # noqa: BLE001 -- not knowing is not a reason to throw an overview away
        return False


def overview_state(session: SourceSession) -> str:
    """'none' (no overview), 'unknown' (one written before the session recorded what it rested on), 'current', or 'stale': an account it was
    written from has another paragraph, is out of the deck, or no longer validates; or an account that would have a line now has no mention in it."""
    if not getattr(session, "overview", None):
        return "none"
    basis = getattr(session, "overview_basis", None) or {}
    if not basis:
        return "unknown"
    if _fit_changed(session):
        return "stale"
    from .overview import eligible
    for account, digest in basis.items():
        candidate = session.candidates.get(account)
        if candidate is None or not eligible(session, account, candidate):
            return "stale"
        if ":" in str(digest):
            now = candidate_digest(candidate)
        else:
            # 11723d8 kept the paragraph's digest alone, so whether the account was in the deck is not known; an overview is written from accepted
            # paragraphs, so one that is not accepted now was taken out since (a review of ab55869, 2026-12-11: it still read current)
            if not getattr(candidate, "accepted", True):
                return "stale"
            now = claims_digest(candidate.claims)
        if now != digest:
            return "stale"
    for account, candidate in session.candidates.items():
        if account not in basis and eligible(session, account, candidate) and _has_overview_line(session, account):
            return "stale"
    return "current"


def overview_is_current(session: SourceSession) -> bool:
    return overview_state(session) == "current"


def summary_source(session: SourceSession, first_generation: bool) -> Optional[Dict[str, str]]:
    """The summaries the exporter is handed. The first generation of a book takes the written overview unless the paragraphs it came from have
    changed since (a deck is made again after an edit and the session still says first generation); a later export takes it only when it is
    known to be current, and else the base run's summaries."""
    state = overview_state(session)
    if first_generation:
        return (usable_overview(session) if state != "stale" else None) or None
    return (usable_overview(session) if state == "current" else None) or session.base_summaries or None


def short_overview_sections(session: SourceSession) -> List[str]:
    """The statements whose written overview is under half the length the model was asked for (overview.too_short): their band is the splice.
    "Asked for" is the size agent.overview_fit recorded (session.overview_chars) when there is one, else DEFAULT_CHARS: judged against 140 a summary of 80
    characters written for a band that holds 300 was kept, and the splice the floor exists for never came."""
    from .overview import DEFAULT_CHARS, too_short
    asked = getattr(session, "overview_chars", None)
    chars = int(asked) if isinstance(asked, int) and not isinstance(asked, bool) and asked > 0 else DEFAULT_CHARS
    return [s for s, text in sorted((getattr(session, "overview", None) or {}).items()) if text and too_short(text, getattr(session, "language", ""), chars)]


def usable_overview(session: SourceSession) -> Dict[str, str]:
    """The written overview without the statements that are too short to be a band."""
    short = set(short_overview_sections(session))
    return {s: t for s, t in (getattr(session, "overview", None) or {}).items() if s not in short}


def kept_claims(candidate: Any) -> List[int]:
    """The sentences a person kept against the verifier (Keep anyway): they are orange in the deck, with who kept them."""
    review = getattr(candidate, "review", None) or {}
    if review.get("status") != "kept_by_person":
        return []
    return [o["claim"] for o in (review.get("overruled") or []) if isinstance(o.get("claim"), int)]


def merged_results(session: SourceSession, accounts: List[str], first_generation: bool = False) -> Dict[str, Any]:
    """The base commentary with each chosen account replaced by its validated candidate; with first_generation, the candidates
    alone (no base text stands in for an account the agent did not finish)."""
    results = {} if first_generation else copy.deepcopy(session.base_results or {})
    for account in accounts:
        candidate = session.candidates[account]
        results[account] = cl.to_legacy_result(account, candidate.claims, candidate.outcome, flags=candidate.flags, grade=H.on(session, "grade"),
                                               kept=kept_claims(candidate))
    if "__run_health__" not in results:
        results["__run_health__"] = {"zero_successful_calls": False, "accounts_on_fallback_bullet": [], "accounts_on_passthrough": [],
                                     "accounts_on_error_text": [], "accounts_without_prompt": [], "agent_path": True}
    return results


def slides_with_text(deck_path: str, fragments: List[str]) -> List[int]:
    """1-based slide numbers whose text holds any fragment, widened to the slides in
    between (an account that continues across pages has text on the pages between)."""
    from pptx import Presentation
    hits: List[int] = []
    for number, slide in enumerate(Presentation(deck_path).slides, 1):
        text = re.sub(r"\s+", "", "\n".join(shape.text_frame.text for shape in slide.shapes if getattr(shape, "has_text_frame", False)))
        if any(f and re.sub(r"\s+", "", f) in text for f in fragments):
            hits.append(number)
    return list(range(min(hits), max(hits) + 1)) if hits else []


def text_fragments(text: str, width: int = 14) -> List[str]:
    """Short pieces of a paragraph, spread through it, to find it again after packing cut it."""
    flat = re.sub(r"\s+", "", text)
    return [flat[i:i + width] for i in range(0, max(len(flat) - width, 1), width * 2)][:40]


def review_findings(session: SourceSession, accounts: Iterable[str]) -> List[Finding]:
    """The meaning review's state on each exported candidate (controller.py): an objection that stands blocks the deck; a review
    that was due and did not happen leaves it for a person. Accepting the draft does not clear either."""
    out: List[Finding] = []
    for account in accounts:
        candidate = session.candidates.get(account)
        review = (candidate.review if candidate is not None else {}) or {}
        for o in review.get("overruled") or []:
            who = "the person" if review.get("status") == "kept_by_person" else "the lead model"
            out.append(Finding("VERIFIER_OVERRULED", "review", f"claim {o.get('claim')}: {who} kept it against the verifier "
                               f"({', '.join(o.get('verifier') or [])}): {str(o.get('why') or '')[:160]}", account))
        if review.get("status") == "objected":
            why = "; ".join(o.get("why", "") for o in review.get("objections") or []) or "; ".join(m.get("why", "") for m in review.get("missing") or [])
            out.append(Finding("SEMANTIC_OBJECTION", "blocked", f"the reviewer's objection to this paragraph stands: {why[:200]}", account))
        elif review.get("status") == "unavailable":
            out.append(Finding("REVIEW_PENDING", "review", f"a review of this paragraph's meaning was due and did not happen: {str(review.get('why') or '')[:160]}", account))
        flags = [f for f in ((candidate.flags if candidate is not None else []) or [])
                 if f.get("kind") in ("deferred_note", "cause_not_proven", "note_wording_unchecked", "lead_left_to_person", "open_fix",
                                      "review_objection", "review_missing", "period_label_suspect", "read_by_second_model")]
        gaps = [f for f in ((candidate.flags if candidate is not None else []) or []) if f.get("kind") in ("source_gap", "research_open")]
        if gaps:
            # what the workbook does not say is not an error in the paragraph; the person checking it needs to know the paragraph is
            # silent because the source is, and not because it forgot
            # agent.adaptive_research: where the writer looked goes after the cut (a flag of the plain path has no `looked`, so its line is as it was)
            out.append(Finding("SOURCE_GAP", "review", "the workbook does not give: " + "; ".join(
                str(g.get("text") or "")[:110] + (f" ({str(g['looked'])[:220]})" if g.get("looked") else "") for g in gaps[:4]), account))
        contract = (getattr(session, "contracts", None) or {}).get(account)
        conflicts = cl.currency_conflicts(contract) if contract is not None else []
        if conflicts:
            # the databook's own note and its own table label one number in two currencies; a person settles which (2026-12-11, a client deck: 百万美元
            # in a note beside CNY'000, on a loan priced on the LPR)
            out.append(Finding("NOTE_CURRENCY_CONFLICT", "review", "; ".join(
                f"{c['note']} writes {c['written']} ({c['currency']}), the same number as {c['fact']} ({c['line'] or 'the table'}, {c['period']}) which is in CNY: "
                "one of the two is labelled wrongly" for c in conflicts[:2]), account))
        # note_amount and detail_caveat left this list on 2026-11-09 with the deck's orange (claims.HIGHLIGHT_FLAGS): a
        # sentence-level review found them on right sentences far more often than on wrong ones
        if flags:
            kinds: Dict[str, int] = {}
            for f in flags:
                kinds[f["kind"]] = kinds.get(f["kind"], 0) + 1
            out.append(Finding("HUMAN_CHECK", "review", "check against the source: " + ", ".join(f"{n} {k.replace('_', ' ')}" for k, n in kinds.items()),
                               account))
    return out


def session_delivery(session: SourceSession, results: Dict[str, Any], edited: Iterable[str] = (), first_generation: bool = False):
    """The delivery decision for results made against this session's sources: the run's own
    findings plus three it cannot see -- a Financials sheet that ties to almost nothing, a base run nothing ties to
    this workbook, and executive summaries written before the edit. A finding a person dismissed (`session.dismissed_issues`, delivery.apply_dismissals)
    is listed under `dismissed` and no longer counts."""
    from .tools import financials_pairing
    pairing = financials_pairing(session)
    extra = [Finding("FINANCIALS_PAIRING_SUSPECT", "blocked",
                     f"only {pairing['agreeing_latest']} of {pairing['compared']} accounts tie to the Financials sheet on their latest period; "
                     "the sheet may belong to another entity or period")] if pairing["suspect"] else []
    edited = set(edited)
    extra += review_findings(session, [a for a in edited if a in results])
    for account, notes in sorted((getattr(session, "editorial", None) or {}).items()):
        # agent.harness "editor": what the editor would have a person settle, as information (it never changes the deck's status)
        for note in notes:
            extra.append(Finding("EDITORIAL_NOTE", "info", f"[{note.get('kind')}] {note.get('note')}" + (f" Ask: {note['ask']}" if note.get("ask") else ""), account))
    if first_generation:
        # nothing from a base run is in this deck, so nothing about one applies; the summary band is the written overview
        # (each sentence verified against its account), or else the exporter's splice
        if overview_state(session) in ("none", "stale"):
            extra.append(Finding("SUMMARY_SPLICED", "review", "the executive summary band is the exporter's splice of each account's first "
                                 "sentence; no summary was written for this first generation" if overview_state(session) == "none" else
                                 "the executive summary band is the exporter's splice of each account's first sentence; the summary was written for "
                                 "a band of another size than the template's holds now" if _fit_changed(session) else
                                 "the executive summary band is the exporter's splice of each account's first sentence; the summary that was "
                                 "written no longer matches the paragraphs after an edit"))
        short = short_overview_sections(session) if overview_state(session) not in ("none", "stale") else []
        if short:
            extra.append(Finding("SUMMARY_SPLICED", "info", f"the written executive summary of {', '.join(short)} is under half the length asked for, so that "
                                 "band is the exporter's splice of each account's first sentence"))
        if overview_state(session) == "unknown":
            # A session saved before the overview recorded what it was written from is used as it is in the first generation (summary_source), and
            # an edit since then cannot be told. The deck did not say so (a review of 1e0f2ca, 2026-12-11).
            extra.append(Finding("SUMMARY_NOT_REGENERATED", "info", "the executive summary band is the overview saved with this session, which did not "
                                 "record what it was written from: read it against the paragraphs as they are now"))
        for account in results:
            candidate = session.candidates.get(account)
            if candidate is not None and not candidate.validated:
                failed = sum(1 for v in (candidate.outcome or {}).get("verdicts") or [] if v.get("verdict") in ("failed", "unverified"))
                if H.on(session, "grade"):
                    # agent.harness "grade" (the owner, 2026-12-10): a sentence the databook does not support is orange and goes into the deck for a person to
                    # read; only one a fact of the databook contradicts is red, and only red stops the deck
                    red = sum(1 for r in ((results.get(account) or {}).get("agent_4_validation") or {}).get("clause_reviews") or []
                              if r.get("category") == "hallucination")
                    extra.append(Finding("ACCOUNT_NOT_ACCEPTED", "blocked" if red else "review",
                                         f"in the draft with {failed} sentence(s) marked: {red} red (a fact of the databook contradicts it), {failed - red} orange "
                                         "(nothing in the databook supports it, or it could not be checked); a person reads them before delivery", account))
                else:
                    extra.append(Finding("ACCOUNT_NOT_ACCEPTED", "blocked", f"in the draft with {failed} sentence(s) the verifier rejected, "
                                         "marked (red: a figure the databook does not support, or a sentence the agent read and found wrong; orange: refused only for how its "
                                         "prose was read, which no one has read); a person corrects them before delivery", account))
            elif candidate is not None and not candidate.accepted:
                extra.append(Finding("ACCOUNT_NOT_ACCEPTED", "blocked", "every sentence verified, but the write ended before the draft "
                                     "was accepted (a material note or the latest balance left unaddressed): a person completes it", account))
        for account in session.contracts:
            if not str(account).startswith("__") and session.in_scope(account) and account not in results:
                status = ((session.candidates.get(account).review if session.candidates.get(account) else {}) or {}).get("status")
                if status == "objected":
                    extra.append(Finding("SEMANTIC_OBJECTION", "blocked", "not in the deck: the reviewer's objection to its draft stands", account))
                elif status == "unavailable":
                    extra.append(Finding("REVIEW_PENDING", "blocked", "not in the deck: its draft's review was due and did not happen", account))
                else:
                    why = (getattr(session, "draft_failures", None) or {}).get(account)
                    extra.append(Finding("ACCOUNT_NOT_DRAFTED", "blocked", "in scope, but the agent has no accepted paragraph for it"
                                         + (f" (its last attempt {why})" if why else ""), account))
        return apply_dismissals(decide_delivery(selection=session.selection, ai_results=results, bs_is_results=session.bs_is_results, extra_findings=extra),
                                getattr(session, "dismissed_issues", None))
    check = session.base_run_check or {}
    if check.get("status") == "mismatch":
        for reason in (check.get("reasons") or [])[:4]:
            extra.append(Finding("BASE_RUN_MISMATCH", "blocked", f"the base run does not describe this workbook ({reason}); the commentary "
                                 "of accounts you did not edit is out of date"))
    if check.get("status") in ("mismatch", "edited_since"):
        for account in check["accounts"].get("changed") or []:
            if account not in edited:
                extra.append(Finding("BASE_ACCOUNT_CHANGED", "blocked", "the workbook's data for this account differs from what its commentary was written from", account))
    if check.get("status") == "unverified":
        acc = check["accounts"]
        extra.append(Finding("BASE_RUN_UNVERIFIED", "review",
                             f"nothing proves the base run was written from this workbook (no identity file; {acc['matched']} of {acc['in_run']} accounts have "
                             "a matching data fingerprint): the commentary of accounts you did not edit is carried over as it is"))
    if session.base_results and not overview_is_current(session):
        summaries = "the saved executive summaries" if session.base_summaries else "the exporter's splice of each account's first sentence (the base run saved no summary)"
        extra.append(Finding("SUMMARY_NOT_REGENERATED", "info" if session.base_summaries else "review",
                             f"the executive summary band is {summaries}, written before this edit: read it against the edited paragraph"))
    return apply_dismissals(decide_delivery(selection=session.selection, ai_results=results, bs_is_results=session.bs_is_results, extra_findings=extra),
                            getattr(session, "dismissed_issues", None))


def layout_problems(deck_path: str, slides: List[int]) -> Dict[str, Any]:
    """inspect_pptx on a deck: the blocking findings on the given slides, and how many warnings sit elsewhere."""
    inspector = _load_inspect_pptx()
    layout = inspector.inspect_pptx(deck_path, inspector._load_config(None), quiet=True)
    problems: List[str] = []
    for detail in layout.get("warning_details") or []:
        m = re.search(r"Slide (\d+)", str(detail))
        if m and int(m.group(1)) in slides and any(needle.lower() in str(detail).lower() for _k, needle in BLOCKING_LAYOUT):
            problems.append(str(detail))
    return {"problems": problems, "warnings_elsewhere": max(len(layout.get("warning_details") or []) - len(problems), 0),
            "content_slides": layout.get("content_slides"), "total_slides": layout.get("total_slides")}


def export_session_deck(session: SourceSession, accounts: List[str], out_path: str = "", first_generation: bool = False) -> Dict[str, Any]:
    from ..pptx import build_pptx_structured_payloads, export_pptx_from_structured_data_combined
    from ..workbook import resolved_mapping_keys
    from ..pptx.helpers import _rendered_bullet_label
    from .tools import ToolError

    template = REPO_ROOT / "fdd_utils" / "template.pptx"
    if not template.exists():
        raise ToolError("NO_TEMPLATE", f"template not found: {template}")
    results = merged_results(session, accounts, first_generation=first_generation)
    delivery = session_delivery(session, results, edited=accounts, first_generation=first_generation)
    payloads = build_pptx_structured_payloads(results, session.mappings, bs_is_results=session.bs_is_results, dfs=session.dfs,
                                              resolved_keys=resolved_mapping_keys(getattr(session, "resolution", None)))
    stem = re.sub(r"[^\w\-]", "_", session.entity_name or Path(session.workbook_path).stem or "deck")
    target = out_path or str(REPO_ROOT / "fdd_utils" / "output" / f"{stem}_agent_{time.strftime('%Y%m%d_%H%M%S')}.pptx")
    Path(target).parent.mkdir(parents=True, exist_ok=True)
    target = labelled_path(target, delivery)
    is_chinese = session.language in ("Chi", "Chn", "chinese", "Chinese")
    export_pptx_from_structured_data_combined(
        str(template), payloads["BS"], payloads["IS"], target,
        project_name=session.entity_name or Path(session.workbook_path).stem or None,
        language="chinese" if is_chinese else "english",
        temp_path=session.financials_from or session.workbook_path, selected_sheet=session.financials_sheet,
        is_chinese_databook=is_chinese, bs_is_results=session.bs_is_results, model_type=None,
        skip_summary_ai=True, pre_generated_summaries=summary_source(session, first_generation),
        mappings=session.mappings,
        financials_from=session.financials_from, delivery=delivery)
    # The QoE and NAV pages (agent.nav_qoe and the tick box), added to the saved deck before it is read back, so the manifest lists their tables and
    # their findings reach the delivery. Appended after the others: no slide number above changes. Nothing happens, and nothing is said, when either
    # switch is off (nav_qoe.enabled), so a deck made without them is the deck it always was.
    from . import nav_qoe
    bridge_pages = nav_qoe.append_to_deck(session, target, str(template), delivery, "chinese" if is_chinese else "english",
                                          project_name=session.entity_name or Path(session.workbook_path).stem or None)
    # agent.adaptive_research: what each account's writer looked up and how its write ended, beside the findings (it never moves the deck's status); nothing when the switch is off
    from .controller import account_research_record
    researched = account_research_record(session, accounts)
    if researched:
        delivery.extras["account_research"] = researched

    touched: Dict[str, List[int]] = {}
    for account in accounts:
        fragments = text_fragments(cl.render_claims(session.candidates[account].claims))
        labels = [_rendered_bullet_label(item, is_chinese) for statement in payloads.values() for item in statement
                  if str(item.get("account_name") or item.get("mapping_key") or "") == account]
        touched[account] = slides_with_text(target, fragments)
        if not touched[account]:
            delivery.add("ACCOUNT_NOT_IN_DECK", "blocked", "the edited commentary was not found on any slide", account)

    touched_slides = sorted({n for slides in touched.values() for n in slides})
    checked = layout_problems(target, touched_slides)
    problems, layout = checked["problems"], checked
    for problem in problems:
        delivery.add("LAYOUT_PROBLEM", "review", problem[:200])
    # Which paragraph of which slide says what, from which facts: the manifest a returned deck is read against.
    from ..pptx import lineage
    public, internal = lineage.build_manifest(
        target, [item for statement in payloads.values() for item in statement], is_chinese=is_chinese,
        source_version=session.source_version, contracts=session.contracts,
        claims_by_account={a: session.candidates[a].claims for a in accounts}, binding=session.binding.to_dict())
    lineage.stamp_deck(target, public, internal)
    # What the post-export checks found can change the label the file was named with.
    target = relabel_deck(target, delivery)
    record = {"path": target, "delivery": delivery.to_dict(), "touched_slides": touched, "touched_slide_numbers": touched_slides,
              "layout": {"content_slides": layout.get("content_slides"), "total_slides": layout.get("total_slides"),
                         "problems_on_touched_slides": problems, "warnings_elsewhere": layout["warnings_elsewhere"]},
              "manifest": {"elements": len(public["elements"]), "deck_id": public["deck_id"]},
              "source_version": session.source_version}
    if bridge_pages:
        record["bridge_pages"] = bridge_pages
    # "ok" is what a later gate may rely on: the deck was made, nothing blocks it, no touched slide has a
    # layout problem. The digests bind the record to the exact candidates it exported.
    record["ok"] = not problems and delivery.status != "blocked"
    record["candidates"] = {a: session.candidates[a].claims_digest for a in accounts}
    session.exports.append(record)
    if problems:
        raise ToolError("LAYOUT_PROBLEM", f"{len(problems)} layout problem(s) on the touched slides {touched_slides}", record)
    if delivery.status == "blocked":
        raise ToolError("DELIVERY_BLOCKED", "the deck was exported as a draft and is not deliverable: " + "; ".join(delivery.reasons(limit=3)), record)
    return record
