"""agent.harness "grade": what is red and what is orange, and the second agent that stands between a sentence and red.

The owner, 2026-12-10: a sentence the databook does not support is orange; only one a FACT of the databook contradicts is red; red should be rare,
because the agent first looks in the databook for what backs the sentence and another agent then reads it. The verifier already says which of its
codes are contradictions (claims.GRADE_CONTRADICTS) and to_legacy_result(grade=True) colours by that. This module is the rest:

  pick       the refused sentences a second reading is for: a failed finding in a dimension that can be red, and not a refusal the binding reader
             (controller._adjudicate) already settles
  hints      Python looks in the databook for the figures of the sentence (explore.grep) and says where they are: the cell, its row and column
             labels, the period. The second agent reads them; a figure found elsewhere in the book is not a contradiction
  check      the second agent says "contradicts" with the ref of the fact that does, or "not contradicted". Python holds it: the fact exists in this
             account, belongs to a period the sentence writes, and the sentence writes no figure equal to it. A sentence the codes already call a
             contradiction can only be cleared to orange by the reader, never made worse; one they call unsupported can be made red only by a fact
             Python can point at. A reply that does not hold changes nothing: the codes' own grade stands.
"""
from __future__ import annotations

from typing import Any, Dict, List, Optional, Tuple

from ..ai import claims as cl

MAX_PICKED = 8
MAX_FIGURES = 3
MAX_HITS = 3

GRADE_SYSTEM = (
    "A rule-based checker refused sentences of a financial due diligence report. For each one you decide ONE thing: does a FACT of the\n"
    "workbook say something different from the sentence (red), or is the sentence only not backed by the facts it cites (orange)?\n"
    "- contradicts: a fact in CITED FACTS or OTHER FACTS says otherwise: another figure for the same line and period, the opposite sign or\n"
    "  direction, a different unit, a different period or a different party. Name that fact by its ref.\n"
    "- not contradicted: nothing in the workbook says otherwise. A figure that no cited fact carries is not a contradiction: it may sit under\n"
    "  another ref, in a cell of the workbook that HINTS shows, or in none, and then it is unsupported and stays orange. A rule that misread the\n"
    "  sentence's wording is not a contradiction either.\n"
    "Be strict about 'contradicts': a sentence that is only unproven, or only worded differently from the notes, is not contradicted.\n"
)
GRADE_PROTOCOL = (
    'Reply with exactly ONE JSON object: {"verdicts": [{"index": <n>, "contradicts": true|false, "ref": "<ref of the fact that contradicts, '
    'when contradicts is true>", "why": "<one sentence>"}]}\n'
)


def pick(outcome: Dict[str, Any]) -> List[int]:
    """The sentences a second reading is for (at most MAX_PICKED): failed on a finding that can be red, and not only on the readings the agent's
    binding reader settles (those stay with it)."""
    out: List[int] = []
    for n, v in enumerate(outcome.get("verdicts") or []):
        if v.get("verdict") != "failed":
            continue
        failed = [f for f in v.get("findings") or [] if f.get("severity") == "failed" and f.get("dimension") in cl._RED_DIMENSIONS]
        # not a sentence whose refusals are all the binding reader's (JUDGEABLE), or all the ones no reading can clear (UNCLEARABLE: the answer is
        # known before it is asked, and a paid call was made for it: a review of 1f496ac)
        if failed and not all(f.get("code") in cl.JUDGEABLE or f.get("code") in cl.UNCLEARABLE for f in failed):
            out.append(n)
    return out[:MAX_PICKED]


def hints(source: Any, claim: Dict[str, Any]) -> List[str]:
    """Where the figures of the sentence are in the databook, one line each, from Python's own search (explore.grep): never an error, a book that
    cannot be searched has no hints."""
    try:
        from . import explore as E
        spans = [sp for sp in cl.text_amounts(str(claim.get("text") or "")) if (cl._currency_at(str(claim.get("text") or ""), sp["start"], sp["end"]) == "CNY")]
    except Exception:                                                        # noqa: BLE001
        return []
    lines: List[str] = []
    for span in spans[:MAX_FIGURES]:
        try:
            found = E.grep(source, number=abs(span["value"]), unit="yuan", max_hits=MAX_HITS)
        except Exception:                                                    # noqa: BLE001 -- a figure too small to search, a sheet that cannot be read
            continue
        for h in (found.get("hits") or [])[:MAX_HITS]:
            lines.append(f"{span['written']} is in {h['sheet']}!{h['cell']} ({h.get('row_label') or '-'} / {h.get('col_label') or '-'}, "
                         f"{h.get('period') or 'no period'}, {h.get('sign')} sign)")
        if not found.get("hits"):
            lines.append(f"{span['written']} is in no cell of the workbook that can be read")
    return lines


def _fact_period(item: Dict[str, Any]) -> List[str]:
    if item.get("period") and item.get("basis") != "derived":
        return [str(item["period"])]
    return [str(p) for p in (item.get("periods") or ([item.get("period")] if item.get("period") else []))]


def check(claim: Dict[str, Any], item: Dict[str, Any], contradicted_by_codes: bool) -> Tuple[bool, str]:
    """(holds, why not): the second agent's 'contradicts' with `item` (the fact it named) against what Python can see."""
    text = str(claim.get("text") or "")
    value = item.get("value")
    spans = cl.text_amounts(text)
    periods = _fact_period(item)
    written = list(claim.get("periods") or [])
    if periods and written and not any(p in written for p in periods):
        said = cl.period_mentions(text)
        if not any(cl.mention_matches(m, p) for m in said for p in periods):
            return False, f"the fact is of {', '.join(periods)}; the sentence is about {', '.join(written)}"
    if contradicted_by_codes:
        return True, ""
    if value is None or not isinstance(value, (int, float)):
        return False, "the fact has no figure to differ from the sentence's"
    if not spans:
        return False, "the sentence writes no amount for the fact to differ from"
    if any(abs(abs(float(value)) - sp["value"]) <= sp["tolerance"] for sp in spans):
        return False, "the sentence writes that fact's own figure"
    return True, ""


def apply(claims: List[Dict[str, Any]], outcome: Dict[str, Any], picked: List[int], turn: Optional[Dict[str, Any]], contract: Any,
          by: str = "model") -> Tuple[List[Dict[str, Any]], Dict[str, int], Dict[int, str]]:
    """The claims with `judged` set where the second agent's reading holds. Returns (claims, counts, {index: what to tell the writer})."""
    counts = {"asked": len(picked), "contradicts": 0, "cleared": 0, "not_held": 0}
    feedback: Dict[int, str] = {}
    replies: Dict[int, Dict[str, Any]] = {}
    for item in (turn or {}).get("verdicts") or []:
        if isinstance(item, dict):
            try:
                replies[int(item.get("index"))] = item
            except (TypeError, ValueError):
                continue
    out = list(claims)
    for n in picked:
        reply = replies.get(n)
        if reply is None or n >= len(out):
            counts["not_held"] += 1
            continue
        why = str(reply.get("why") or "")[:300]
        failed = [f for f in (outcome["verdicts"][n].get("findings") or []) if f.get("severity") == "failed"]
        by_codes = any(cl.finding_grade(f) == "contradicts" for f in failed)
        if reply.get("contradicts") is True:
            ref = str(reply.get("ref") or "")
            item = contract.fact(ref) or next((d for d in contract.derived if d.get("ref") == ref), None) if (contract is not None and ref) else None
            if item is None:
                counts["not_held"] += 1
                feedback[n] = f"the reading names {ref or 'no fact'}, which is not a fact of this account"
                continue
            holds, reason = check(out[n], item, by_codes)
            if not holds:
                counts["not_held"] += 1
                feedback[n] = f"the reading does not hold against {ref}: {reason}"
                continue
            out[n] = dict(out[n], judged={"verdict": cl.JUDGED_CONTRADICTS, "by": by, "ref": ref, "why": why, "of": cl.judgement_key(out[n], str(getattr(contract, "account", "") or ""))})
            counts["contradicts"] += 1
            feedback[n] = f"{ref} contradicts it: {why}" if why else f"{ref} contradicts it"
        elif reply.get("contradicts") is False and why:
            out[n] = dict(out[n], judged={"verdict": cl.JUDGED_NOT_CONTRADICTED, "by": by, "why": why,
                                             "of": cl.judgement_key(out[n], str(getattr(contract, "account", "") or ""))})
            counts["cleared"] += 1
        else:
            counts["not_held"] += 1
    return out, counts, feedback
