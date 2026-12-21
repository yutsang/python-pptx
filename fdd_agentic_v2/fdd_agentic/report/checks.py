"""The hard conditions of a report, held by Python.

A paragraph is checked when it is written and again whenever the report is checked:

  refused (it does not enter the report; the tool says why)
    a cite that names nothing, that was never shown to the model in this session, or that holds something else since the workbook was read
    again; a figure that could not be computed; a direction the figure does not have; a tab's total stated where the Financials says
    otherwise; a typed amount, percentage or (beside a figure) period that nothing cited holds; a cause said to be the databook's with no text
    of the databook behind it

  marked for a person (it enters the report, the deck colours it, the delivery says so)
    a figure read from the grid whose unit or period only the agent read; a breakdown that does not add up to its total; an account the
    Financials does not tie; a typed number nothing cited holds; a cause that is the agent's own inference (shown as one)

What a paragraph should say, which figures matter and how far to look are not here: they are the agent's. There is no word list and no rule
about how a sentence is phrased: the checks read the cites, the forms and the digits."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from ..errors import ToolError
from . import handles as H
from .state import BAND, BODY, BRIDGE, ITEM, SUMMARY, Paragraph, Section

RED, ORANGE, BLUE = "hallucination", "reasoning", "inference"
_NUMBER = re.compile(r"(?<![A-Za-z_\d.])\d[\d,]*(?:\.\d+)?")
_ENDS = "。！？；;!?"


@dataclass
class Checked:
    ok: bool = True
    refusals: List[Dict[str, str]] = field(default_factory=list)
    rendered: str = ""
    cites: List[Dict[str, Any]] = field(default_factory=list)
    marks: List[Dict[str, Any]] = field(default_factory=list)

    def refuse(self, code: str, message: str) -> None:
        self.ok = False
        if not any(r["code"] == code and r["message"] == message for r in self.refusals):
            self.refusals.append({"code": code, "message": message})

    def mark(self, code: str, severity: str, message: str, clause: str, colour: str = ORANGE) -> None:
        self.marks.append({"code": code, "severity": severity, "message": message, "clause": clause, "colour": colour})


def sentence_spans(text: str) -> List[Tuple[int, int]]:
    """Where each sentence of the text starts and ends: after 。！？；;!? and after a full stop that a space or the end follows."""
    spans, start, n = [], 0, len(text)
    for i, ch in enumerate(text):
        end = ch in _ENDS or (ch == "." and (i + 1 == n or text[i + 1].isspace()) and not (i > 0 and text[i - 1].isdigit() and i + 1 < n and text[i + 1].isdigit()))
        if ch == "\n":
            end = True
        if end:
            if text[start:i + 1].strip():
                spans.append((start, i + 1))
            start = i + 1
    if text[start:].strip():
        spans.append((start, n))
    return spans


def _period_key(mention: Dict[str, Any]) -> Tuple[Any, ...]:
    if mention["kind"] == "date":
        return (mention["year"], mention["month"], mention["day"])
    if mention["kind"] == "month":
        return (mention["year"], mention["month"])
    return (mention["year"],)


def _period_matches(key: Tuple[Any, ...], periods: List[str]) -> bool:
    for p in periods:
        try:
            y, m, d = (int(x) for x in str(p)[:10].split("-"))
        except Exception:                                                    # noqa: BLE001
            continue
        if key == (y, m, d)[:len(key)]:
            return True
    return False


def _contract_checks(contract: Any, period: Optional[str]) -> Dict[str, str]:
    return {c["kind"]: c["status"] for c in (getattr(contract, "checks", None) or []) if c.get("period") == period}


def _where(record: Dict[str, Any]) -> str:
    if record.get("where"):
        return str(record["where"])
    sheet, row = record.get("sheet"), record.get("row")
    if sheet and row is not None:
        return f"{sheet}, row {int(row) + 1}"
    return str(sheet or record.get("formula") or "")


def _cite_entry(record: Dict[str, Any], how: str) -> Dict[str, Any]:
    out = {"cite": record["cite"], "identity": record["identity"], "kind": record.get("dkind") or record.get("kind"), "how": how, "where": _where(record)}
    if record.get("value") is not None:
        out["value"] = round(float(record["value"]), 6 if record.get("measure") == "percent" else 2)
    if record.get("period"):
        out["period"] = record["period"]
    if record.get("line"):
        out["line"] = str(record["line"])[:80]
    return out


def check_paragraph(session: Any, section: Section, text: str, *, reason: Optional[Dict[str, Any]] = None, role: str = BODY) -> Checked:
    """A paragraph as the agent wrote it, held to the evidence. `Checked.ok` False means it may not enter the report as it stands."""
    from ..ai import figures
    evidence, source = session.evidence, session.source
    chinese = evidence.chinese
    out = Checked()
    text = str(text or "").strip()
    if not text:
        out.refuse("EMPTY", "the paragraph is empty")
        return out
    home = "" if section.kind == SUMMARY else section.key
    admitted = set(getattr(getattr(source, "selection", None), "admitted_keys", None) or [])
    # -- the cites ---------------------------------------------------------------------------------------------------------
    pieces: List[Tuple[int, int, str, Optional[Dict[str, Any]]]] = []
    records: List[Dict[str, Any]] = []
    for handle in H.parse(text):
        if handle.problem:
            out.refuse("BAD_HANDLE", f"{handle.raw}: {handle.problem}")
            continue
        try:
            record = evidence.resolve(home, handle.account, handle.ref, raw=handle.raw)
        except ToolError as exc:
            out.refuse(exc.code, exc.message)
            continue
        if record["kind"] == "fact" and "period" not in handle.forms:
            contract = (source.contracts or {}).get(record["account"])
            status = _contract_checks(contract, record.get("period"))
            if record.get("role") == "total" and status.get("total_vs_financials") == "mismatch" and record.get("basis") != "financials":
                out.refuse("NOT_THE_FINANCIALS_FIGURE", f"{record['cite']} is the tab's total for {record.get('period')}, and the Financials says otherwise: state the "
                                                        "Financials figure of that period (the evidence lists it); the difference can be described with a computed figure")
                continue
        try:
            printed = H.render_one(record, handle.forms, chinese)
        except H.RenderError as exc:
            out.refuse(exc.code, exc.message)
            continue
        record = dict(record, forms=list(handle.forms), printed=printed)
        records.append(record)
        pieces.append((handle.start, handle.end, printed, record))
    if not out.ok:
        return out
    # -- the text the deck prints, and where each printed figure sits in it ------------------------------------------------------
    rendered, masked, cursor, placed = [], [], 0, []
    for start, end, printed, record in pieces:
        rendered.append(text[cursor:start])
        masked.append(text[cursor:start])
        at = sum(len(x) for x in rendered)
        rendered.append(printed)
        masked.append(" " * len(printed))
        placed.append((at, at + len(printed), record))
        cursor = end
    rendered.append(text[cursor:])
    masked.append(text[cursor:])
    out.rendered = "".join(rendered).strip()
    lead = len("".join(rendered)) - len("".join(rendered).lstrip())
    masked_text = "".join(masked)[lead:lead + len(out.rendered)]
    placed = [(a - lead, b - lead, r) for a, b, r in placed]
    if "{{" in out.rendered or "}}" in out.rendered:
        out.refuse("BAD_HANDLE", "the paragraph still holds '{{' or '}}' after its handles were printed: a handle is written {{F3}} or {{F3|form}}")
        return out
    # -- the reason, when the paragraph gives one ----------------------------------------------------------------------------------
    reason = dict(reason or {})
    status = str(reason.get("status") or "").strip().lower()
    sources: List[Dict[str, Any]] = []
    if status not in ("", "none", "databook", "inference"):
        out.refuse("BAD_REASON", "reason.status is databook (the databook's own text says so, and you cite that text) or inference (your own reading of the figures)")
    for token in reason.get("sources") or []:
        account, ref = H.split_token(str(token))
        try:
            sources.append(evidence.resolve(home, account, ref, raw=str(token)))
        except ToolError as exc:
            out.refuse(exc.code, f"reason source {token}: {exc.message}")
    if status == "databook":
        texts = [s for s in sources if s.get("measure") == "text"]
        numeric = [s for s in sources if s.get("measure") != "text"]
        if numeric:
            out.refuse("NOT_A_REASON_SOURCE", f"{', '.join(s['cite'] for s in numeric)} hold figures, and a figure does not say why: a cause the databook gives is cited to "
                                              "the databook's words (a note, a remark, a text you pinned). If the cause is your own reading of the figures, say status: inference")
        elif not texts:
            out.refuse("REASON_WITHOUT_SOURCE", "status databook needs the text of the databook that says so in reason.sources (a note N#, or a text pinned with pin_evidence)")
    if role == ITEM and status not in ("databook", "inference"):
        out.refuse("REASON_STATUS_REQUIRED", "the reason of a bridge item says where it comes from: reason.status databook (with the text cited) or inference")
    if not out.ok:
        return out
    if status == "inference":
        out.mark("REASON_INFERRED", "info", "the cause given here is the agent's inference from the figures, not a statement of the databook", out.rendered, BLUE)
    # -- marks on what was cited -----------------------------------------------------------------------------------------------------
    spans = sentence_spans(out.rendered)

    def sentence_of(position: int) -> Tuple[int, int]:
        return next(((a, b) for a, b in spans if a <= position < b), (0, len(out.rendered)))

    def clause_at(position: int) -> str:
        a, b = sentence_of(position)
        return out.rendered[a:b].strip()

    for a, _b, record in placed:
        if record["kind"] == "fact":
            contract = (source.contracts or {}).get(record["account"])
            perm = ((getattr(contract, "permissions", None) or {}).get(record.get("period")) or {})
            if record.get("role") == "component" and perm and not perm.get("explain_with_detail", True):
                out.mark("DETAIL_NOT_TIED", "review", f"the breakdown of {record['account']} at {record.get('period')} does not add up to its total: "
                                                      f"{record['cite']} is a line of it", clause_at(a))
            if admitted and record["account"] not in admitted and not str(record["account"]).startswith("__"):
                out.mark("ACCOUNT_NOT_TIED", "review", f"{record['account']} has no Financials line it ties to: {record['cite']} is the tab's own figure", clause_at(a))
        elif record["kind"] == "pin":
            if record.get("tie") and record["tie"].get("status") == "mismatch":
                out.mark("PIN_DOES_NOT_TIE", "review", f"{record['cite']} ({record['where']}) was pinned against {record['tie']['to']} and does not tie to it "
                                                       f"(difference {record['tie']['difference_yuan']:,.0f} yuan)", clause_at(a))
            elif record.get("unconfirmed"):
                out.mark("FIGURE_AS_READ", "review", f"{record['cite']} is a figure the agent read from {record['where']}: its unit or period is as the agent read it, "
                                                     "not confirmed by a header or a tie", clause_at(a))
            for note in record.get("notes") or []:
                out.mark("PIN_UNIT_NOTE", "review", f"{record['cite']}: {note}", clause_at(a))
    # -- what the model typed itself: periods, amounts, percentages, other numbers ---------------------------------------------------
    cited = records + sources
    pool = " \n ".join(str(x) for r in cited for x in (r.get("text"), r.get("line"), r.get("label"), " ".join(r.get("rows_summed") or [])) if x)
    pool_periods = [_period_key(m) for m in figures.period_mentions(pool)]
    pool_amounts = [a["value"] for a in figures.text_amounts(pool)]
    pool_numbers = {m.group(0).replace(",", "").rstrip("0").rstrip(".") if "." in m.group(0) else m.group(0).replace(",", "") for m in _NUMBER.finditer(pool)}
    account_periods: List[str] = []
    if home:
        account_periods = list(getattr((source.contracts or {}).get(home), "periods", None) or [])
    else:
        account_periods = sorted({p for c in (source.contracts or {}).values() for p in (getattr(c, "periods", None) or [])})
    taken: List[Tuple[int, int]] = []
    for mention in figures.period_mentions(masked_text):
        taken.append((mention["start"], mention["end"]))
        key = _period_key(mention)
        a, b = sentence_of(mention["start"])
        here = [r for x, _y, r in placed if a <= x < b and "period" not in r.get("forms", [])]
        here_periods = [p for r in here for p in (r.get("periods") or [])]
        if _period_matches(key, here_periods) or key in pool_periods:
            continue
        if here:
            out.refuse("PERIOD_MISMATCH", f"the sentence \"{out.rendered[a:b].strip()[:120]}\" names {mention['text']} beside figures of "
                                          f"{', '.join(sorted(set(here_periods))) or 'no period'}: print a figure's period with its own handle ({{{{REF|period}}}})")
        elif _period_matches(key, account_periods) or _period_matches(key, [p for r in cited for p in (r.get("periods") or [])]):
            continue
        else:
            out.mark("UNTRACED_DATE", "review", f"{mention['text']} is a date nothing cited holds", out.rendered[a:b].strip())
    cited_values = [(r, float(r["value"])) for r in cited if r.get("value") is not None and r.get("measure") == "money"]
    for amount in figures.text_amounts(masked_text):
        taken.append((amount["start"], amount["end"]))
        value, tolerance = abs(float(amount["value"])), float(amount.get("tolerance") or 0.5)
        hit = next((r for r, v in cited_values if abs(abs(v) - value) <= max(tolerance, H.printed_precision(v, chinese))), None)
        if hit is None and not any(abs(abs(v) - value) <= max(tolerance, 0.5) for v in pool_amounts):
            out.refuse("UNTRACED_FIGURE", f"{amount['written']} is typed in the paragraph and nothing it cites holds that amount: print a figure with its handle, "
                                          "or cite the databook text that states it")
        elif hit is not None and (float(hit["value"]) < 0) != (amount.get("sign") == "-") and abs(float(hit["value"])) > 0:
            out.mark("TYPED_SIGN", "review", f"{amount['written']} is typed {'without' if hit['value'] < 0 else 'with'} a minus and {hit['cite']} is "
                                             f"{'below' if hit['value'] < 0 else 'above'} zero: a handle prints the sign itself", clause_at(amount["start"]))
    cited_pcts = [abs(float(r["pct"])) * 100 for r in cited if r.get("pct") is not None]
    pool_pcts = [abs(p["value"]) for p in figures.text_percents(pool)]
    for pct in figures.text_percents(masked_text):
        taken.append((pct["start"], pct["end"]))
        value, tolerance = abs(float(pct["value"])), max(float(pct.get("tolerance") or 0.05), 0.05)
        if not any(abs(v - value) <= tolerance for v in cited_pcts + pool_pcts):
            out.refuse("UNTRACED_FIGURE", f"{pct['written']} is typed in the paragraph and nothing it cites holds that percentage: compute it (compute gives a ref "
                                          "to print) or cite the databook text that states it")
    for m in _NUMBER.finditer(masked_text):
        if any(a < m.end() and m.start() < b for a, b in taken):
            continue
        token = m.group(0).replace(",", "")
        token = token.rstrip("0").rstrip(".") if "." in token else token
        if not token or ("." not in token and len(token) <= 2):
            continue                                                         # a small count ("3 tenants", "90 days"): prose, not a measured figure
        if token in pool_numbers:
            continue
        if re.fullmatch(r"(19|20)\d{2}", token) and _period_matches((int(token),), account_periods + [p for r in cited for p in (r.get("periods") or [])]):
            continue                                                         # a year of the account's own periods, written bare
        out.mark("UNTRACED_NUMBER", "review", f"{m.group(0)} is typed in the paragraph and nothing it cites holds it", clause_at(m.start()))
    if not out.ok:
        return out
    seen_cites = set()
    for record, how in [(r, "handle") for r in records] + [(s, "source") for s in sources]:
        if (record["cite"], how) not in seen_cites:
            seen_cites.add((record["cite"], how))
            out.cites.append(_cite_entry(record, how))
    return out


def recheck_paragraph(session: Any, section: Section, paragraph: Paragraph) -> List[Dict[str, Any]]:
    """The marks a stored paragraph earns now: it is checked again from its own text, and each cite compared with what it held when the
    paragraph was written. A paragraph that would be refused today is red (the source changed under it)."""
    if paragraph.by == "person":
        return check_person_text(session, section, paragraph.rendered)
    now = check_paragraph(_Unseen(session), section, paragraph.text, reason=paragraph.reason, role=paragraph.role)
    if not now.ok:
        first = now.refusals[0]
        return [{"code": "SOURCE_CHANGED" if first["code"] in ("STALE_REF", "NO_SUCH_REF") else first["code"], "severity": "blocked",
                 "message": f"the paragraph no longer holds against the workbook as it reads now: {first['message']}", "clause": paragraph.rendered, "colour": RED}]
    was = {c["cite"]: c["identity"] for c in paragraph.cites}
    changed = [c["cite"] for c in now.cites if c["cite"] in was and was[c["cite"]] != c["identity"]]
    if changed or now.rendered != paragraph.rendered:
        return [{"code": "SOURCE_CHANGED", "severity": "blocked", "message": "the figures behind the paragraph changed since it was written"
                 + (f" ({', '.join(changed)})" if changed else "") + ": it must be written again from the evidence as it is now",
                 "clause": paragraph.rendered, "colour": RED}]
    return now.marks


def check_person_text(session: Any, section: Section, text: str) -> List[Dict[str, Any]]:
    """The marks of a paragraph a person typed. It is theirs and is kept as typed; Python still reads its amounts and percentages against the
    evidence of the section (every figure of the account, or of the statement's accounts for a summary) and marks, for the reviewer, each one
    that nothing there holds. Nothing is refused and nothing is rewritten."""
    from ..ai import figures
    source, evidence = session.source, session.evidence
    contracts = source.contracts or {}
    if section.kind == SUMMARY:
        keys = [k for k, s in session.report.sections.items() if s.statement == section.statement and k in contracts]
    else:
        keys = [section.key] if section.key in contracts else []
    values: List[float] = []
    pcts: List[float] = []
    for key in keys:
        contract = evidence.contract(key)
        values += [abs(float(f["value"])) for f in contract.facts if f.get("value") is not None]
        for d in contract.derived:
            if d.get("value") is not None:
                values.append(abs(float(d["value"])))
            if d.get("pct") is not None:
                pcts.append(abs(float(d["pct"])) * 100)
    for record in list(evidence.computed.values()) + list(evidence.pins.values()):
        if record.get("value") is not None and record.get("measure", "money") == "money":
            values.append(abs(float(record["value"])))
        if record.get("pct") is not None:
            pcts.append(abs(float(record["pct"])) * 100)
    marks = [{"code": "TYPED_BY_PERSON", "severity": "info", "message": "typed by a person and kept as typed", "clause": text, "colour": ""}]
    spans = sentence_spans(text)

    def clause_at(position: int) -> str:
        a, b = next(((a, b) for a, b in spans if a <= position < b), (0, len(text)))
        return text[a:b].strip()

    for amount in figures.text_amounts(text):
        value, tolerance = abs(float(amount["value"])), float(amount.get("tolerance") or 0.5)
        if not any(abs(v - value) <= max(tolerance, H.printed_precision(v, evidence.chinese)) for v in values):
            marks.append({"code": "UNTRACED_FIGURE", "severity": "review", "colour": ORANGE, "clause": clause_at(amount["start"]),
                          "message": f"{amount['written']} was typed by a person and no figure of the section's evidence holds that amount"})
    for pct in figures.text_percents(text):
        value, tolerance = abs(float(pct["value"])), max(float(pct.get("tolerance") or 0.05), 0.05)
        if not any(abs(v - value) <= tolerance for v in pcts):
            marks.append({"code": "UNTRACED_FIGURE", "severity": "review", "colour": ORANGE, "clause": clause_at(pct["start"]),
                          "message": f"{pct['written']} was typed by a person and no figure of the section's evidence holds that percentage"})
    return marks


class _Unseen:
    """The session with an evidence ledger that does not ask whether a ref was shown: a recheck compares identities itself."""

    def __init__(self, session: Any):
        self.source = session.source
        self.evidence = _UnseenEvidence(session.evidence)


class _UnseenEvidence:
    def __init__(self, evidence: Any):
        self._e = evidence
        self.chinese = evidence.chinese

    def resolve(self, home: str, account: str, ref: str, *, raw: str = "", need_seen: bool = True) -> Dict[str, Any]:
        return self._e.resolve(home, account, ref, raw=raw, need_seen=False)


# -- the report as a whole ---------------------------------------------------------------------------------------------------

def accepted_by_person(section: Section, paragraph: Paragraph, mark: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """The person's acceptance that covers this mark, if there is one: same paragraph, same printed text, same code. A blocked mark cannot be
    accepted, and an acceptance does not follow a paragraph that was written again."""
    if mark.get("severity") != "review":
        return None
    for entry in getattr(section, "accepted", None) or []:
        if entry.get("paragraph") == paragraph.id and entry.get("code") == mark.get("code") and entry.get("text") == paragraph.rendered:
            return entry
    return None


def check_report(session: Any) -> Dict[str, Any]:
    """Everything a person should know before the deck goes out, and what the agent could still do about it. Changes nothing but the marks
    of the paragraphs (each is rechecked)."""
    evidence, report = session.evidence, session.report
    stale = evidence.recheck_computed() + evidence.recheck_pins()
    findings: List[Dict[str, Any]] = []

    def add(code: str, severity: str, message: str, section: str = "", fixable: bool = False, sections: Optional[List[str]] = None) -> None:
        findings.append({"code": code, "severity": severity, "section": section, "message": message, "fixable": fixable}
                        | ({"sections": list(sections)} if sections else {}))

    for key, section in report.sections.items():
        for paragraph in section.paragraphs:
            paragraph.marks = recheck_paragraph(session, section, paragraph)
            for mark in paragraph.marks:
                accepted = accepted_by_person(section, paragraph, mark)
                if accepted:
                    # a person read the marked sentence and accepted it as it stands: the mark stays on the paragraph and in the lineage, and the delivery
                    # lists it as accepted, with who and when. Only a person's own action reaches here (product.accept_mark); no tool of the agent does.
                    mark["accepted"] = accepted
                    add("ACCEPTED_BY_PERSON", "info", f"{paragraph.id}: {mark['code']} accepted by {accepted.get('by') or 'a person'} ({accepted.get('at')})"
                        + (f": {accepted['note']}" if accepted.get("note") else "") + f" -- {mark['message']}", key)
                    continue
                add(mark["code"], mark["severity"], f"{paragraph.id}: {mark['message']}", key, fixable=mark["severity"] == "blocked")
        if not section.dealt_with():
            what = {SUMMARY: "the summary of the page is not written", BRIDGE: "the page has its table and no commentary"}.get(section.kind, "no commentary and no decision to leave it without")
            add("SECTION_NOT_DEALT_WITH", "review", what, key, fixable=True)
        elif section.skipped and not section.paragraphs:
            add("SECTION_LEFT_BY_AGENT", "info", f"left without commentary by the agent: {section.skipped}", key)
        if section.kind == BRIDGE and section.paragraphs and not any(p.role == BAND for p in section.paragraphs):
            add("BRIDGE_BAND_NOT_WRITTEN", "review", "the page has no band (the sentences beside the table)", key, fixable=True)
        for item in section.open_items:
            add("OPEN_ITEM", "review", item, key)
        for remark in section.remarks:
            if remark.get("flag"):
                add("PERSON_FLAG", "review", f"a person flagged this section: {str(remark.get('text') or '')[:200]}", key)
    if stale:
        add("EVIDENCE_STALE", "info", f"{len(stale)} computed or pinned figure(s) no longer hold and cannot be cited until made again: {', '.join(stale[:12])}")
    layout = report.layout or {}
    if layout and layout.get("revision") == report.revision:
        for problem in layout.get("problems") or []:
            add(problem.get("code", "LAYOUT"), problem.get("severity", "review"), problem.get("message", ""), problem.get("section", ""), fixable=True,
                sections=problem.get("sections"))
    elif any(s.paragraphs for s in report.sections.values()):
        add("LAYOUT_NOT_PREVIEWED", "info", "the report changed since its last layout preview (or has had none): the export measures it again")
    order = {"blocked": 0, "review": 1, "info": 2}
    findings.sort(key=lambda f: order.get(f["severity"], 3))
    worst = "blocked" if any(f["severity"] == "blocked" for f in findings) else "review_required" if any(f["severity"] == "review" for f in findings) else "ready"
    return {"status": worst, "findings": findings,
            "counts": {s: sum(1 for f in findings if f["severity"] == s) for s in ("blocked", "review", "info")},
            "sections": {k: ("written" if s.paragraphs else "left: " + s.skipped if s.skipped else "not dealt with") for k, s in report.sections.items()}}
