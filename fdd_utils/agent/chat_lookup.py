"""Read-only chat investigation, bounded independently of the paragraph writer.

A source block is context, never a new financial fact. Search hits get the existing
search tool's N refs; the normal claim verifier still decides what they support.
"""
from __future__ import annotations

import json
import re
from typing import Any, Dict, List

from . import tools as T

CHAT_TOOLS = frozenset({
    "inspect_sources", "get_account_evidence", "compute_analysis", "trace_claim",
    "numerical_summary", "diff_sources", "read_source_block", "search_notes",
    "cross_account_evidence", "adjustment_evidence", "get_account_components",
    "explain_mapping", "describe_account", "propose_layout", "find_capability",
    "explain_capability", "code_overview",
})
MAX_LOOKUPS = 6
#: agent.harness (hands): the survey's read-only hands on the workbook, for the model's own calls in a chat. bind and unbind are not here: a question
#: authorizes reading, and how a tab is read changes only when a person applies it.
CHAT_HANDS = frozenset({"map", "grep", "stages", "read", "lookup"})
#: agent.harness (notes, recall, playbooks): the model's own notes and the playbooks; they change nothing in the workbook, the comment or the deck
CHAT_HARNESS = {"remember": "notes", "forget": "notes", "recall": "recall", "playbook": "playbooks"}


def chat_allowed(harness: frozenset) -> frozenset:
    """The tools a chat turn may call beyond CHAT_TOOLS, for the harness parts that are on (none when it is off)."""
    names = {n for n, part in CHAT_HARNESS.items() if part in harness}
    if "hands" in harness:
        names |= CHAT_HANDS
    return frozenset(names)


def account_for(session: Any, request: str) -> str:
    """Prefer the account Step 3 explicitly frames, not a name in quoted context."""
    framed = re.match(r"^\[([^\]]+)\]", request)
    if framed:
        return session.resolve_account(framed.group(1)) or ""
    message = request.split("CONTEXT FROM THE PAGE", 1)[0]
    hits = [a for a in session.contracts if a and a in message]
    hits = [a for a in hits if not any(a != b and a in b for b in hits)]
    return hits[0] if len(hits) == 1 else ""


def unsupported_answer(answer: Any, account: str) -> List[Dict[str, Any]]:
    """Unresolved is for gaps/questions, not a back door for uncited prose."""
    if not isinstance(answer, dict):
        return []
    bad = []
    for claim in answer.get("claims") or []:
        if isinstance(claim, dict) and not (claim.get("cites") or claim.get("cause_cites")):
            bad.append({"text": str(claim.get("text") or ""), "account": claim.get("account") or account,
                        "refs": [], "where": [], "findings": [{"code": "CHAT_UNSUPPORTED", "message": "Even a descriptive factual answer needs a source reference returned by a tool."}],
                        "check": "Locate and cite the supporting F/D/N reference; raw source-block cells alone are not verified facts."})
    gap_words = re.compile(r"\b(not|no|unknown|missing|unresolved|needs?|pending|confirm|check|question|propose|cannot|couldn.t|could not)\b|[?？]|未|不|缺|待|需|无法|無法|确认|確認|核实|核實|建议|建議|提议|提議", re.I)
    for text in answer.get("unresolved") or []:
        if not gap_words.search(str(text)):
            bad.append({"text": str(text), "account": account, "refs": [], "where": [],
                        "findings": [{"code": "CHAT_UNSUPPORTED", "message": "A freeform assertion cannot be placed in unresolved. Use a verified cited claim, or name the specific missing evidence/question."}],
                        "check": "Read the source and cite a verified claim; unresolved must describe a gap, not assert a financial fact."})
    return bad


def _queries(request: str, account: str) -> List[str]:
    # Search individual terms, not the user's entire sentence (search_notes uses
    # a match threshold for phrases). Take them from the request, never invent a
    # counterparty or a cause. Two terms at most; the account is a last resort.
    terms = re.findall(r"质押|抵押|担保|借款|贷款|利率|租金|回款|调整|重分类|减值|账龄|受限|pledge|collateral|guarantee|loan|interest|rent|adjustment|impairment|ageing", request, re.I)
    quoted = re.findall(r'[“"「]([^”"」]{2,40})[”"」]', request)
    return list(dict.fromkeys(terms + quoted + [account]))[:2]


class ChatLookup:
    """At most six existing tools; no model, write, export, or layout application."""

    def __init__(self, controller: Any, request: str):
        self.controller = controller
        self.account = account_for(controller.session, request)
        self.request = request
        self.traces: List[Dict[str, Any]] = []
        self.attempted = set()
        self.expanded = False

    def call(self, name: str, args: Dict[str, Any]) -> Any:
        key = (name, repr(sorted(args.items())))
        if key in self.attempted or len(self.traces) >= MAX_LOOKUPS:
            return None
        self.attempted.add(key)
        result = T.call_tool(self.controller.session, name, args)
        self.controller._absorb(name, args, result)
        self.controller.transcript.append({"tool": name, "args": args, "result": result.to_dict()})
        self.observe(name, args, result, automatic=True)
        return result

    def observe(self, name: str, args: Dict[str, Any], result: Any, *, automatic: bool = False) -> None:
        hands = name in CHAT_HANDS and not automatic and (result.error or {}).get("code") != "CHAT_READ_ONLY"
        if not automatic and not hands and name not in ("read_source_block", "search_notes", "trace_claim", "describe_account"):
            return
        data = result.data or {}
        trace = {"tool": name, "args": dict(args), "ok": result.ok, "automatic": automatic}
        if hands:
            # 2026-12-09 (a review of the third run): map, grep, read and lookup return no F/D/N ref, so a turn that read three ranges of the tab with them added nothing the
            # progress count could see and was stopped as going round in circles. A range or a word not read before in the turn is progress: the query is what tells reads apart.
            trace["query"] = json.dumps(args, sort_keys=True, ensure_ascii=False, default=str)[:200]
        if result.error:
            trace["error"] = dict(result.error)
        if data.get("location"):
            trace["location"] = data["location"]
        if data.get("sheet"):
            trace["sheet"] = data["sheet"]
        if name == "search_notes" and result.ok:
            trace.update(query=args.get("query"), matches=data.get("total_matches", 0),
                         hits=[{k: h.get(k) for k in ("location", "ref")} for h in data.get("hits") or []],
                         searched=data.get("searched"), limits=data.get("limits"))
        elif data.get("limits"):
            trace["limits"] = data["limits"]
        self.traces.append(trace)

    def start(self) -> None:
        if self.account:
            self.call("get_account_evidence", {"account": self.account})
            self.call("read_source_block", {"account": self.account, "row": 1, "rows_before": 0, "rows_after": 29, "max_cols": 40})

    def expand(self) -> bool:
        """Read a cited row and search source notes before accepting a gap."""
        if self.expanded or not self.account or not self.controller.session.workbook_path:
            return False
        self.expanded = True
        if not self.traces:
            self.start()
        contract = self.controller.session.contracts[self.account]
        # Prioritise the exact rejected sentence's refs; otherwise inspect a
        # source note/detail row beyond the heading read.
        refs = re.findall(r"\b[FN]\d+\b", self.request)
        items = [contract.fact(r) or contract.note(r) for r in refs]
        items += list(contract.notes) + list(contract.facts)
        # agent.harness "focus" (2026-12-09, the review of the third run): the reads this makes by itself stay on the account's own tab and on an adjustments sheet. A line that
        # asked why 其他非流动资产 was highlighted had five reads made for it, of the revenue tab and a loan tab, which filled the prompt and left the model blind.
        from .investigate import in_scope_sheet, own_sheets
        own = own_sheets(contract) if "focus" in (getattr(self.controller, "harness", None) or ()) else None
        item = next((i for i in items if i and i.get("sheet") and (own is None or in_scope_sheet(i["sheet"], own))
                     and (i.get("address") or (i.get("row") is not None and i["row"] >= 29))), None)
        if item:
            self.call("read_source_block", {"account": self.account, "ref": item["ref"], "rows_before": 2, "rows_after": 8, "max_cols": 40})
        for query in _queries(self.request, self.account):
            result = self.call("search_notes", {"account": self.account, "query": query, "max_hits": 4, "skip_financials": True})
            if result and result.ok:
                hits = result.data.get("hits") or []
                hit = next((h for h in hits if own is None or in_scope_sheet(h.get("sheet"), own)), None) if own is not None else next(iter(hits), None)
                if hit and hit.get("ref"):
                    self.call("read_source_block", {"account": self.account, "ref": hit["ref"], "rows_before": 2, "rows_after": 4, "max_cols": 40})
        return True


def rejected_details(verdicts: List[Dict[str, Any]], claims: List[Dict[str, Any]] = None, contracts: Dict[str, Any] = None) -> List[Dict[str, Any]]:
    """Exact refused words plus every objection and concrete evidence to check."""
    out = []
    for index, verdict in enumerate(verdicts or []):
        if verdict.get("verdict") not in ("failed", "unverified"):
            continue
        claim = (claims or [])[index] if index < len(claims or []) else {}
        refs = list(dict.fromkeys(list(claim.get("cites") or []) + list(claim.get("cause_cites") or [])))
        account = verdict.get("account") or claim.get("account") or ""
        contract = (contracts or {}).get(account)
        where = []
        for ref in refs:
            item = (contract.fact(ref) or contract.note(ref)) if contract else None
            if item:
                location = f"{item.get('sheet') or '?'}!{item['address']}" if item.get("address") else f"{item.get('sheet') or '?'}!row {int(item['row']) + 1}" if item.get("row") is not None else str(item.get("sheet") or "source row not recorded")
                where.append(f"{ref}: {location}")
            else:
                where.append(f"{ref}: reference not found" if contract else ref)
        findings = [{k: f.get(k) for k in ("code", "message", "ref")} for f in verdict.get("findings") or [] if f.get("severity") in ("failed", "review")]
        out.append({"text": str(verdict.get("text") or claim.get("text") or ""), "account": account,
                    "refs": refs, "where": where, "findings": findings,
                    "check": "Check the cited source row, period, unit, basis and any note supporting the explanation." if refs else "No supporting reference was cited. Locate the source row/note before stating this sentence as fact."})
    return out


def rejection_text(detail: Dict[str, Any]) -> str:
    findings = "; ".join(f"[{f.get('code')}] {f.get('message') or ''}" + (f" ({f['ref']})" if f.get("ref") else "") for f in detail.get("findings") or [])
    return f"Rejected sentence: “{detail['text']}”\n{findings or 'Could not verify this sentence.'}\nReferences: {', '.join(detail.get('where') or detail.get('refs') or []) or 'none'}.\nWhat to check: {detail['check']}"


def trace_text(traces: List[Dict[str, Any]]) -> str:
    lines = []
    for trace in traces or []:
        tool = trace["tool"]
        if trace.get("error"):
            err = trace["error"]
            lines.append(f"- {tool}: [{err.get('code')}] {err.get('message')}")
        elif trace.get("location"):
            lines.append(f"- {tool}: {trace['location']}")
        elif tool == "search_notes":
            scan = trace.get("searched") or {}
            matches = trace.get("matches", 0)
            scope = f"{scan.get('sheets_scanned', '?')} visible sheet(s), up to 4,000 rows / 40 columns per sheet; hidden sheets skipped"
            locations = ", ".join(h.get("location") or "" for h in trace.get("hits") or [])
            lines.append(f"- search_notes({trace.get('query')!r}): {matches} matching cell(s){' at ' + locations if locations else '; not found within the searched scope'} ({scope}{'; scan truncated' if scan.get('truncated') else ''}).")
        else:
            lines.append(f"- {tool}: {trace.get('sheet') or trace.get('args', {}).get('account') or 'workbook'}")
    return "Workbook investigation (read-only):\n" + "\n".join(lines) if lines else ""
