"""The report as the session holds it: sections, their paragraphs, and what a person said about them.

A section is an account's commentary, the summary band of a statement page, or a bridge page (QoE, NAV). A paragraph keeps the text the agent
wrote (with its handles), the text the deck prints, what it cites (each with the identity the evidence had when it was written) and the marks
Python put on it. Nothing here is written by a tool except through `Report.put` and `Report.drop`; a person's remarks live beside the
paragraphs and no tool of the agent's touches them."""
from __future__ import annotations

import time
from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List, Optional

ACCOUNT, SUMMARY, BRIDGE = "account", "summary", "bridge"
BODY, BAND, ITEM = "body", "band", "item"
SUMMARY_KEYS = {"BS": "summary:BS", "IS": "summary:IS"}


@dataclass
class Paragraph:
    id: str
    text: str                                   # as written, handles and all
    rendered: str = ""                          # as the deck prints it
    role: str = BODY                            # body | band (the band of a bridge page) | item (why a bridge item is there)
    item: str = ""                              # the bridge item an `item` paragraph explains
    reason: Dict[str, Any] = field(default_factory=dict)      # {"status": "databook" | "inference", "sources": [...]} when the paragraph gives a cause
    cites: List[Dict[str, Any]] = field(default_factory=list)
    marks: List[Dict[str, Any]] = field(default_factory=list)
    by: str = "agent"                           # agent | person (a paragraph a person typed is kept as typed and marked as theirs)
    revision: int = 0


@dataclass
class Section:
    key: str
    kind: str
    statement: str                              # BS | IS | QoE | NAV
    title: str
    paragraphs: List[Paragraph] = field(default_factory=list)
    table: str = "auto"                         # the account's breakdown table: auto (the deck's own rule) | show | hide
    skipped: str = ""                           # why the agent leaves the section without commentary
    open_items: List[str] = field(default_factory=list)
    remarks: List[Dict[str, Any]] = field(default_factory=list)   # the person's; kept verbatim, never changed by a tool
    accepted: List[Dict[str, Any]] = field(default_factory=list)  # review marks a person read and accepted: {paragraph, code, text, by, at, note}
    revision: int = 0
    written_at: float = 0.0
    written_on: str = ""                        # the reading of the workbook (session.reading) the agent last wrote in the section on
    aside: Dict[str, Any] = field(default_factory=dict)           # while a run goes on: what the agent wrote on another reading (session.set_aside)

    def text(self) -> str:
        return "\n".join(p.rendered for p in self.paragraphs if p.role == BODY and p.rendered)

    def dealt_with(self) -> bool:
        return bool(self.paragraphs) or bool(self.skipped)

    def says(self) -> List[Any]:
        """What the agent decided for the section, to tell whether a call changed it: a revision counts the same text written again as well. Of a paragraph it is all that
        a call may say of one (tools/report.py: PARAGRAPH), where it stands on a bridge page included (the review of d445f5d)."""
        return [[(p.text, p.role, p.item, p.reason) for p in self.paragraphs], self.skipped, list(self.open_items), self.table]

    def aside_words(self) -> str:
        """What the agent is told of what was set aside, until it writes in the section again: that there was something, not what it said."""
        if not self.aside or self.aside["revision"] != self.revision:
            return ""
        counted = [(len(self.aside["paragraphs"]), "paragraph(s)"), (len(self.aside["open_items"]), "open item(s)"), (int(bool(self.aside["skipped"])), "decision to leave it")]
        return "set aside, written before the workbook was read as it is now: " + ", ".join(f"{n} {what}" for n, what in counted if n) + "; write again what still stands"


@dataclass
class Report:
    language: str = "Eng"
    entity: str = ""
    project: str = ""
    sections: Dict[str, Section] = field(default_factory=dict)
    submitted: Dict[str, Any] = field(default_factory=dict)       # what the agent said when it submitted, and when
    layout: Dict[str, Any] = field(default_factory=dict)          # the last preview: pages, fill, problems, and the report revision it measured
    revision: int = 0

    def section(self, key: str) -> Optional[Section]:
        return self.sections.get(key)

    def keys(self, kind: Optional[str] = None, statement: Optional[str] = None) -> List[str]:
        return [k for k, s in self.sections.items() if (kind is None or s.kind == kind) and (statement is None or s.statement == statement)]

    def touch(self, section: Section) -> None:
        self.revision += 1
        section.revision += 1
        section.written_at = time.time()

    def next_id(self, section: Section) -> str:
        used = {p.id for p in section.paragraphs}
        n = len(section.paragraphs) + 1
        while f"p{n}" in used:
            n += 1
        return f"p{n}"

    def to_dict(self) -> Dict[str, Any]:
        return {"language": self.language, "entity": self.entity, "project": self.project, "submitted": dict(self.submitted), "layout": dict(self.layout),
                "revision": self.revision, "sections": {k: asdict(s) for k, s in self.sections.items()}}

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "Report":
        report = cls(language=str(data.get("language") or "Eng"), entity=str(data.get("entity") or ""), project=str(data.get("project") or ""),
                     submitted=dict(data.get("submitted") or {}), layout=dict(data.get("layout") or {}), revision=int(data.get("revision") or 0))
        for key, raw in (data.get("sections") or {}).items():
            raw = dict(raw)
            paragraphs = [Paragraph(**p) for p in raw.pop("paragraphs", [])]
            report.sections[key] = Section(paragraphs=paragraphs, **raw)
        return report


def build_sections(source: Any, *, include_bridges: bool = False) -> Dict[str, Section]:
    """The sections of a report over this reading of the workbook: every account the selection admitted, in the order of the statements; the
    summary band of each statement that has accounts; a page for each bridge table found, when the person asked for them."""
    from ..pptx.payloads import _build_statement_order
    from ..workbook import mapping_key_for_account
    sections: Dict[str, Section] = {}
    mappings = getattr(source, "mappings", None) or {}
    resolved = getattr(source, "resolved_keys", None) or (getattr(source, "resolution", None) or {}).get("resolved_keys") if hasattr(source, "resolution") else None
    results = getattr(source, "bs_is_results", None) or {}
    admitted = list(getattr(getattr(source, "selection", None), "admitted_keys", None) or [])
    accounts = [a for a in (admitted or list(getattr(source, "contracts", {}) or {})) if not str(a).startswith("__")]
    ordered: Dict[str, List[Any]] = {"BS": [], "IS": []}
    for statement, frame_key in (("BS", "balance_sheet"), ("IS", "income_statement")):
        order, _names = _build_statement_order(results.get(frame_key), mappings)
        for account in accounts:
            contract = (source.contracts or {}).get(account)
            kind = str(getattr(contract, "statement_type", "") or "").upper()[:2]
            if kind != statement:
                continue
            try:
                key = mapping_key_for_account(account, mappings, resolved if isinstance(resolved, dict) else None)
            except Exception:                                                # noqa: BLE001 -- an account with no mapping key is ordered last, not dropped
                key = None
            ordered[statement].append((order.get(key, order.get(account, 9999)), account))
    for statement in ("BS", "IS"):
        rows = [a for _o, a in sorted(ordered[statement], key=lambda item: item[0])]
        if rows:
            sections[SUMMARY_KEYS[statement]] = Section(SUMMARY_KEYS[statement], SUMMARY, statement,
                                                        "Balance sheet summary" if statement == "BS" else "Income statement summary")
        for account in rows:
            sections[account] = Section(account, ACCOUNT, statement, account)
    if include_bridges:
        from ..ai.bridge_contract import ACCOUNT_OF
        for kind in ("QoE", "NAV"):
            if ACCOUNT_OF[kind] in (source.contracts or {}):
                sections[ACCOUNT_OF[kind]] = Section(ACCOUNT_OF[kind], BRIDGE, kind, kind)
    return sections
