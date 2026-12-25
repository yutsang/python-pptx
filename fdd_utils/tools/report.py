"""Tools that write the report.

A section is written as paragraphs whose figures are handles ({{F3}}, {{AR:F3|period}}, {{F3|name}}, {{C1|up}}): Python prints them, checks the
paragraph, and answers with the text the deck will carry and whatever it marked. A paragraph that cannot be held to the evidence is not
written, and the answer says why, so the next call can put it right. A section can be edited one paragraph at a time, and left without
commentary with a reason. Nothing here touches what a person wrote about a section."""
from __future__ import annotations

import json
from dataclasses import replace
from typing import Any, Dict, List, Optional

from ..errors import ToolError
from ..report import checks as K
from ..report.state import ACCOUNT, BAND, BODY, BRIDGE, ITEM, SUMMARY, SUMMARY_KEYS, Paragraph, Section
from ..runtime.registry import MAX_RESULT_CHARS, READ, WRITE, Tool, obj

PARAGRAPH = {
    "type": "object", "additionalProperties": False, "required": ["text"],
    "properties": {
        "text": {"type": "string", "description": "the paragraph, with a handle wherever a figure or a figure's period is printed"},
        "reason": {"type": "object", "additionalProperties": False, "description": "only when the paragraph says WHY something is so",
                   "properties": {"status": {"type": "string", "enum": ["databook", "inference"],
                                             "description": "databook: the databook's own words say so (cite them in sources). inference: your reading of the figures"},
                                  "sources": {"type": "array", "items": {"type": "string"}, "description": "refs behind the reason: notes (N#), pinned text (X#), figures for an inference"}}},
        "role": {"type": "string", "enum": ["body", "band", "item"], "description": "bridge pages only: band (beside the table), item (why one item is there), body"},
        "item": {"type": "string", "description": "bridge pages, role item: the item's name as the page lists it"},
    },
}


def section_of(session: Any, name: str) -> Section:
    """The section a tool call names: an account, 'summary:BS' / 'summary:IS', or a bridge page (QoE, NAV)."""
    text = str(name or "").strip()
    sections = session.report.sections
    if text in sections:
        return sections[text]
    low = text.casefold().replace(" ", "")
    for statement, key in SUMMARY_KEYS.items():
        if low in (key.casefold(), f"summary{statement.casefold()}", f"{statement.casefold()}summary", f"summary:{statement.casefold()}"):
            if key in sections:
                return sections[key]
    try:
        key = session.evidence.account_key(text)
    except ToolError:
        key = None
    if key and key in sections:
        return sections[key]
    raise ToolError("UNKNOWN_SECTION", f"the report has no section '{name}'" + (f" ('{key}' was read from the workbook and is not in the report)" if key else ""),
                    {"sections": list(sections)})


def _page_items(session: Any, section: Section) -> List[str]:
    from ..pptx.bridge_slides import item_schedule
    bridge = (getattr(session.source, "bridges", None) or {}).get(section.statement)
    if bridge is None:
        return []
    return [str(r.get("lead") or "") for r in item_schedule(bridge, "chinese" if session.evidence.chinese else "english") if r.get("type") in ("item", "child")]


def _show(paragraph: Paragraph) -> Dict[str, Any]:
    out: Dict[str, Any] = {"id": paragraph.id, "prints": paragraph.rendered}
    if paragraph.role != BODY:
        out["role"] = paragraph.role
    if paragraph.item:
        out["item"] = paragraph.item
    if paragraph.by != "agent":
        out["typed_by"] = paragraph.by
    if paragraph.marks:
        out["marks"] = [f"[{m['severity']}] {m['code']}: {m['message']}" for m in paragraph.marks]
    return out


def _check_all(session: Any, section: Section, items: List[Dict[str, Any]]) -> List[Any]:
    names = _page_items(session, section) if section.kind == BRIDGE else []
    results = []
    for raw in items:
        role = str(raw.get("role") or BODY)
        if section.kind != BRIDGE and role != BODY:
            checked = K.Checked()
            checked.refuse("BAD_ROLE", "role band and role item are for the QoE and NAV pages; an account or a summary has body paragraphs only")
        elif role == ITEM and str(raw.get("item") or "") not in names:
            checked = K.Checked()
            checked.refuse("UNKNOWN_ITEM", f"the page lists no item '{raw.get('item')}'; its items are: {'; '.join(names) or 'none'}")
        else:
            checked = K.check_paragraph(session, section, str(raw.get("text") or ""), reason=raw.get("reason"), role=role)
        results.append((raw, role, checked))
    return results


def _commit(session: Any, section: Section, **decided: Any) -> None:
    """Put what a call decided into the section, at once and last: whatever refuses the call has refused it by now. (The review of 416a7f4, 2026-12-23: a
    call was refused for its table choice with its text already in the report.)"""
    for name, value in decided.items():
        setattr(section, name, value)
    section.written_on = session.reading()
    session.report.touch(section)


def _open(session: Any, name: str) -> Section:
    """The section a call may write in."""
    section = section_of(session, name)
    refused = session.may_write(section.key)
    if refused:
        raise ToolError("OUT_OF_SCOPE", refused)
    return section


def write_section(session: Any, args: Dict[str, Any]) -> Dict[str, Any]:
    section = _open(session, args["section"])
    items = list(args.get("paragraphs") or [])
    if not items and args.get("table") is None and args.get("open_items") is None:
        raise ToolError("BAD_ARGS", "give paragraphs to write, a table choice, or open_items")
    if args.get("table") is not None and section.kind != ACCOUNT:
        raise ToolError("BAD_ARGS", "a table choice is for an account section")
    results = _check_all(session, section, items)
    if any(not c.ok for _r, _role, c in results):
        outcome = []
        for i, (_raw, _role, checked) in enumerate(results, start=1):
            outcome.append({"paragraph": i, "ok": True, "would_print": checked.rendered} if checked.ok
                           else {"paragraph": i, "ok": False, "refused": [f"{r['code']}: {r['message']}" for r in checked.refusals]})
        raise ToolError("NOT_WRITTEN", "nothing was written: at least one paragraph cannot be held to the evidence. Put the refused paragraph(s) right and send the "
                                       "section again", {"section": section.key, "paragraphs": outcome})
    report = session.report
    table_note = ""
    # the page prints the databook's remark itself, and a paragraph that is the remark would stand after it: it is not kept, and that is said, not refused
    from ..report.render import is_its_remark
    repeats = [r for r in results if r[1] == ITEM and is_its_remark(session, section, str(r[0].get("item")), r[2].rendered)]
    results = [r for r in results if r not in repeats]
    decided: Dict[str, Any] = {}
    if results:
        append = str(args.get("mode") or "replace") == "append"
        kept = list(section.paragraphs) if append else [p for p in section.paragraphs if p.by == "person"]
        fresh: List[Paragraph] = []
        draft = replace(section, paragraphs=list(kept))
        for raw, role, checked in results:
            paragraph = Paragraph(id=report.next_id(draft), text=str(raw.get("text") or "").strip(), rendered=checked.rendered, role=role,
                                  item=str(raw.get("item") or "") if role == ITEM else "", reason=dict(raw.get("reason") or {}), cites=checked.cites,
                                  marks=checked.marks, revision=section.revision + 1)
            draft.paragraphs.append(paragraph)
            fresh.append(paragraph)
        decided.update(paragraphs=draft.paragraphs if append else fresh + kept, skipped="")
    if args.get("table") is not None:
        decided["table"] = str(args["table"])
        from ..report.render import deck_names
        if not (deck_names(session).get(section.key) or {}).get("table_rows"):
            table_note = "this account has no breakdown table the renderer can draw, so the choice changes nothing on the page"
    if args.get("open_items") is not None:
        decided["open_items"] = [str(x).strip()[:400] for x in args["open_items"] if str(x).strip()]
    _commit(session, section, **decided)
    out: Dict[str, Any] = {"section": section.key, "paragraphs": [_show(p) for p in section.paragraphs],
                           "characters": sum(len(p.rendered) for p in section.paragraphs)}
    if section.kind == ACCOUNT:
        out["table"] = section.table
        if table_note:
            out["table_note"] = table_note
    if repeats:
        out["not_kept"] = {"items": [str(raw.get("item")) for raw, _role, _checked in repeats], "because": "the page already prints the databook's own remark on each of them, and the paragraph is that remark word for word. Nothing more is needed there "
                                                        "unless you have something the remark does not say"}
    near = [K.close_to_the_remark(p.item, words) for p, words in K.near_their_remarks(session, section)]
    if near:
        out["close_to_the_remark"] = near
    if section.open_items:
        out["open_items"] = section.open_items
    return out


def _paragraph(section: Section, name: Any) -> Paragraph:
    found = next((p for p in section.paragraphs if p.id == str(name)), None)
    if found is None:
        raise ToolError("UNKNOWN_PARAGRAPH", f"{section.key} has no paragraph {name}", {"paragraphs": [p.id for p in section.paragraphs]})
    return found


def edit_paragraph(session: Any, args: Dict[str, Any]) -> Dict[str, Any]:
    section = _open(session, args["section"])
    paragraph = _paragraph(section, args["paragraph"])
    if paragraph.by == "person":
        raise ToolError("TYPED_BY_PERSON", f"{section.key} {paragraph.id} was typed by a person and stays as typed")
    if args.get("delete"):
        _commit(session, section, paragraphs=[p for p in section.paragraphs if p.id != paragraph.id])
        return {"section": section.key, "deleted": paragraph.id, "paragraphs": [_show(p) for p in section.paragraphs]}
    if not str(args.get("text") or "").strip():
        raise ToolError("BAD_ARGS", "give the paragraph's new text, or delete: true")
    reason = args.get("reason") if args.get("reason") is not None else paragraph.reason
    checked = K.check_paragraph(session, section, str(args["text"]), reason=reason, role=paragraph.role)
    if not checked.ok:
        raise ToolError("NOT_WRITTEN", "the paragraph was left as it was: the new text cannot be held to the evidence",
                        {"section": section.key, "refused": [f"{r['code']}: {r['message']}" for r in checked.refusals]})
    new = replace(paragraph, text=str(args["text"]).strip(), rendered=checked.rendered, reason=dict(reason or {}), cites=checked.cites, marks=checked.marks,
                  revision=paragraph.revision + 1)
    _commit(session, section, paragraphs=[new if p.id == paragraph.id else p for p in section.paragraphs])
    return {"section": section.key, "paragraph": _show(new)}


def leave_section(session: Any, args: Dict[str, Any]) -> Dict[str, Any]:
    section = _open(session, args["section"])
    if any(p.by == "person" for p in section.paragraphs):
        raise ToolError("TYPED_BY_PERSON", f"{section.key} holds a paragraph a person typed: it is not left out by the agent")
    _commit(session, section, paragraphs=[], skipped=str(args["why"]).strip()[:400])
    return {"section": section.key, "left_without_commentary": section.skipped,
            "note": "the statement's table on the page still shows its balance; the delivery lists it as left by the agent, with this reason"}


PART = 6_000                            # characters of a paragraph in one answer, when the whole of it does not fit: as printed, as written, and the marks on it
SMALLEST = 200                          # ... and no fewer, however many marks there are on them


def _in_full(paragraph: Paragraph) -> Dict[str, Any]:
    return dict(_show(paragraph), written_as=paragraph.text, **({"reason": paragraph.reason} if paragraph.reason else {}))


def _one_paragraph(section: Section, paragraph: Paragraph, offset: int) -> Dict[str, Any]:
    out = {"section": section.key, "paragraph": _in_full(paragraph)}
    too_long = lambda: len(json.dumps(out, ensure_ascii=False)) > MAX_RESULT_CHARS                        # noqa: E731
    if not offset and not too_long():
        return out
    whole, size = max(len(paragraph.rendered), len(paragraph.text)), PART
    while True:                                                             # the review of 7afac68: 6,000 characters with a mark on every ten were 57,710 in the answer
        end = offset + size
        marks = [m for m in paragraph.marks if offset <= max(0, paragraph.rendered.find(m.get("clause") or "")) < end]
        out["paragraph"] = dict(_in_full(replace(paragraph, rendered=paragraph.rendered[offset:end], text=paragraph.text[offset:end], marks=marks)), characters=whole)
        if size == SMALLEST or not too_long():
            break
        size = max(SMALLEST, size // 2)
    shown = out["paragraph"].get("marks") or []
    if too_long() and len(shown) > 50:                                      # one sentence with hundreds of figures: every mark on it stands where it begins
        out["paragraph"].update(marks=shown[:50], marks_not_shown=len(shown) - 50)
    if whole > end:
        out["goes_on_at_offset"] = end
    return out


def read_report(session: Any, args: Dict[str, Any]) -> Dict[str, Any]:
    report = session.report
    if args.get("paragraph") and not args.get("section"):
        raise ToolError("BAD_ARGS", "name the section the paragraph is in")
    if args.get("section"):
        section = section_of(session, args["section"])
        if args.get("paragraph"):
            return _one_paragraph(section, _paragraph(section, args["paragraph"]), max(0, int(args.get("offset") or 0)))
        out: Dict[str, Any] = {"section": section.key, "kind": section.kind, "statement": section.statement, "paragraphs": [_in_full(p) for p in section.paragraphs]}
        if section.kind == ACCOUNT:
            out["table"] = section.table
        if section.skipped:
            out["left_without_commentary"] = section.skipped
        if section.open_items:
            out["open_items"] = section.open_items
        if section.aside_words():
            out["set_aside"] = section.aside_words()
        if section.remarks:
            out["person_remarks"] = [r.get("text") for r in section.remarks]
        # the review of 02033ff: what could be written could not be read back, and there was nothing narrower to ask for
        if len(json.dumps(out, ensure_ascii=False)) > MAX_RESULT_CHARS:
            out["paragraphs"] = [{"id": p.id, "characters": len(p.rendered), "begins": p.rendered[:120], **({"marks": len(p.marks)} if p.marks else {})} for p in section.paragraphs]
            out["too_long_for_one_answer"] = "read it a paragraph at a time: section and paragraph"
        return out
    rows = []
    for key, section in report.sections.items():
        row: Dict[str, Any] = {"section": key, "kind": section.kind, "statement": section.statement,
                               "state": "written" if section.paragraphs else ("left: " + section.skipped) if section.skipped else "not written"}
        if section.paragraphs:
            row["characters"] = sum(len(p.rendered) for p in section.paragraphs)
            marks = sum(len([m for m in p.marks if m["severity"] != "info"]) for p in section.paragraphs)
            if marks:
                row["marks_for_review"] = marks
        if section.open_items:
            row["open_items"] = len(section.open_items)
        if section.aside_words():
            row["set_aside"] = section.aside_words()
        if section.remarks:
            row["person_remarks"] = [r.get("text") for r in section.remarks]
        rows.append(row)
    out = {"language": report.language, "sections": rows}
    if session.edit_scope is not None:
        out["this_run_may_change"] = list(session.edit_scope)
    if report.layout and report.layout.get("revision") == report.revision:
        out["layout"] = "previewed at this revision: " + (f"{len(report.layout.get('problems') or [])} problem(s)" if report.layout.get("problems") else "no problem measured")
    return out


TOOLS: List[Tool] = [
    Tool("read_report", "The report as it stands: every section and its state, or one section in full (what each paragraph prints, how it was written, its marks, "
                        "the person's remarks, open items).",
         obj({"section": {"type": "string", "description": "one section: an account, summary:BS, summary:IS, QoE or NAV"},
              "paragraph": {"type": "string", "description": "one paragraph of it, by its id"}, "offset": {"type": "integer", "description": "skip this many characters of the paragraph (paging)"}}),
         read_report, READ),
    Tool("write_section", "Write a section (it replaces what the agent wrote there before; mode append adds). Figures are handles: {{F3}} the amount, {{F3|period}} its period, "
                          "{{AR:F3}} another account's, {{C1|up}} / {{C1|down}} a movement whose direction you state, {{C1|pct,up}} its percentage, {{C1|base}} the date it is "
                          "measured from, {{C2}} a share, {{F3|name}} the name the databook gives the line (a line, and another account, is named this way next to its figure). Python "
                          "prints them, checks every paragraph and answers with the printed text and its marks; if any paragraph is refused nothing is written and "
                          "the answer says why. A paragraph that gives a cause carries `reason`. `table`: show or hide the account's breakdown table (list_accounts says which accounts have one). "
                          "`open_items`: what the databook leaves unanswered, for the person who reviews.",
         obj({"section": {"type": "string", "description": "an account, summary:BS, summary:IS, QoE or NAV"},
              "paragraphs": {"type": "array", "items": PARAGRAPH, "maxItems": 30},
              "mode": {"type": "string", "enum": ["replace", "append"]}, "table": {"type": "string", "enum": ["auto", "show", "hide"]},
              "open_items": {"type": "array", "items": {"type": "string"}, "maxItems": 12}}, ["section"]), write_section, WRITE),
    Tool("edit_paragraph", "Change or delete one paragraph of a section, leaving the others as they are.",
         obj({"section": {"type": "string"}, "paragraph": {"type": "string", "description": "the paragraph's id (p1, p2 ...)"}, "text": {"type": "string"},
              "reason": PARAGRAPH["properties"]["reason"], "delete": {"type": "boolean"}}, ["section", "paragraph"]), edit_paragraph, WRITE),
    Tool("leave_section", "Decide that a section gets no commentary, with the reason (for instance a balance too small to matter). The decision is recorded and shown "
                          "to the reviewer; the statement's table still shows the account.",
         obj({"section": {"type": "string"}, "why": {"type": "string"}}, ["section", "why"]), leave_section, WRITE),
]
