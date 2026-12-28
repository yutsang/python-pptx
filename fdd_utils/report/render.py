"""From the report to the deck, through the renderer the company already uses.

The renderer (fdd_utils/pptx) is the old product's, copied: it fills the company template, keeps its masters, draws native tables, packs the
commentary into the template's slots and adds the QoE and NAV pages. This module is the adapter: it hands the renderer the report's printed
text in the shape it takes, the marks as coloured clauses, the summary bands, the agent's table choices and the delivery decision.

`preview` is the same path into a scratch file, followed by the deck inspector: what the agent is told about the layout is measured on the
deck it would get. `export` writes the deck, its delivery sidecar and its lineage sidecar (which paragraph rests on which cells)."""
from __future__ import annotations

import difflib
import json
import os
import re
import tempfile
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .. import paths
from ..delivery import DeliveryDecision, Finding, _selection_findings, _statement_findings, labelled_path, write_sidecar
from . import checks as K
from .state import ACCOUNT, BAND, BODY, BRIDGE, ITEM, SUMMARY, SUMMARY_KEYS

LINEAGE_SUFFIX = ".lineage.json"


def resolve_template(session: Any, template_path: Optional[str] = None) -> Tuple[str, bool]:
    """(the template to render with, whether it is the stand-in). The company's template is private and lives in fdd_utils/template.pptx of the
    product folder; where it is missing the product draws on a plain stand-in it builds itself, and every delivery says so."""
    from ..pptx.demo_template import build_demo_template, is_demo_template
    chosen = template_path or getattr(session, "template_path", "") or str(paths.template_path())
    if chosen and os.path.exists(chosen):
        return str(chosen), bool(is_demo_template(chosen))
    stand_in = paths.data_dir() / "stand-in-template.pptx"
    if not stand_in.exists():
        stand_in.parent.mkdir(parents=True, exist_ok=True)
        build_demo_template(str(stand_in))
    return str(stand_in), True


def clause_reviews(section: Any) -> List[Dict[str, Any]]:
    """The section's marks as the renderer colours them: red for a paragraph that no longer holds, orange for one a person should read, blue
    for a cause that is the agent's inference. A paragraph with no mark is said to be backed, so the deck does not read as unchecked."""
    reviews: List[Dict[str, Any]] = []
    for p in section.paragraphs:
        if p.role != BODY:
            continue
        coloured = [m for m in p.marks if m.get("colour") and not m.get("accepted")]       # a mark a person accepted is in the lineage, not in the deck's colours
        if not coloured:
            reviews.append({"clause": p.rendered, "supported": True, "category": "data-backed"})
        for m in coloured:
            if m["colour"] == K.BLUE:
                reviews.append({"clause": m["clause"], "supported": True, "category": "reasoning", "tone": "inference", "code": m["code"], "reason": m["message"]})
            else:
                reviews.append({"clause": m["clause"], "supported": False, "category": m["colour"], "code": m["code"], "reason": m["message"]})
    return reviews


def legacy_results(session: Any) -> Dict[str, Any]:
    """{account: {"final": text, "agent_4_validation": {"clause_reviews": [...]}}}: what pptx.payloads builds a deck's commentary from."""
    out: Dict[str, Any] = {}
    for key, section in session.report.sections.items():
        if section.kind != ACCOUNT:
            continue
        text = section.text()
        if not text.strip():
            continue
        out[key] = {"final": text, "agent_4_validation": {"clause_reviews": clause_reviews(section)}}
    return out


def summaries(session: Any) -> Dict[str, str]:
    out: Dict[str, str] = {}
    for statement, key in SUMMARY_KEYS.items():
        section = session.report.sections.get(key)
        if section is not None and section.text().strip():
            out[statement] = section.text()
    return out


def is_its_remark(session: Any, section: Any, item: str, text: str) -> bool:
    """Whether what was written of an item of the QoE or NAV page is the databook's own remark on it, word for word: the page prints the remark itself, once."""
    from ..pptx.bridge_slides import is_the_remark, remarks_of
    bridge = (getattr(session.source, "bridges", None) or {}).get(section.statement) if section.kind == BRIDGE else None
    return bridge is not None and is_the_remark(text, remarks_of(bridge).get(item, ""))


def bridge_inputs(session: Any) -> Tuple[Dict[str, str], Dict[str, List[str]], Dict[str, Dict[str, str]]]:
    """(bands, body, causes) of the QoE and NAV pages: the band beside the title, the paragraphs that open the box, and each item's reason by
    the item's name. A page the agent wrote nothing for has no entry: the renderer then prints the table's own figures as the band and says
    the commentary is not written."""
    bands: Dict[str, str] = {}
    body: Dict[str, List[str]] = {}
    causes: Dict[str, Dict[str, str]] = {}
    joint = "" if session.evidence.chinese else " "
    for section in session.report.sections.values():
        if section.kind != BRIDGE:
            continue
        band = joint.join(p.rendered.strip() for p in section.paragraphs if p.role == BAND and p.rendered.strip())
        if band:
            bands[section.statement] = band
        lines = [p.rendered for p in section.paragraphs if p.role == BODY and p.rendered.strip()]
        if lines:
            body[section.statement] = lines
        reasons = {p.item: p.rendered for p in section.paragraphs if p.role == ITEM and p.item and not is_its_remark(session, section, p.item, p.rendered)}
        if reasons:
            causes[section.statement] = reasons
    return bands, body, causes


def of_the_reading(session: Any) -> List[Tuple[str, str, str, str]]:
    """[(code, severity, message, account)]: what of the workbook the report does not speak of because of where it stands (2026-12-22). No paragraph
    shows it, and only a person who knows the workbook can tell whether it was right: a table headed "Loan - Bank of Alder" reads as the table of a
    company of that name."""
    from ..sources import explore
    from ..sources.entities import own_names
    from ..workbook.scope import taken_for_others, titles_over_no_table
    from ..workbook.statements import unbalanced_periods
    from ..workbook.titles import is_one_of, name_meant
    source = session.source
    out: List[Tuple[str, str, str, str]] = []
    ours, named = own_names(source), str(getattr(source, "entity_name", "") or "")
    others = [name for name in ours if not is_one_of(name, [named]) and not name_meant(named, [name])]
    if others and named:
        said = (getattr(source, "load_params", None) or {}).get("own") is not None
        out.append(("ENTITY_NAMED_OTHERWISE", "info" if said else "review", f"the report is on {named}, and tables titled for {', '.join(others)} are read as its own" + (
            ", as a person said" if said else ": it is the only name the workbook's tables have. If that is another company, this is not the workbook for the report"), ""))
    doubtful = taken_for_others(str(source.workbook_path), ours, getattr(source, "financials_sheet", None), getattr(source, "financials_from", None))
    if doubtful:
        out.append(("LEFT_OUT_HOLDS_ITS_FIGURES", "review", f"tables titled for {', '.join(doubtful[:6])} were left out as another company's, and their totals are figures of this report's "
                    "own Financials. If they are this company's all the same (a bank, a phase, a way of cutting the figures), read the workbook again and say so", ""))
    astray = [(sheet, row, col, name) for sheet, row, col, name in titles_over_no_table(str(source.workbook_path), ours) if not name_meant(named, [name])]
    if astray:
        said_at = ", ".join(f"{sheet}!{explore.a1(row, col)} ({name})" for sheet, row, col, name in astray[:6]) + (f" and {len(astray) - 6} more" if len(astray) > 6 else "")
        out.append(("TITLE_OVER_NO_TABLE", "review", f"{said_at} read{'s' if len(astray) == 1 else ''} as the title of another company's table and stand{'s' if len(astray) == 1 else ''} over none that Python "
                    "can see, and the tables further down that sheet that have no title are read as this report's. If one of them is that company's, put its title right above it and read the workbook again", ""))
    statements, other_file = str(getattr(source, "financials_sheet", "") or ""), getattr(source, "financials_from", None)
    frames = explore.frames(source)
    sheets = [(sheet, frames.get(sheet), sheet == statements and not other_file) for sheet in explore.visible(source)]
    left = []
    for sheet, frame, is_the_financials in sheets + ([(statements, explore.statements(source), True)] if other_file else []):
        theirs, hides = explore.left_out_of(frame)
        if is_the_financials and hides:
            read = [f for f in (source.bs_is_results or {}).values() if hasattr(f, "attrs")]
            periods = sorted({p for f in read for p in f.attrs.get("periods_hidden") or []})
            out.append(("STATEMENTS_HIDE_CELLS", "info", f"'{sheet}' hides {hides}" + (f": the figures of {', '.join(periods)} are in columns it hides, and are not in the report" if periods else "")
                        + ". The lines of a statement are read whole, so a hidden one is in the deck's tables and in the totals the accounts are held to, and the text does not speak of it", ""))
        elif hides:
            theirs = "; ".join(part for part in (theirs, f"{hides} hidden on the sheet") if part)
        if theirs:
            left.append(f"{sheet}: {theirs}")
    off = [] if (source.bs_is_results or {}).get("statement_source") == "synthesized" else unbalanced_periods((source.bs_is_results or {}).get("balance_sheet"))
    if off:
        out.append(("DOES_NOT_BALANCE", "review", f"the balance sheet of '{statements}' does not balance at " + ", ".join(
            f"{p} (total assets {a / 1000:,.0f} thousand, liabilities and equity {b / 1000:,.0f} thousand)" for p, a, b in off[:4]) + (f" and {len(off) - 4} more" if len(off) > 4 else "")
            + ", and that is what the deck prints. A period that is no part of the report is left out when its column is hidden on that sheet and the workbook is read again", ""))
    mixed = [(name, f.attrs["periods_of_another_stage"]) for name, f in (source.bs_is_results or {}).items() if hasattr(f, "attrs") and f.attrs.get("periods_of_another_stage")]
    if mixed:
        out.append(("PERIOD_OF_ANOTHER_STAGE", "review", "; ".join(
            f"in the {name.replace('_', ' ')} of '{statements}' " + ", ".join(f"the column of {period} is headed {stage}" for period, stage in stages.items()) for name, stages in mixed)
            + ", among columns headed Indicative adjusted. It is read with them, the title of the deck's table names it, and a movement to or from it can hold the adjustments between the two "
              "stages. If the heading is a slip, put it right on the sheet and read the workbook again", ""))
    if left:
        out.append(("LEFT_OUT_OF_THE_READING", "info", "nothing in the report comes from these cells: " + ". ".join(left[:12]) + (f". And {len(left) - 12} more sheets" if len(left) > 12 else ""), ""))
    for key, contract in (source.contracts or {}).items():
        if key in session.report.sections:
            out += [(str(issue["code"]), "info", str(issue["message"]), key) for issue in contract.issues or [] if issue.get("code") in ("HIDDEN_ROWS", "HIDDEN_COLUMNS")]
            out += [(str(issue["code"]), str(issue["severity"]), str(issue["message"]), key) for issue in contract.issues or [] if issue.get("code") == "TAB_ENDS_EARLIER"]
    return out


def decide(session: Any, check: Dict[str, Any], *, demo_template: bool = False, extra: Optional[List[Dict[str, Any]]] = None) -> DeliveryDecision:
    """The delivery decision of the report as it stands: ready, review_required or blocked, with every reason. Made by Python from the check
    of the report, the reading of the workbook and how the run ended; nothing the agent says sets it."""
    source = session.source
    decision = DeliveryDecision(inputs={"selection": getattr(source, "selection", None) is not None, "report": True,
                                        "bs_is_results": getattr(source, "bs_is_results", None) is not None, "identity": True})
    _selection_findings(decision, getattr(source, "selection", None), getattr(source, "bs_is_results", None))
    _statement_findings(decision, getattr(source, "bs_is_results", None), getattr(source, "selection", None))
    written = [s for s in session.report.sections.values() if s.paragraphs]
    if not written:
        decision.add("NO_COMMENTARY", "blocked", "nothing has been written: the deck would hold the tables and no commentary")
    for f in check.get("findings") or []:
        decision.add(str(f["code"]), str(f["severity"]), str(f["message"]), str(f.get("section") or ""))
    if session.workbook_changed:
        decision.add("WORKBOOK_CHANGED", "review", session.workbook_changed)
    for note in getattr(session, "bridge_notes", None) or []:
        decision.add(note["code"], note["severity"], note["message"], note.get("kind") or "")
    for finding in of_the_reading(session):
        decision.add(*finding)
    outcome = session.outcome or {}
    if outcome and outcome.get("status") not in (None, "", "submitted"):
        decision.add("RUN_INCOMPLETE", "review", f"the agent did not submit the report: {outcome.get('status')} ({outcome.get('why') or 'no reason recorded'}); "
                                                 "what is in the deck is what it had written by then")
    if not session.runs and written and all(p.by == "person" for s in written for p in s.paragraphs):
        decision.add("WRITTEN_BY_HAND", "info", "every paragraph was typed by a person")
    if any(r.get("scripted") for r in session.runs):
        decision.add("OFFLINE_DEMO_MODEL", "review", "this report was written by the offline scripted analyst, not by a model: "
                                                     "it shows that the product runs, and it is not a report")
    if demo_template:
        decision.add("STAND_IN_TEMPLATE", "review", "the deck is drawn on the plain stand-in template, because fdd_utils/template.pptx (the company template) is not in "
                                                    "the product folder: the layout is not the company's")
    for f in extra or []:
        decision.add(str(f["code"]), str(f["severity"]), str(f["message"]), str(f.get("section") or ""))
    return decision


def _resolved(source: Any) -> Any:
    from ..workbook import resolved_mapping_keys
    try:
        return resolved_mapping_keys(getattr(source, "resolution", None))
    except Exception:                                                        # noqa: BLE001
        return None


def _table_rows(item: Dict[str, Any]) -> int:
    """Rows of the breakdown table the renderer could draw under an account's commentary; 0 when the reading gave it none."""
    from ..pptx.helpers import _presentation_table_for_account
    try:
        table = _presentation_table_for_account(item)
    except Exception:                                                        # noqa: BLE001
        table = None
    return len(table.get("rows") or []) if table else 0


def deck_names(session: Any) -> Dict[str, Dict[str, Any]]:
    """{account: {"heading", "group", "table_rows"}}: the name the deck prints before an account's commentary, the heading it is grouped under
    and whether the renderer has a breakdown table for it, asked of the renderer itself (its payload builder), so that what the agent is told
    is what the page will say. Worked out once per reading."""
    source = session.source
    stamp = (str(getattr(source, "source_version", "")), session.evidence.chinese)
    cached = getattr(session, "_deck_names", None)
    if cached and cached[0] == stamp:
        return cached[1]
    from ..pptx import build_pptx_structured_payloads, translate_category_to_chinese
    names: Dict[str, Dict[str, str]] = {}
    try:
        accounts = {key: {"final": "-"} for key, section in session.report.sections.items() if section.kind == ACCOUNT}
        payloads = build_pptx_structured_payloads(accounts, source.mappings, bs_is_results=source.bs_is_results, dfs=source.dfs, resolved_keys=_resolved(source),
                                                  keep_without_balance=True)
        for items in payloads.values():
            for item in items:
                heading = item.get("display_name_zh") if session.evidence.chinese else item.get("display_name")
                group = str(item.get("category") or "")
                names[str(item.get("account_name"))] = {"heading": str(heading or item.get("display_name") or item.get("account_name") or ""),
                                                         "group": str(translate_category_to_chinese(group) or group) if session.evidence.chinese else group,
                                                         "table_rows": _table_rows(item)}
    except Exception:                                                        # noqa: BLE001 -- a name that cannot be worked out is simply not told
        names = {}
    session._deck_names = (stamp, names)
    return names


def _payloads(session: Any) -> Dict[str, List[Dict[str, Any]]]:
    from ..pptx import build_pptx_structured_payloads
    source = session.source
    # keep_without_balance: an account the agent wrote is printed. The renderer's own test of "no period carries a balance" would leave some out
    # after the fact (payloads.py says on what evidence it misread one); saying no to an account is the agent's, with leave_section.
    payloads = build_pptx_structured_payloads(legacy_results(session), source.mappings, bs_is_results=source.bs_is_results, dfs=source.dfs, resolved_keys=_resolved(source),
                                              keep_without_balance=True)
    for items in payloads.values():
        for item in items:
            section = session.report.sections.get(item.get("account_name"))
            if section is not None and section.table in ("show", "hide"):
                item["_agent_table"] = section.table
    return payloads


def _render(session: Any, output_path: str, template: str, decision: DeliveryDecision) -> Dict[str, Any]:
    """The deck at `output_path`. Returns what was drawn: the payload items (with the renderer's table decisions on them) and the bridge pages."""
    from ..pptx import export_pptx_from_structured_data_combined
    from ..workbook.titles import without_file_words
    source = session.source
    payloads = _payloads(session)
    language = "chinese" if session.evidence.chinese else "english"
    project = session.report.project or without_file_words(str(getattr(source, "entity_name", "") or ""), source.workbook_path) or None
    export_pptx_from_structured_data_combined(
        template, payloads.get("BS") or [], payloads.get("IS") or [], output_path, project_name=project, language=language,
        temp_path=source.workbook_path, selected_sheet=None if source.financials_from else source.financials_sheet,
        # The renderer's flag of this name is the report's language, not the workbook's: it chooses the heading before each account's commentary,
        # the group lines, the page titles, the continuation mark and the font metrics the text is measured with. Given the language the workbook
        # was detected as (until acceptance D), a Chinese report of an English-labelled databook kept English headings and measured Chinese text
        # with Latin widths, and an English report of a Chinese databook was headed and titled in Chinese.
        is_chinese_databook=session.evidence.chinese, bs_is_results=source.bs_is_results,
        skip_summary_ai=True, pre_generated_summaries=summaries(session) or {"BS": "", "IS": ""}, mappings=source.mappings,
        financials_from=source.financials_from, delivery=decision)
    pages: List[Dict[str, Any]] = []
    bridges = dict(getattr(source, "bridges", None) or {}) if session.include_bridges else {}
    if bridges:
        try:
            from ..pptx.bridge_slides import append_bridge_slides
            bands, body, causes = bridge_inputs(session)
            pages = append_bridge_slides(output_path, template, bridges, language=language, project_name=project, commentary=body, causes=causes, bands=bands,
                                         yi_from=1e8 if session.evidence.chinese else 0)       # 亿元 from a hundred million, as every handle prints it
        except Exception as exc:                                             # noqa: BLE001 -- the pages are an addition: their failure is a finding, not a failed export
            decision.add("BRIDGE_PAGES_FAILED", "review", f"the NAV and QoE pages could not be added to the deck: {type(exc).__name__}: {str(exc)[:200]}")
    lost = _show_marks(output_path, session)
    # the tables the packer refused for want of room: {account: why}. Taken out of the decision: they are the layout's, said by _measure
    refused = dict(decision.extras.pop("tables_refused", None) or {})
    return {"payloads": payloads, "bridge_pages": pages, "marks_not_shown": lost, "tables_refused": refused}


_END_MARKS = "。．.；;，, \n"
_RANK = {K.BLUE: 0, K.ORANGE: 1, K.RED: 2}


def _colour_span(paragraph: Any, start: int, end: int, rgb: Tuple[int, int, int]) -> None:
    """Characters [start, end) of the paragraph in `rgb`: a run that lies partly inside is cut in two (a copy of itself, so its font stays)."""
    from copy import deepcopy
    from pptx.dml.color import RGBColor
    from pptx.text.text import _Run
    at = 0
    for run in list(paragraph.runs):
        text = run.text
        lo, hi = at, at + len(text)
        at = hi
        a, b = max(start, lo) - lo, min(end, hi) - lo
        if a >= b:
            continue
        pieces = [(text[:a], False), (text[a:b], True), (text[b:], False)]
        element = run._r
        first = True
        for piece, inside in pieces:
            if not piece:
                continue
            if first:
                target, first = run, False
            else:
                copy = deepcopy(run._r)
                element.addnext(copy)
                element, target = copy, _Run(copy, paragraph)
            target.text = piece
            if inside:
                target.font.color.rgb = RGBColor(*rgb)


def _show_marks(deck_path: str, session: Any) -> List[Dict[str, Any]]:
    """Every mark of the report that nobody accepted, visible in the deck: red for a paragraph that no longer holds, orange for one a person
    should read, blue for a cause that is the agent's inference. Returns the marks that could not be shown.

    2026-12-21. The renderer colours the clauses of an account's commentary and nothing else: a summary band, the band of a QoE or NAV page
    and the reason of a bridge item came out black whatever their marks were, so an inferred reason on the NAV page read as the databook's
    own, and a band that no longer held looked like one that did. This pass runs over the finished deck. For an account it only confirms
    that the renderer coloured the clause (its text may be split over two slots, which the renderer handles) and colours it when it did not;
    for the other sections it finds the sentence where it was printed and colours it there. A marked sentence that is on no slide as it was
    written is returned, and becomes a finding: a mark is never lost without a word."""
    from pptx import Presentation
    from ..pptx.helpers import _category_to_rgb
    wanted: List[Tuple[str, str, Dict[str, Any]]] = []
    for key, section in session.report.sections.items():
        for p in section.paragraphs:
            if p.role == ITEM and is_its_remark(session, section, p.item, p.rendered):
                continue                                                     # not printed, so there is nothing to colour
            for m in p.marks:
                if m.get("colour") in _RANK and not m.get("accepted") and str(m.get("clause") or "").strip():
                    wanted.append((key, section.kind, m))
    if not wanted:
        return []
    wanted.sort(key=lambda item: _RANK[item[2]["colour"]])                     # the gravest colour is put on last, so it is the one that shows
    deck = Presentation(deck_path)
    frames = [shape.text_frame for slide in deck.slides for shape in slide.shapes if getattr(shape, "has_text_frame", False)]
    lost: List[Dict[str, Any]] = []
    changed = False
    for key, kind, mark in wanted:
        rgb = _category_to_rgb(mark["colour"])
        hexed = "%02X%02X%02X" % rgb
        needle = str(mark["clause"]).strip().rstrip(_END_MARKS)
        if not needle:
            continue
        shown = False
        if kind == ACCOUNT:
            for frame in frames:
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        piece = run.text.strip().rstrip(_END_MARKS)
                        # Read from the XML: `run.font.color` writes an empty fill into a run that inherits its colour, and PowerPoint draws that
                        # black (2026-12-28, the titles of a deck one of whose summaries had a mark).
                        same = hexed in run._r.xpath("a:rPr/a:solidFill/a:srgbClr/@val")
                        if same and len(piece) >= 8 and (piece in needle or needle in piece):
                            shown = True
        if not shown:
            for frame in frames:
                for paragraph in frame.paragraphs:
                    text = "".join(run.text for run in paragraph.runs)
                    at = text.find(needle)
                    if at >= 0:
                        _colour_span(paragraph, at, at + len(needle), rgb)
                        shown = changed = True
        if not shown:
            lost.append({"section": key, "code": mark["code"], "clause": needle})
    if changed:
        deck.save(deck_path)
    return lost


def _measure(session: Any, deck_path: str, drawn: Dict[str, Any]) -> Dict[str, Any]:
    """The layout of a rendered deck as the inspector measures it: every commentary slot with how full it is, where each account landed, which
    tables were drawn, and the problems. Measured with the renderer's own font metrics; real PowerPoint is the ground truth for line breaks."""
    from ..financial_common import load_yaml_file
    from ..inspect_pptx import inspect_pptx
    try:
        config = load_yaml_file(str(paths.config_path())) or {}
    except Exception:                                                        # noqa: BLE001
        config = {}
    result = inspect_pptx(deck_path, config, quiet=True)
    tables = {}
    refused = {}                                                             # {account: why the packer could not place a table the deck-wide decision kept}
    for items in (drawn.get("payloads") or {}).values():
        for item in items:
            if "_subtable_ok" in item:
                # 2026-12-22 (acceptance D): the deck-wide decision is not the last word. The packer refuses a table whose account, with the
                # commentary it has, fits no slot (it then prints the commentary whole and no table), and this said "drawn" all the same.
                why = str((drawn.get("tables_refused") or {}).get(str(item.get("account_name") or "")) or "") if item["_subtable_ok"] else ""
                tables[item.get("account_name")] = "drawn" if item["_subtable_ok"] and not why else "not drawn"
                if why:
                    refused[item.get("account_name")] = why
    firsts = {key: (section.paragraphs[0].rendered[:28] if section.paragraphs else "") for key, section in session.report.sections.items() if section.kind == ACCOUNT}
    headings = {names["heading"]: key for key, names in deck_names(session).items() if names.get("heading") and key in firsts}
    groups = {str(names.get("group") or "").strip() for names in deck_names(session).values()} - {""}       # the category lines the deck prints between accounts
    try:
        from ..pptx import translate_category_to_chinese
        groups |= {str(translate_category_to_chinese(name) or "").strip() for name in list(groups)} - {""}
    except Exception:                                                        # noqa: BLE001 -- a category line counted with its neighbour is a few characters, not a failure
        pass
    pages: List[Dict[str, Any]] = []
    problems: List[Dict[str, Any]] = []
    landed: Dict[str, int] = {}
    for slide in result.get("slide_reports") or []:
        slots = []
        for shape in slide.get("shapes") or []:
            fill = float(shape.get("fill_ratio") or 0.0)
            text = str(shape.get("text") or "")
            inside = _accounts_in(text, headings, firsts, groups)
            here = [key for key, _chars, continued in inside if not continued]
            for key in here:
                landed.setdefault(key, int(slide["slide"]))
            slot = {"slot": shape.get("slot") or shape.get("name"), "fill": f"{fill * 100:.0f}%", "chars": int(shape.get("n_chars") or 0),
                    "lines_used": round(float(shape.get("content_units") or 0.0), 1), "lines_room": round(float(shape.get("capacity_lines") or 0.0), 1),
                    "accounts_starting_here": here}
            going_on = [key for key, _chars, continued in inside if continued]
            if going_on:
                slot["accounts_continuing_here"] = going_on
            # 2026-12-22 (acceptance D): a box the renderer set to shrink is said. The renderer shrinks the text of a slot it filled past its
            # tail tolerance by its own count of lines; the inspector flags an overflow by its own count; the two differ by a fraction of a
            # line. Between them a box was written to shrink (PowerPoint then prints the whole column smaller) and this said nothing: at 1.8
            # lines over by the inspector's count the box asked for 93% of the font, with no layout problem here or in the delivery list.
            # The inspector reads the scale off the deck (autofit_scale); only its overflow flag was passed on.
            scale = float(shape.get("autofit_scale") or 1.0)
            shrinks = scale < 0.999
            if shrinks:
                slot["font"] = f"set to shrink to fit ({scale * 100:.0f}% asked of PowerPoint)"
            slots.append(slot)
            if shape.get("overflow") or shrinks:
                # Every account with text in the slot is named with what it takes there (2026-12-21): the problem used to carry the last one
                # only, and five accounts shared the slot that overflowed, so whoever read it shortened the wrong one or only one.
                over = float(shape.get("content_units") or 0.0) - float(shape.get("capacity_lines") or 0.0)
                keys = list(dict.fromkeys(key for key, _chars, _continued in inside))
                held = "; ".join(f"{key} {chars} characters" + (" (continued from an earlier slot)" if continued else "") for key, chars, continued in inside)
                # 2026-12-21: "hide a table" was advised whatever the slot held. On a report none of whose accounts has a breakdown table the
                # advice sent the writer to change a setting that changes nothing; the tables drawn in this slot are named, or none is spoken of.
                with_table = [key for key in keys if tables.get(key) == "drawn"]
                advice = (f". Shorten what lands there, hide a breakdown table drawn in this slot ({', '.join(with_table)}), or leave less in the statement"
                          if with_table else ". No breakdown table is drawn in this slot, so only the text can give: shorten what lands there, or leave less in the statement")
                used = float(shape.get("content_units") or 0.0)
                size = (f"the text is about {over:.0f} line(s) over the slot ({fill * 100:.0f}% full)" if over >= 0.5
                        else f"the slot is {fill * 100:.0f}% full by this count and over its room by the renderer's")
                shrink = (f". Left like this the box is set to shrink its text to fit: the renderer asks PowerPoint for {scale * 100:.0f}% of the font size, "
                          "and PowerPoint prints the size it chooses, which can be smaller" if shrinks else "")
                problem = {"code": "LAYOUT_OVERFLOW", "severity": "review", "section": keys[0] if len(keys) == 1 else "", "sections": keys,
                           "over_lines": round(over, 1), "characters_per_line": round(int(shape.get("n_chars") or 0) / used) if used else 0,
                           "in_slot": [{"section": key, "characters": chars, "continued": continued} for key, chars, continued in inside],
                           "message": f"slide {slide['slide']}, slot {shape.get('slot') or shape.get('name')}: " + size + shrink
                                      + (f". In this slot: {held}" if held else "") + advice}
                if shrinks:
                    problem["font_scale_asked"] = round(scale, 2)
                problems.append(problem)
        pages.append({"slide": slide["slide"], "has_table": bool(slide.get("table")), "slots": slots})
    for detail in result.get("warning_details") or []:
        if "overlap" in str(detail).lower():
            problems.append({"code": "LAYOUT_OVERLAP", "severity": "review", "section": "", "message": str(detail)})
    missing = [key for key, head in firsts.items() if head and key not in landed]
    for key in missing:
        problems.append({"code": "LAYOUT_TEXT_NOT_FOUND", "severity": "review", "section": key,
                         "message": f"the commentary of {key} was not found on any slide: the statement's pages may be full before it"})
    # 2026-12-22 (acceptance D). The slides are read back against the text Python checked. Until then only an account wholly absent was noticed:
    # the renderer keeps a capped text above and below a breakdown table it draws (an English commentary of 1,565 characters came out as 945,
    # the rest on no slide and in no finding), and takes a "set out below" out of an account whose table it does not draw. The renderer is left
    # as it is; what it left out is said, to the agent in the preview and to the person in the delivery.
    for key, why in refused.items():
        asked = getattr(session.report.sections.get(key), "table", "") == "show"
        tables[key] = "not drawn: with the commentary it has, the account and its table fit no slot. Shorten the commentary to have the table"
        if asked:
            problems.append({"code": "LAYOUT_TABLE_NOT_DRAWN", "severity": "review", "section": key,
                             "message": f"the breakdown table of {key} was asked for (table: show) and is on no slide: {why.split(' -- ')[0]}. Its commentary is "
                                        "printed whole and the table is left out. Shorten the commentary and preview again, or stop asking for the table"})
    held = _held_on_slides(result, headings, groups)
    for key, section in session.report.sections.items():
        if section.kind != ACCOUNT or key in missing or key not in held:
            continue
        checked = section.text()
        gone, first = _left_out(checked, held[key])
        if not gone:
            continue
        beside = (" Its breakdown table is drawn, and beside a table the renderer prints a short text above it and a capped one below: shorten the "
                  "commentary, or hide the table (write_section, table: hide)" if tables.get(key) == "drawn"
                  else " Reword or shorten the commentary and preview again")
        problems.append({"code": "LAYOUT_TEXT_NOT_AS_CHECKED", "severity": "review", "section": key, "characters_left_out": gone,
                         "message": f"{gone} of the {len(_counted(checked))} letters, digits and signs of figures Python checked for {key} are not on the slides as "
                                    f"they were checked, from \"{first[:110]}\"." + beside})
    for mark in drawn.get("marks_not_shown") or []:
        problems.append({"code": "MARK_NOT_SHOWN", "severity": "review", "section": mark["section"],
                         "message": f"a sentence marked {mark['code']} is on no slide as it was written, so the deck does not colour it: \"{mark['clause'][:120]}\". "
                                    "The mark is in this list and in the lineage"})
    bridge_pages = []
    from .evidence import BRIDGE_ACCOUNTS
    for page in drawn.get("bridge_pages") or []:
        entry = {"page": page.get("kind"), "slides": page.get("slides"), "rows": page.get("rows"), "pages": page.get("pages", 1)}
        home = BRIDGE_ACCOUNTS.get(str(page.get("kind") or "").casefold(), "")          # the page's own section, so the finding is shown with it
        if page.get("left_out"):
            entry["left_out"] = list(page["left_out"])[:8]
            problems.append({"code": "BRIDGE_COMMENTARY_TRIMMED", "severity": "review", "section": home,
                             "message": f"the {page.get('kind')} commentary did not fit its pages; left out: " + "; ".join(str(x) for x in page["left_out"][:6])})
        if page.get("reasons_missing"):
            # 2026-12-21. The page prints "(to be added: why it was adjusted...)" for an item nobody gave a reason for, and that was all: the
            # layout told the agent, the delivery told nobody, and a deck with the marker on it could come out ready. It is a finding now,
            # on the page's own section, so the agent sees it in the preview and the check (it can write the reason, or leave it and say so)
            # and a person sees it in the delivery.
            entry["items_without_reason"] = list(page["reasons_missing"])[:12]
            names = [str(x) for x in page["reasons_missing"]]
            problems.append({"code": "BRIDGE_ITEM_WITHOUT_REASON", "severity": "review", "section": home,
                             "message": f"the {page.get('kind')} page prints 'to be added' for {len(names)} item(s) with no reason from the databook or from the report: "
                                        + "; ".join(names[:8]) + (" ..." if len(names) > 8 else "")
                                        + ". Write the item's reason (role item) where the evidence supports one"})
        bridge_pages.append(entry)
    return {"slides": int(result.get("total_slides") or 0), "content_slides": int(result.get("content_slides") or 0), "pages": pages, "tables": tables,
            "bridge_pages": bridge_pages, "problems": problems, "account_on_slide": landed,
            "measured_with": f"{result.get('measurement_source_eng')} / {result.get('measurement_source_chi')} font metrics (not real PowerPoint)"}


def _accounts_in(text: str, headings: Dict[str, str], firsts: Dict[str, str], groups: Any = ()) -> List[Tuple[str, int, bool]]:
    """(account, characters, continued) for each account with commentary in a slot's text, in the order of the page. An account is known by the
    heading the deck prints before its paragraph (a continuation carries the deck's own mark); one whose heading is not found is looked for by
    the first words of its first paragraph, as before."""
    from ..pptx.lineage import parse_label
    found: List[Tuple[str, int, bool]] = []
    for line in str(text or "").split("\n"):
        label, body, continued = parse_label(line, headings.keys())
        if label in headings:
            found.append((headings[label], len(body), bool(continued)))
        elif found and line.strip() and line.strip() not in groups:
            # 2026-12-21: a later paragraph of the same account has no heading of its own. Counting the heading's line alone told the writer that
            # an account of two paragraphs and 261 characters held 61, so the overflow's own list pointed away from what filled the slot.
            key, chars, was_continued = found[-1]
            found[-1] = (key, chars + len(line), was_continued)
    named = {key for key, _chars, _continued in found}
    for key, head in firsts.items():
        if head and key not in named and head in text:
            found.append((key, sum(len(line) for line in text.split("\n") if head in line), False))
    return found


_LINE_MARK = re.compile(r"^[-\u2013\u2014\u27a2\u2023\u2022]\s+")            # the renderer's own mark before a line it sets under a table


def _held_on_slides(result: Dict[str, Any], headings: Dict[str, str], groups: Any = ()) -> Dict[str, str]:
    """{account: the commentary the slides hold for it}, in reading order: the body of the line its heading starts (a continuation carries
    the heading again, with the deck's mark) and the lines under it, up to the next heading. The left column is read before the right."""
    from ..pptx.lineage import CONT_MARKS, parse_label
    held: Dict[str, List[str]] = {}
    longest_first = sorted(headings, key=len, reverse=True)
    for slide in result.get("slide_reports") or []:
        for shape in sorted(slide.get("shapes") or [], key=lambda sh: str(sh.get("slot") or "") == "R"):
            current = None                                                   # a slot starts with nobody's text: the QoE and NAV boxes have no heading
            for line in str(shape.get("text") or "").split("\n"):
                text = line.strip()
                label, body, _continued = parse_label(line, headings.keys())
                # the text under a table that runs on to the next slot is headed by the account's name and the continuation mark alone
                # ("营业成本（续）", "Operating cost (cont'd)"), with no bullet and nothing after it
                alone = next((name for name in longest_first if text.startswith(name) and text[len(name):].strip() in CONT_MARKS), None)
                if label in headings:
                    current = headings[label]
                    held.setdefault(current, []).append(body)
                elif alone:
                    current = headings[alone]
                    held.setdefault(current, [])
                elif current and text and text not in groups:
                    held[current].append(_LINE_MARK.sub("", text))
    return {key: "\n".join(lines) for key, lines in held.items()}


# What is part of a figure though it is no digit: the minus and the bracket before it (a currency may stand between), the bracket and the per cent after it, the
# point inside it. A dash after a letter or a digit is a hyphen or a range.
_FIGURE_SIGN = re.compile(r"(?<![0-9A-Za-z])[-\u2212\u2013\uff0d](?=(?:[A-Z]{2,3}|[\u00a5\uffe5$\u20ac\u00a3])?\d)|[(\uff08](?=(?:[A-Z]{2,3}|[\u00a5\uffe5$\u20ac\u00a3])?\d)"
                          r"|(?<=[\d%\uff05])[)\uff09]|(?<=\d)[%\uff05\u2030]|(?<=\d)\.(?=\d)")
_ONE_SIGN = str.maketrans("\u2212\u2013\uff0d\uff08\uff09\uff05", "---()%")


def _counted(text: str) -> List[Tuple[str, int]]:
    """(character, where it stands) for the letters and digits of a text and the signs of its figures."""
    signs = {m.start() for m in _FIGURE_SIGN.finditer(text)}
    return [(ch.translate(_ONE_SIGN), i) for i, ch in enumerate(text) if ch.isalnum() or i in signs]


def _left_out(checked: str, held: str) -> Tuple[int, str]:
    """(how many letters, digits and signs of figures of `checked` are not in `held`, the first run of them as written). White space and other punctuation
    are not counted: the renderer moves the first where it cuts a paragraph and may drop a full stop that would stand alone on a line. Text the slides hold and
    the report does not is not looked for here, but for a sign put to a figure: "1.2%" printed "-1.2%", like "-1.2%" printed "1.2%", is another figure (the
    hand-over of 671045f, F09: only letters and digits were counted)."""
    a = _counted(checked)
    sa, sb = "".join(ch for ch, _i in a), "".join(ch for ch, _i in _counted(held))
    if sa == sb:
        return 0, ""
    head = 0
    while head < min(len(sa), len(sb)) and sa[head] == sb[head]:
        head += 1
    tail = 0
    while tail < min(len(sa), len(sb)) - head and sa[len(sa) - 1 - tail] == sb[len(sb) - 1 - tail]:
        tail += 1
    mid_a, mid_b = sa[head:len(sa) - tail], sb[head:len(sb) - tail]
    if len(mid_a) <= 6000 and len(mid_b) <= 6000:
        changes = [op for op in difflib.SequenceMatcher(None, mid_a, mid_b, autojunk=False).get_opcodes() if op[0] != "equal"]
        spans = [(head + i1, head + i2) for _tag, i1, i2, _j1, _j2 in changes if i2 > i1]
        put_in = [(head + i1, mid_b[j1:j2]) for tag, i1, _i2, j1, j2 in changes if tag == "insert" and not any(ch.isalnum() for ch in mid_b[j1:j2])]
    else:                                                                    # too long to line up: everything between the common ends
        spans, put_in = [(head, len(sa) - tail)], []
    if not spans and not put_in:
        return 0, ""
    first = min(spans + [(min(i, len(a) - 1), min(i, len(a) - 1) + 1) for i, _signs in put_in])
    start, end = a[first[0]][1], a[first[1] - 1][1] + 1
    for _step in range(24):                                                  # the run is quoted from where its word or its amount begins
        before = checked[start - 1] if start else " "
        if not (before.isascii() and (before.isalnum() or before in ".,")):
            break
        start -= 1
    if not any(ch.isalnum() for ch in sa[first[0]:first[1]]) or put_in:      # a sign alone says nothing: the figure it belongs to is quoted
        end += len(re.match(r"[0-9A-Za-z.,%\uff05]*", checked[end:]).group(0))
    return sum(j - i for i, j in spans) + sum(len(signs) for _i, signs in put_in), checked[start:end].strip(" .,")


def preview(session: Any, template_path: Optional[str] = None) -> Dict[str, Any]:
    """A trial deck of the report as it stands, measured. Nothing is kept but the measurement (report.layout)."""
    template, _demo = resolve_template(session, template_path)
    folder = Path(tempfile.mkdtemp(prefix="fdd-agentic-preview-"))
    path = str(folder / "preview.pptx")
    try:
        if not any(section.paragraphs for section in session.report.sections.values()):
            return {"slides": 0, "pages": [], "problems": [], "note": "nothing is written yet: there is no page to measure"}
        drawn = _render(session, path, template, DeliveryDecision())
        layout = _measure(session, path, drawn)
    finally:
        for name in list(os.listdir(folder)):
            try:
                os.remove(folder / name)
            except OSError:
                pass
        try:
            os.rmdir(folder)
        except OSError:
            pass
    layout["revision"] = session.report.revision
    session.report.layout = layout
    return layout


def lineage(session: Any) -> Dict[str, Any]:
    """Which paragraph rests on which evidence: every cite of every paragraph, with where the workbook holds it."""
    out: Dict[str, Any] = {"source_version": str(session.source.source_version), "sections": {}}
    for key, section in session.report.sections.items():
        if not section.paragraphs and not section.skipped and not section.open_items:
            continue
        out["sections"][key] = {
            "kind": section.kind, "table": section.table, "left_without_commentary": section.skipped, "open_items": list(section.open_items),
            "remarks": list(section.remarks),
            "paragraphs": [{"id": p.id, "role": p.role, **({"item": p.item} if p.item else {}), "text": p.rendered, "by": p.by,
                            **({"reason": p.reason} if p.reason else {}), "cites": p.cites,
                            "marks": [{k: m[k] for k in ("code", "severity", "message")} for m in p.marks]} for p in section.paragraphs]}
    return out


def export(session: Any, output_path: Optional[str] = None, *, template_path: Optional[str] = None) -> Dict[str, Any]:
    """The deck of the report as it stands, labelled with its delivery status. Calls no model: it checks, renders, measures and writes."""
    template, demo = resolve_template(session, template_path)
    K.check_report(session)                              # every paragraph against the workbook as it reads now: the marks the deck colours
    if output_path is None:
        stem = Path(str(session.source.workbook_path)).stem
        output_path = str(paths.output_dir() / f"{stem}-{session.id}.pptx")
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    staging = str(Path(output_path).with_suffix(".staging.pptx"))
    drawing = DeliveryDecision()                         # what drawing itself has to report (a bridge page that could not be added)
    drawn = _render(session, staging, template, drawing)
    layout = _measure(session, staging, drawn)
    layout["revision"] = session.report.revision
    session.report.layout = layout
    # The decision is made once the deck is measured (2026-12-21): made before, the first export of a report listed "the layout has not been
    # previewed" and put the layout's findings last, and the second export of the same report, which found the layout already measured, did
    # neither. One report gave two different delivery lists. The check now always sees the layout of the deck it is deciding about.
    check = K.check_report(session)
    decision = decide(session, check, demo_template=demo,
                      extra=[{"code": f.code, "severity": f.severity, "message": f.message, "section": f.account} for f in drawing.findings])
    final = labelled_path(output_path, decision)
    # an earlier export of this report to the same place under another status label is not left beside this one: one report, one deck
    for earlier in session.exports:
        was = str(earlier.get("deck") or "")
        if was and was != final and earlier.get("target") == str(output_path):
            for leftover in (was, was + ".delivery.json", was + LINEAGE_SUFFIX):
                try:
                    os.remove(leftover)
                except OSError:
                    pass
    # the status was settled after the deck was first saved (the layout is measured on it): the label inside the file is written again
    from pptx import Presentation
    from ..delivery import apply_to_presentation, sidecar_path
    deck = Presentation(staging)
    apply_to_presentation(deck, decision)
    deck.save(final)
    for leftover in (staging, sidecar_path(staging)):
        try:
            os.remove(leftover)
        except OSError:
            pass
    write_sidecar(final, decision)
    with open(final + LINEAGE_SUFFIX, "w", encoding="utf-8") as handle:
        json.dump(lineage(session), handle, ensure_ascii=False, indent=1, default=str)
    record = {"at": time.strftime("%Y-%m-%dT%H:%M:%S"), "deck": final, "target": str(output_path), "status": decision.status, "revision": session.report.revision,
              "findings": len(decision.findings), "template": "stand-in" if demo else os.path.basename(template)}
    session.exports.append(record)
    session.log("export", **record)
    return {"deck": final, "status": decision.status, "delivery": decision.to_dict(), "layout": layout, "lineage": final + LINEAGE_SUFFIX}


def template_facts(session: Any, template_path: Optional[str] = None) -> Dict[str, Any]:
    """What the template offers: its pages, the commentary slots of each with the lines and characters they hold in the report's language, and
    how the renderer uses them. Read from the template file and measured with the renderer's own rulers."""
    from pptx import Presentation
    from ..pptx import PowerPointGenerator
    template, demo = resolve_template(session, template_path)
    chinese = session.evidence.chinese
    deck = Presentation(template)
    generator = PowerPointGenerator(template, "chinese" if chinese else "english", row_limit=20)
    generator.load_template()
    pages = []
    for index, slide in enumerate(generator.presentation.slides, start=1):
        statement = "BS" if index <= 4 else "IS"
        slots = []
        for shape in slide.shapes:
            name = str(shape.name)
            if not name.startswith("textMainBullets"):
                continue
            slot = "single" if name == "textMainBullets" else "left" if name.endswith("_L") else "right"
            try:
                lines = int(generator._calculate_max_lines_for_textbox(shape, is_chinese=chinese, slot_name=slot, statement_type=statement))
                per_line = int(generator._estimate_chars_per_line(slot, chinese, shape=shape, statement_type=statement))
            except Exception:                                                # noqa: BLE001
                lines, per_line = 0, 0
            slots.append({"slot": slot, "width_in": round(shape.width / 914400, 2), "height_in": round(shape.height / 914400, 2), "lines": lines,
                          "characters_per_line": per_line, "characters": lines * per_line})
        names = {str(s.name) for s in slide.shapes}
        pages.append({"template_slide": index, "statement": statement, "role": "first page: the statement's table, the summary band and one commentary slot"
                      if "coSummaryShape" in names else "continuation page: two commentary slots", "slots": slots})
    return {
        "template": "the plain stand-in (the company template is not in the product folder)" if demo else os.path.basename(template),
        "slide_size_in": [round(deck.slide_width / 914400, 2), round(deck.slide_height / 914400, 2)],
        "how_it_is_used": ("the balance sheet takes template slides 1-4 and the income statement 5-8; accounts flow through the slots in the order of the statement; "
                           "a slide nothing lands on is removed; an account's breakdown table is drawn inside its slot and takes lines from it; the QoE and NAV pages "
                           "are added after, each with its table, a band of up to three sentences and the items under the table"),
        "pages": pages,
        "language": "Chinese" if chinese else "English",
        "note": "characters are an estimate from the renderer's font metrics: preview_report measures the real deck",
    }
