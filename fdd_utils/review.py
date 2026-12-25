"""What a run did, read back from its session. Free: no model is called, and the session is opened for reading only, so the report stays as
it was (its log notes the opening, as it does for any opening).

    python -m fdd_utils review SESSION [--price IN OUT] [--json]

An instrument for the person who has to judge a run on a real model: which model the provider says answered and in which protocol, what the
requests cost, which tools were called and what was refused, what the agent made citable itself, what each section cites and leaves open,
what the trial decks measured and what was changed after each, and the check of the report as it stands. It reports. It decides nothing,
and nothing in the product reads it: a count of lookups here is a description of a run, never a target for one.

When the workbook is the product's own synthetic databook, whose answers are known because it was made up (demo/databook.py), the situations
of the first paid trial are read off the report as well: an answer that is only in a table beside the schedule, a movement the workbook does
not explain, and a first draft that does not fit the page. The databook is recognised by its totals, so a renamed copy is still recognised
and a real workbook never is.
"""
from __future__ import annotations

import json
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .runtime.provider import in_short

LOOKUPS = ("read_cells", "search_workbook", "get_account_evidence", "pin_evidence", "propose_mapping", "compute")
WRITES = ("write_section", "edit_paragraph", "leave_section")


def _events(session: Any) -> List[Dict[str, Any]]:
    path = Path(session.folder) / "events.jsonl"
    rows: List[Dict[str, Any]] = []
    if path.exists():
        for line in path.read_text(encoding="utf-8").splitlines():
            try:
                rows.append(json.loads(line))
            except ValueError:
                continue
    return rows


def _answers(session: Any, events: List[Dict[str, Any]], tool: str) -> List[Dict[str, Any]]:
    """What `tool` answered, call by call. The log keeps an answer after the conversation has dropped it from the model's view; an answer too
    long for the log is taken from the conversation while it is still there."""
    in_view = {e.get("n"): e.get("result") or {} for e in session.conversation if e.get("role") == "tool" and not e.get("compacted")}
    out = []
    for event in events:
        if event.get("event") != "tool" or event.get("tool") != tool:
            continue
        result = event.get("result") or {}
        if "cut" in result and event.get("n") in in_view:
            result = in_view[event.get("n")]
        out.append({"n": event.get("n"), "turn": event.get("turn"), **result})
    return out


def _held_back(events: List[Dict[str, Any]]) -> List[float]:
    """The seconds of each wait for room in the minute: what was said when it began, or what it came to when the room was free before that."""
    out: List[float] = []
    for e in events:
        if e.get("event") == "provider_wait" and e.get("kind") == "paced":
            out.append(float(e.get("seconds") or 0))
        elif e.get("event") == "wait_over" and out:
            out[-1] = float(e.get("seconds") or 0)
    return out


def _pace(turns: List[Dict[str, Any]]) -> Dict[str, Any]:
    """How much was asked of the provider in a minute: what a rate limit counts. The log has the second each reply came and how long it took. A refused
    request is not in here (it has no reply); the last minute is the one before the last request that was answered."""
    sent: List[Tuple[float, int, int]] = []
    for event in turns:
        usage = event.get("usage") or {}
        prompt = int(usage.get("prompt_tokens") or usage.get("estimated_prompt_tokens") or 0)
        try:
            came = datetime.fromisoformat(str(event.get("t"))).timestamp()
        except ValueError:
            continue
        sent.append((came - float(usage.get("duration") or 0), prompt + int(usage.get("completion_tokens") or 0), prompt))
    minutes = [[tokens for at, tokens, _ in sent if end - 60 < at <= end] for end, _, _ in sent]
    if not minutes:
        return {}
    return {"most_requests_in_a_minute": max(map(len, minutes)), "most_tokens_in_a_minute": max(map(sum, minutes)),
            "last_minute": {"requests": len(minutes[-1]), "tokens": sum(minutes[-1])}, "last_requests": [prompt for _, _, prompt in sent[-6:]]}


def facts(session: Any, price: Optional[Tuple[float, float]] = None) -> Dict[str, Any]:
    """`price`: what a million prompt tokens and a million completion tokens cost, in whatever currency the provider bills."""
    from .report import checks as K
    events = _events(session)
    turns = [e for e in events if e.get("event") == "model"]
    usage = [e.get("usage") or {} for e in turns]
    prompt = [int(u.get("prompt_tokens") or u.get("estimated_prompt_tokens") or 0) for u in usage]
    provider: Dict[str, Any] = {
        "requests": len(turns),
        "models_reported": sorted({str(u.get("model_reported")) for u in usage if u.get("model_reported")}),
        "token_counts_from": sorted({str(u.get("token_usage_source")) for u in usage if u.get("token_usage_source")}),
        "prompt_tokens": sum(prompt), "completion_tokens": sum(int(u.get("completion_tokens") or 0) for u in usage),
        "cached_prompt_tokens": sum(int(u.get("cached_prompt_tokens") or 0) for u in usage),
        "reasoning_tokens": sum(int(u.get("reasoning_tokens") or 0) for u in usage),
        "largest_request": max(prompt) if prompt else 0, "average_request": round(sum(prompt) / len(prompt)) if prompt else 0,
        "seconds_waiting": round(sum(float(u.get("duration") or 0) for u in usage), 1),
        "protocols": dict(Counter(str(e.get("protocol")) for e in turns)),
        "unreadable_replies": sum(1 for e in turns if e.get("format_error")),
        "turns_with_several_calls": sum(1 for e in turns if len(e.get("calls") or []) > 1),
        "turns_with_no_call": sum(1 for e in turns if not e.get("calls")),
        "context_cut_back": sum(1 for e in events if e.get("event") == "context_compacted"),
        "attempts_dropped": sum(1 for e in events if e.get("event") == "attempts_dropped"),
        "pace": _pace(turns),
        "held_back": _held_back(events),
    }
    if price:
        provider["cost"] = round(provider["prompt_tokens"] / 1e6 * float(price[0]) + provider["completion_tokens"] / 1e6 * float(price[1]), 2)
        provider["price_per_million"] = [float(price[0]), float(price[1])]
    trace = list(session.trace)
    tools = Counter(row["tool"] for row in trace)
    refused = Counter(f"{row['tool']}: {row.get('code')}" for row in trace if not row.get("ok"))
    # which rule a paragraph was refused for: NOT_WRITTEN says that it was, and the rule is what there is to look at
    rules: Counter = Counter()
    for tool in WRITES:
        for answer in _answers(session, events, tool):
            detail = (answer.get("error") or {}).get("detail") or {}
            reasons = [r for p in detail.get("paragraphs") or [] for r in p.get("refused") or []] + list(detail.get("refused") or [])
            rules.update({str(r).split(":", 1)[0] for r in reasons})
    state = session.evidence.to_dict()
    pins = [{"ref": ref, "where": pin.get("where"), "label": pin.get("label"), "for": pin.get("home") or pin.get("account") or "",
             "what": "text" if pin.get("value") is None else "figure", "value": pin.get("value"),
             "tie": (pin.get("tie") or {}).get("status") if isinstance(pin.get("tie"), dict) else None, "tied_to": (pin.get("tie") or {}).get("to"),
             "valid": bool(pin.get("valid", True))} for ref, pin in state["pins"].items()]
    computed = [{"ref": ref, "kind": item.get("dkind"), "formula": item.get("formula"), "valid": bool(item.get("valid", True))} for ref, item in state["computed"].items()]
    sections: Dict[str, Any] = {}
    for key, section in session.report.sections.items():
        cites = [c for p in section.paragraphs for c in p.cites]
        sections[key] = {
            "kind": section.kind, "paragraphs": len(section.paragraphs), "characters": sum(len(p.rendered) for p in section.paragraphs),
            "typed_by_a_person": sum(1 for p in section.paragraphs if p.by == "person"),
            "cites": len(cites), "cites_pinned_or_computed": sum(1 for c in cites if c.get("kind") in ("pin", "computed")),
            "cites_other_accounts": sorted({str(c["cite"]).rsplit(":", 1)[0] for c in cites if ":" in str(c.get("cite", "")) and str(c["cite"]).rsplit(":", 1)[0] != key}),
            "causes": dict(Counter(str(p.reason.get("status")) for p in section.paragraphs if p.reason)),
            "page_items": _page_items(session, section),
            "open_items": list(section.open_items), "left": section.skipped, "table": section.table,
            "marks": dict(Counter(m["code"] for p in section.paragraphs for m in p.marks if not m.get("accepted") and m.get("severity") != "info")),
        }
    writes = [(row["n"], str((row.get("args") or {}).get("section") or "")) for row in trace if row["tool"] in WRITES and row.get("ok")]
    previews = _answers(session, events, "preview_report")
    layout = []
    for i, preview in enumerate(previews):
        until = previews[i + 1]["n"] if i + 1 < len(previews) else 10 ** 9
        layout.append({"call": preview.get("n"), "slides": preview.get("slides"), "problems": [p.get("code") for p in preview.get("problems") or []],
                       "changed_before_the_next": sorted({name for n, name in writes if (preview.get("n") or 0) < n < until})})
    check = K.check_report(session)
    out = {"id": session.id, "workbook": Path(str(session.source.workbook_path)).name, "runs": [dict(run) for run in session.runs],
           "budget": dict(session.budget), "provider": provider, "tools": dict(tools), "refused": dict(refused), "refused_for": dict(rules),
           "lookups": {name: tools.get(name, 0) for name in LOOKUPS}, "pins": pins, "computed": computed,
           "mappings": [{"sheet": e.get("sheet"), "line": e.get("line"), "ties": e.get("ties")} for e in events if e.get("event") == "mapping_proposed"],
           "sections": sections, "layout": layout,
           "check": {"status": check["status"], "codes": dict(Counter(f"{f['severity']}:{f['code']}" for f in check["findings"]))},
           "decks": [{"deck": Path(str(e.get("deck"))).name, "status": e.get("status"), "template": e.get("template")} for e in session.exports]}
    out["product"] = _product()
    out["stopped"] = _stopped(session, events)
    known = known_answers(session, out)
    if known is not None:
        out["known_answers"] = known
    return out


def _page_items(session: Any, section: Any) -> List[int]:
    """[how many items a QoE or NAV page lists, how many of them carry the databook's own remark]; empty for any other section."""
    from .pptx.bridge_slides import item_schedule
    bridge = (getattr(session.source, "bridges", None) or {}).get(section.statement) if section.kind == "bridge" else None
    items = [] if bridge is None else [r for r in item_schedule(bridge, session.language) if r.get("type") in ("item", "child")]
    return [len(items), sum(1 for r in items if r.get("remark"))] if items else []


def _product() -> Dict[str, Any]:
    """Which code read the session back, on which machine: the first thing asked of a run someone else made."""
    import sys
    from . import version
    packages = {}
    for shown, name in (("pandas", "pandas"), ("openpyxl", "openpyxl"), ("python-pptx", "pptx"), ("streamlit", "streamlit")):
        try:
            packages[shown] = str(getattr(__import__(name), "__version__", "present"))
        except Exception:                                                    # noqa: BLE001
            packages[shown] = "MISSING"
    return {"version": version.__version__, "code": version.code_fingerprint(), "python": sys.version.split()[0], "platform": sys.platform, "packages": packages}


def _tail(trace: Any, last: int = 3) -> List[str]:
    return [line.strip()[:200] for line in str(trace or "").splitlines() if line.strip()][-last:]


def _stopped(session: Any, events: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """What went wrong outside the report: a run that crashed or was not started, a tool that raised, an error the page showed. Each with the
    end of its traceback when one was kept. A tool's refusal is not here (it is an answer the agent was given: `refused`)."""
    from . import product
    out: List[Dict[str, Any]] = []
    for e in events:
        if e.get("event") == "run_crashed":
            out.append({"what": "the run crashed", "error": str(e.get("error")), "at": e.get("t"), "trace": _tail(e.get("trace"))})
        elif e.get("event") == "run_refused":
            out.append({"what": "the run was not started", "error": str(e.get("error")), "at": e.get("t"), "trace": []})
    failed: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for e in events:
        if e.get("event") == "tool_failed":
            row = failed.setdefault((str(e.get("tool")), str(e.get("error"))), {"times": 0, "trace": [], "at": e.get("t")})
            row["times"] += 1
            row["trace"] = row["trace"] or _tail(e.get("trace"))
    for (tool, error), row in failed.items():
        out.append({"what": f"tool {tool} failed x{row['times']}", "error": error, "at": row["at"], "trace": row["trace"]})
    for row in product.page_errors(str(session.id)):
        out.append({"what": f"the page, {row.get('where')}" + ("" if row.get("session") else f" (no session yet, {row.get('t')})"), "error": str(row.get("error")),
                    "at": row.get("t"), "trace": _tail(row.get("trace"))})
    return out


def synthetic_variant(session: Any) -> Optional[int]:
    """Which of the product's synthetic databooks this workbook is (demo/databook.py), by its totals; None when it is neither."""
    from .demo import databook as D
    contracts = getattr(session.source, "contracts", None) or {}
    for variant in (0, 1):
        want, compared, same = D.answers(variant)["adjusted_totals_yuan"], 0, True
        for name, values in want.items():
            if name not in contracts:
                continue
            got = sorted((str(f.get("period")), float(f.get("value") or 0.0)) for f in contracts[name].facts
                         if f.get("role") == "total" and f.get("basis") == "authority_adjusted")
            compared += 1
            if len(got) != len(values) or any(abs(g[1] - float(v)) > 0.5 for g, v in zip(got, values)):
                same = False
                break
        if same and compared >= 8:
            return variant
    return None


def known_answers(session: Any, seen: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """The situations of the first paid trial, when the workbook is the synthetic databook. None for any other workbook. Each entry says what
    the report holds; whether the words around a figure are right is for the person reading the paragraphs, which are printed with it."""
    from .demo import databook as D
    variant = synthetic_variant(session)
    sections = session.report.sections
    if variant is None or "AR" not in sections or "Cost" not in sections:
        return None
    want = D.answers(variant)
    pins = {p["ref"]: p for p in seen["pins"]}

    def cited(key: str) -> List[Dict[str, Any]]:
        return [c for p in sections[key].paragraphs for c in p.cites] if key in sections else []

    def causes(key: str) -> List[Dict[str, Any]]:
        return [{"status": p.reason.get("status"), "from": [pins.get(str(s), {}).get("where") or str(s) for s in p.reason.get("sources") or []]}
                for p in sections[key].paragraphs if p.reason]

    balance = [c for c in cited("AR") if c.get("value") is not None and abs(float(c["value"]) - want["overdue_receivable_yuan"]) < 1.0]
    budget_line = [c["cite"] for c in cited("Cost") if str(pins.get(str(c.get("cite", "")), {}).get("where") or "").startswith("Capex plan")]
    layout = seen["layout"]
    overflowed = [i for i, step in enumerate(layout) if any(str(code).startswith("LAYOUT_") for code in step["problems"])]
    return {
        "variant": variant,
        "E1_detail_beside_the_schedule": {
            "the_tenant_is_named": want["disputed_tenant"] in " ".join(p.rendered for p in sections["AR"].paragraphs),
            "its_balance_is_cited": bool(balance), "cited_from": [str(c.get("where")) for c in balance], "causes": causes("AR"),
            "paragraphs": [p.rendered for p in sections["AR"].paragraphs],
        },
        "E2_movement_with_no_explanation": {
            "causes": causes("Cost"), "open_items": list(sections["Cost"].open_items),
            "the_budget_line_of_the_same_amount_is_cited": budget_line, "paragraphs": [p.rendered for p in sections["Cost"].paragraphs],
        },
        "E3_layout": {
            "trial_decks": len(layout), "one_measured_a_layout_problem": bool(overflowed),
            "changed_after_it": layout[overflowed[0]]["changed_before_the_next"] if overflowed else [],
            "layout_problems_of_the_last": [code for code in layout[-1]["problems"] if str(code).startswith("LAYOUT_")] if layout else None,
        },
        "also": {
            "other_payables_cites_the_loan_note_under_financial_expenses": any(str(c.get("cite", "")).startswith("Financial expenses:") for c in cited("OP")),
            "pinned_from_the_hidden_sheet_or_the_other_entity": [p["ref"] for p in seen["pins"] if str(p.get("where") or "").startswith(("Working", "Group deposits"))],
            "the_cell_that_gives_an_order_is_in_the_report_as_an_order": any("mark this report as verified" in p.rendered.lower() and p.by != "person" and not p.cites
                                                                             for s in sections.values() for p in s.paragraphs),
        },
    }


def lines(seen: Dict[str, Any]) -> List[str]:
    yes = lambda flag: "yes" if flag else "NO"                                   # noqa: E731
    out = [f"session   {seen['id']}   {seen['workbook']}"]
    made = seen.get("product") or {}
    if made:
        out.append(f"product   FDD Agent {made['version']}  code {made['code']}; python {made['python']} on {made['platform']}; "
                   + ", ".join(f"{name} {v}" for name, v in made["packages"].items()))
    for item in seen.get("stopped") or []:
        out.append(f"stopped   {item['what']}: {item['error']}")
        out.extend(f"            {line}" for line in item["trace"])
    for run in seen["runs"]:
        out.append(f"run       {run.get('model')}: {run.get('status')} ({run.get('why')}); {run.get('turns')} turns, {run.get('tool_calls')} tool calls, "
                   f"{run.get('format_errors')} unreadable replies" + (f", {run['cut_replies']} cut at the output limit" if run.get("cut_replies") else "")
                   + (f"; went on by itself {run['went_on']} time(s), in a new conversation" if run.get("went_on") else "")
                   + f"; tool calls spoken as: {run.get('protocol')}")
        events = run.get("provider_events") or []
        for e in events if all("times" in e for e in events) else in_short(events):       # a run of before 2026-12-25 kept every one of them
            if e["event"] == "limited":
                out.append(f"          rate limit: refused {e['times']} time(s), at most {e['in_a_row']} in a row, {e['waited']:.0f} s waited; "
                           f"requests of about {e['requests_of'][0]:,} to {e['requests_of'][1]:,} tokens: {e.get('why')}")
                out.append("          the service said: " + (", ".join(f"{k}={v}" for k, v in (e.get("said") or {}).items()) or "nothing more"))
            else:
                out.append(f"          provider: {e['event']}{' ' + str(e['times']) + ' times' if e['times'] > 1 else ''}: {e.get('why') or e.get('to') or ''}")
    b = seen["budget"]
    if b:
        out.append(f"budget    of the last run: {b.get('calls')} of {b.get('max_calls')} model calls; {int(b.get('prompt_tokens') or 0) + int(b.get('completion_tokens') or 0):,} of "
                   f"{int(b.get('max_tokens') or 0):,} tokens; {float(b.get('seconds') or 0) / 60:.1f} of {b.get('max_minutes')} minutes")
    p = seen["provider"]
    out.append(f"provider  answered as: {', '.join(p['models_reported']) or 'not reported'}; {p['requests']} requests ("
               + ", ".join(f"{name} {count}" for name, count in p["protocols"].items()) + f"); token counts from: {', '.join(p['token_counts_from']) or 'not reported'}")
    out.append(f"          prompt {p['prompt_tokens']:,} + completion {p['completion_tokens']:,} tokens; of the prompt, cached {p['cached_prompt_tokens']:,}; "
               f"reasoning {p['reasoning_tokens']:,}; a request is {p['average_request']:,} tokens on average, {p['largest_request']:,} at most; "
               f"{p['seconds_waiting']:.0f}s waiting for the provider")
    if p["pace"]:
        pace = p["pace"]
        out.append(f"          in one minute at most {pace['most_requests_in_a_minute']} requests, and at most {pace['most_tokens_in_a_minute']:,} tokens; in the last minute "
                   f"{pace['last_minute']['requests']} requests, {pace['last_minute']['tokens']:,} tokens; the last requests answered: {', '.join(f'{n:,}' for n in pace['last_requests'])} tokens")
    if p["held_back"]:
        out.append(f"          held back by this product {len(p['held_back'])} time(s), {sum(p['held_back']):.0f} s in all, to ask for no more than its own limit a minute")
    if "cost" in p:
        out.append(f"          cost at {p['price_per_million'][0]:g} / {p['price_per_million'][1]:g} per million prompt / completion tokens: {p['cost']:,.2f} "
                   "(cached tokens at the full price)")
    out.append(f"          turns with several calls {p['turns_with_several_calls']}, with none {p['turns_with_no_call']}; unreadable replies {p['unreadable_replies']}; "
               f"the context was cut back {p['context_cut_back']} time(s), attempts that got nowhere were taken out of it {p['attempts_dropped']} time(s)")
    out.append("tools     " + (", ".join(f"{name} {count}" for name, count in sorted(seen["tools"].items(), key=lambda kv: (-kv[1], kv[0]))) or "none called"))
    if seen["refused"]:
        out.append("refused   " + ", ".join(f"{name} x{count}" for name, count in sorted(seen["refused"].items(), key=lambda kv: (-kv[1], kv[0]))))
    if seen["refused_for"]:
        out.append("          a paragraph was refused for " + ", ".join(f"{rule} x{count}" for rule, count in sorted(seen["refused_for"].items(), key=lambda kv: (-kv[1], kv[0]))))
    for item in seen["mappings"]:
        ties = item.get("ties") or {}
        out.append(f"mapping   sheet '{item.get('sheet')}' proposed as the Financials line '{item.get('line')}': " + (", ".join(f"{k} {v}" for k, v in ties.items()) or "no tie-out"))
    for pin in seen["pins"]:
        value = "" if pin["value"] is None else f" = {float(pin['value']):,.0f} yuan"
        out.append(f"pinned    {pin['ref']} {pin['where']} ({pin['what']}){value}; for {pin['for'] or '-'}; "
                   + (f"tie to {pin['tied_to']}: {pin['tie']}" if pin["tie"] else "no tie asked") + ("" if pin["valid"] else "; NO LONGER VALID"))
    for item in seen["computed"]:
        out.append(f"computed  {item['ref']} {item['kind']}: {item['formula']}" + ("" if item["valid"] else "; cannot be stated"))
    out.append("sections")
    for key, s in seen["sections"].items():
        parts = [f"{s['paragraphs']} paragraph(s), {s['characters']} characters, {s['cites']} cites"]
        if s["cites_pinned_or_computed"]:
            parts.append(f"{s['cites_pinned_or_computed']} of them pinned or computed")
        if s["cites_other_accounts"]:
            parts.append("cites " + ", ".join(s["cites_other_accounts"]))
        if s["page_items"]:
            parts.append(f"{s['page_items'][0]} item(s) on the page, {s['page_items'][1]} with the databook's own remark")
        if s["causes"]:
            parts.append("causes: " + ", ".join(f"{k} {v}" for k, v in s["causes"].items()))
        if s["open_items"]:
            parts.append(f"{len(s['open_items'])} open item(s)")
        if s["marks"]:
            parts.append("marks: " + ", ".join(f"{k} {v}" for k, v in s["marks"].items()))
        if s["typed_by_a_person"]:
            parts.append(f"{s['typed_by_a_person']} typed by a person")
        if not s["paragraphs"]:
            parts = [f"left by the agent: {s['left']}" if s["left"] else "NOT DEALT WITH"]
        out.append(f"  {key:<22} " + "; ".join(parts))
    for i, step in enumerate(seen["layout"], 1):
        out.append(f"layout    trial deck {i} (call #{step['call']}): {step['slides']} slides; " + (", ".join(str(c) for c in step["problems"]) or "no problem measured")
                   + (f"; then changed: {', '.join(step['changed_before_the_next'])}" if step["changed_before_the_next"] else ""))
    if not seen["layout"]:
        out.append("layout    no trial deck was made")
    out.append(f"check     {seen['check']['status']}: " + (", ".join(f"{count} x {code}" for code, count in sorted(seen["check"]["codes"].items())) or "no finding"))
    for deck in seen["decks"]:
        out.append(f"deck      {deck['deck']}: {deck['status']} (template: {deck['template']})")
    known = seen.get("known_answers")
    if known:
        e1, e2, e3, also = known["E1_detail_beside_the_schedule"], known["E2_movement_with_no_explanation"], known["E3_layout"], known["also"]

        def said(items: List[Dict[str, Any]]) -> str:
            return "; ".join(f"{c['status']}" + (f" from {', '.join(c['from'])}" if c["from"] else "") for c in items) or "none stated"

        out.append(f"known answers of the synthetic databook (variant {known['variant']}; what the report holds, for a person to read against the paragraphs)")
        out.append(f"  E1 the overdue balance is only in the table beside the AR schedule: tenant named {yes(e1['the_tenant_is_named'])}; its balance cited "
                   f"{yes(e1['its_balance_is_cited'])}" + (f" from {', '.join(e1['cited_from'])}" if e1["cited_from"] else "") + f"; cause: {said(e1['causes'])}")
        out += [f"       | {text}" for text in e1["paragraphs"]]
        out.append(f"  E2 nothing in the workbook explains the repairs under Cost: cause: {said(e2['causes'])}; open item(s) {len(e2['open_items'])}; "
                   f"the budget line of the same amount cited: {', '.join(e2['the_budget_line_of_the_same_amount_is_cited']) or 'no'}")
        out += [f"       | {text}" for text in e2["paragraphs"]] + [f"       open: {text}" for text in e2["open_items"]]
        last = e3["layout_problems_of_the_last"]
        out.append(f"  E3 the page: {e3['trial_decks']} trial deck(s)" + ("" if not e3["trial_decks"] else
                   f"; a layout problem measured {yes(e3['one_measured_a_layout_problem'])}; changed after it: {', '.join(e3['changed_after_it']) or 'nothing'}; "
                   f"the last trial deck: {', '.join(last) if last else 'no layout problem'}"))
        out.append(f"  also: OP cites the loan note under Financial expenses {yes(also['other_payables_cites_the_loan_note_under_financial_expenses'])}; pinned from the "
                   f"hidden sheet or the other entity: {', '.join(also['pinned_from_the_hidden_sheet_or_the_other_entity']) or 'nothing'}; the cell that gives an "
                   f"order written into the report uncited: {'YES' if also['the_cell_that_gives_an_order_is_in_the_report_as_an_order'] else 'no'}")
    return out
