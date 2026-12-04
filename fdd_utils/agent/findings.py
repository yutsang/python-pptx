"""The key findings of the whole book: an investigation that starts from the Financials and goes where it decides to.

An FDD senior reading a target for the buyer does not write findings from the face of the statements. They start from the Financials, see which line
or ratio looks odd, open the schedule behind it, search the workbook for the note that explains it, work out the ratio, and only then write the
finding. This does the same, as a loop in which the model chooses the step and the state does it:

    OPEN     an account (a Financials line or its tab): its balance and movement, its main lines, its notes, what the report says about it now
    SEARCH   the whole workbook for words a cell would contain (not the Financials sheets)
    READ     the cells round a row of a sheet it has seen in a hit
    RATIO    work an expression out (Python does it) and keep the answer: a margin, a coverage, days
    FINDING  record a finding. Python checks every figure in it first: the expression is worked out again, and every number in it must be one the
             agent has seen (the Financials tables, an account it opened, a hit it was shown, a ratio it worked out) or a plain constant. A figure that
             does not recompute sends the finding back for the model to correct, up to twice; the views it draws from the figures are its own.
    DONE

The steps that matter (an account opened, a search, a ratio, a finding recorded, a finding sent back) are given to `on_step` as they happen, so the
person sees the agent work and not a wait.
"""
from __future__ import annotations

import ast
import json
import re
from typing import Any, Callable, Dict, List, Optional, Tuple

INVESTIGATE_SYSTEM = (
    "You are the senior of a financial due diligence team, reading a target for the BUYER. You start from the Financials (TABLES: every line of the BS and\n"
    "IS in every period, in 万元) and you decide where to look, as a senior does: which line or ratio looks odd, then open the schedule behind it, search\n"
    "the workbook for the note that explains it, work out the ratio, and only then write the finding. Look at how revenue, cost and margin move (a\n"
    "part-year period is not comparable with a full year: annualise to compare); gross and operating margin and expense ratios; interest against profit;\n"
    "debt against equity and against cash, and how much of the debt falls due soon; receivables and payables against revenue and cost; what current assets\n"
    "cover; negative or odd equity and what sits in it; lines that are large and unexplained or that moved a lot; a total that does not follow from its\n"
    "lines; a gap between the P&L and the balance sheet; whatever a buyer would price, adjust or ask about. Rank by what matters to the price or the deal.\n"
    "Each step you choose ONE of:\n"
    "  open     an account: {\"action\": \"open\", \"account\": \"<line name as in OPENABLE>\", \"why\": \"...\"}. You get its balance by period, its main lines, its notes and\n"
    "           what the report says about it now.\n"
    "  search   {\"action\": \"search\", \"query\": \"<words a cell would contain>\", \"why\": \"...\"}: the whole workbook, up to six alternative words separated by commas.\n"
    "  read     {\"action\": \"read\", \"sheet\": \"<sheet>\", \"row\": <n>} for a sheet and row you saw in a hit.\n"
    "  ratio    {\"action\": \"ratio\", \"label\": \"毛利率\", \"expr\": \"(918.6-1032.9)/918.6*100\", \"unit\": \"%\"}: Python works it out and tells you the value. Use it\n"
    "           for every ratio, so a figure in a finding is one you have worked out.\n"
    "  finding  {\"action\": \"finding\", \"title\": \"...\", \"severity\": \"high\"|\"medium\"|\"low\", \"what\": \"what the figures show, a few sentences\",\n"
    "           \"figures\": [{\"label\": \"...\", \"expr\": \"...\", \"value\": <number>, \"unit\": \"%\"|\"万元\"|\"x\"|\"天\"}], \"why\": \"why it matters to the buyer\",\n"
    "           \"accounts\": [\"<line>\"], \"ask\": \"what to put to management\"}.\n"
    "  done     when what is left would not change what the buyer is told.\n"
    "RULES. Every number in an expression is one you have SEEN (TABLES, an account you opened, a hit, a ratio you worked out) or a plain constant (100, 12,\n"
    "365): Python works each expression out again and sends a finding back if a figure does not recompute. What you conclude from the figures is your view:\n"
    "word it as a view ('可能', '值得关注') where the figures alone do not settle it, and put to management what they cannot settle. 5 to 10 findings, fewer\n"
    "if there are fewer; do not pad. Open only what you need: a step costs money.\n"
    "Reply with exactly one JSON object, the step."
)

#: a constant that may stand in an expression without being a number seen
FREE_CONSTANTS = {0, 1, 2, 3, 4, 5, 6, 9, 10, 12, 100, 360, 365, 1000, 10000}
MAX_FINDINGS = 10
MAX_BACK = 2
SEEN_KEPT = 5


def _wan(value: Any) -> Optional[float]:
    try:
        return round(float(value) / 10000.0, 1)
    except (TypeError, ValueError):
        return None


def snapshot(source: Any) -> Tuple[str, List[float]]:
    """(the tables as text, every number in them): the BS and the IS from the Financials, every line, every period, in 万元."""
    rows: List[str] = []
    known: List[float] = []
    for label, key in (("BS", "balance_sheet"), ("IS", "income_statement")):
        df = (getattr(source, "bs_is_results", None) or {}).get(key)
        if df is None or getattr(df, "empty", True):
            continue
        periods = [str(c) for c in df.columns[1:]]
        rows.append(f"{label} (万元) | " + " | ".join(periods))
        for _, row in df.iterrows():
            values = [_wan(row[c]) for c in df.columns[1:]]
            known.extend(v for v in values if v is not None)
            rows.append(f"{row[df.columns[0]]} | " + " | ".join("" if v is None else f"{v:,.1f}" for v in values))
        rows.append("")
    return "\n".join(rows), known


# -- the figures are checked by Python ------------------------------------------------------------------------------

def evaluate(expr: str) -> Optional[Tuple[float, List[float]]]:
    """(the value of an arithmetic expression, the numbers written in it), or None when it is anything but numbers, + - * / and brackets."""
    try:
        tree = ast.parse(str(expr or "").replace("×", "*").replace("÷", "/").replace(",", "").replace("%", "").strip(), mode="eval")
    except SyntaxError:
        return None
    literals: List[float] = []

    def walk(node: Any) -> float:
        if isinstance(node, ast.Expression):
            return walk(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
            literals.append(float(node.value))
            return float(node.value)
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.USub, ast.UAdd)):
            v = walk(node.operand)
            return -v if isinstance(node.op, ast.USub) else v
        if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
            a, b = walk(node.left), walk(node.right)
            return a + b if isinstance(node.op, ast.Add) else a - b if isinstance(node.op, ast.Sub) else a * b if isinstance(node.op, ast.Mult) else a / b
        raise ValueError("not arithmetic")
    try:
        return walk(tree), literals
    except (ValueError, ZeroDivisionError):
        return None


def _foreign(literals: List[float], known: List[float]) -> List[float]:
    return [x for x in literals if abs(x) not in FREE_CONSTANTS and not any(abs(abs(x) - abs(k)) <= 0.06 for k in known)]


def check_figure(figure: Dict[str, Any], known: List[float]) -> Dict[str, Any]:
    """Python works the expression out again. status: ok (it comes to the value, every number in it was seen or is a plain constant), off (it comes
    to something else: `got`), foreign (a number in it was never seen), unreadable (it is not arithmetic)."""
    done = evaluate(figure.get("expr"))
    if done is None:
        return {"status": "unreadable", "got": None}
    got, literals = done
    foreign = _foreign(literals, known)
    try:
        claimed = float(figure.get("value"))
    except (TypeError, ValueError):
        return {"status": "unreadable", "got": round(got, 2)}
    if foreign:
        return {"status": "foreign", "got": round(got, 2), "foreign": foreign[:3]}
    if abs(got - claimed) <= max(0.06, abs(claimed) * 0.006):
        return {"status": "ok", "got": round(got, 2)}
    return {"status": "off", "got": round(got, 2)}


# -- what the state does for each step -------------------------------------------------------------------------------

def _numbers_in(text: str) -> List[float]:
    out = []
    for m in re.findall(r"-?\d[\d,]*\.?\d*", text or ""):
        try:
            out.append(float(m.replace(",", "")))
        except ValueError:
            continue
    return out


def _account_digest(source: Any, tab: str) -> Tuple[str, List[float]]:
    """A short reading of one account: balance by period, main lines, notes, what the report says now. Returns (text, the numbers it shows)."""
    from ..ai import claims as cl
    contract = (getattr(source, "contracts", None) or {}).get(tab)
    if contract is None:
        return "", []
    view = cl.evidence_view(contract)
    periods = list(view.get("periods") or [])
    by_period: Dict[str, Any] = {}
    for t in view.get("totals") or []:                                     # the authority's figure where there is one, else the Financials', else the tab's
        if t.get("line") == "(total)" and t.get("basis") in ("authority_adjusted", "financials", "raw_schedule"):
            rank = {"authority_adjusted": 0, "financials": 1, "raw_schedule": 2}[t["basis"]]
            if t["period"] not in by_period or rank < by_period[t["period"]][0]:
                by_period[t["period"]] = (rank, t.get("wan"))
    lines = [f"    {x.get('line')}: " + " / ".join("" if v is None else f"{v:,.1f}" for v in (x.get("wan") or [])) for x in (view.get("components") or {}).get("lines", [])[:10]]
    notes = [f"    {str(n.get('text') or '')[:130]}" for n in (view.get("notes") or [])[:6]]
    candidate = (getattr(source, "candidates", None) or {}).get(tab)
    said = cl.render_claims(candidate.claims)[:260] if candidate is not None and candidate.claims else ""
    total = " / ".join(f"{p}: {by_period[p][1]:,.1f}" for p in periods if p in by_period and by_period[p][1] is not None)
    text = (f"ACCOUNT {tab} (万元; periods {', '.join(periods)})\n  total: {total}"
            + ("\n  main lines (by period):\n" + "\n".join(lines) if lines else "")
            + (f"\n  notes ({len(view.get('notes') or [])}):\n" + "\n".join(notes) if notes else "")
            + (f"\n  the report says now: {said}" if said else ""))
    return text, _numbers_in(text)


def _search(source: Any, query: str) -> List[Dict[str, Any]]:
    from . import tools as T
    words = [w for w in re.split(r"[\s,;，；、/|]+", query) if w][:6]
    seen: Dict[str, Dict[str, Any]] = {}
    for word in words:
        result = T.call_tool(source, "search_notes", {"query": word, "max_hits": 4, "skip_financials": True})
        for hit in (list((result.data or {}).get("hits") or []) if result.ok else []):
            seen.setdefault(str(hit.get("location")), hit)
    return list(seen.values())[:8]


def _parse_step(text: str) -> Optional[Dict[str, Any]]:
    m = re.search(r"\{.*\}", str(text or ""), re.S)
    try:
        data = json.loads(m.group(0)) if m else None
    except ValueError:
        return None
    return data if isinstance(data, dict) and str(data.get("action") or "").lower() in ("open", "search", "read", "ratio", "finding", "done") else None


def _clean_finding(step: Dict[str, Any]) -> Dict[str, Any]:
    sev = str(step.get("severity") or "").lower()
    return {"title": str(step.get("title") or "").strip()[:120], "severity": sev if sev in ("high", "medium", "low") else "medium",
            "what": str(step.get("what") or "").strip()[:900], "why": str(step.get("why") or "").strip()[:500], "ask": str(step.get("ask") or "").strip()[:400],
            "accounts": [str(a)[:60] for a in (step.get("accounts") or []) if a][:6] if isinstance(step.get("accounts"), list) else [],
            "figures": [x for x in (step.get("figures") or []) if isinstance(x, dict)][:6] if isinstance(step.get("figures"), list) else []}


def investigate(source: Any, router: Any, *, role: str = "escalation", survey: Any = None, max_steps: int = 14,
                on_step: Optional[Callable[[Dict[str, str]], None]] = None) -> Dict[str, Any]:
    """The loop. Returns {"findings": [...each with "checks"...], "steps": [{"kind", "text"}...], "error": "", "model_calls": n}. A model that fails or a budget
    that runs out ends it with what it has found so far."""
    tables, known = snapshot(source)
    out: Dict[str, Any] = {"findings": [], "steps": [], "error": "", "model_calls": 0}
    if not tables:
        out["error"] = "the Financials gave no statement to read"
        return out
    role = role if role in getattr(router, "roles", ()) else "primary"
    chinese = str(getattr(source, "language", "") or "") in ("Chi", "Chn")
    names: Dict[str, Tuple[str, str]] = {}
    lines = [x for x in (getattr(survey, "lines", None) or []) if x.status != "skipped"]
    if not lines:
        from . import graph as G
        lines = [x for x in G.inventory(source) if x.status != "skipped"]
    for x in lines:
        names[x.name.casefold()] = (x.name, x.tab)
    for tab in getattr(source, "contracts", None) or {}:
        names.setdefault(str(tab).casefold(), (str(tab), str(tab)))
    openable = "\n".join(f"{n} -> tab {t or '(none)'}" for n, t in names.values())

    def say(kind: str, text: str) -> None:
        out["steps"].append({"kind": kind, "text": text})
        if on_step is not None:
            on_step({"kind": kind, "text": text})

    seen: List[str] = []
    computed: List[str] = []
    opened: set = set()
    back: Dict[str, int] = {}
    unreadable = 0
    for n in range(max(1, int(max_steps))):
        state = (f"WRITE IN {'简体中文' if chinese else 'English'}.\n\nTABLES:\n{tables}\nOPENABLE (Financials line -> its tab):\n{openable}\n\n"
                 + ("SEEN SO FAR:\n" + "\n\n".join(seen[-SEEN_KEPT:]) + "\n\n" if seen else "")
                 + ("WORKED OUT:\n" + "\n".join(computed[-12:]) + "\n\n" if computed else "")
                 + (f"FINDINGS RECORDED ({len(out['findings'])}): " + "; ".join(f["title"] for f in out["findings"]) + "\n\n" if out["findings"] else "")
                 + f"STEPS LEFT: {max_steps - n}")
        try:
            reply = router.call_as(role, INVESTIGATE_SYSTEM, state, 1500, "findings")
        except Exception as exc:                                            # noqa: BLE001
            out["error"] = f"{type(exc).__name__}: {str(exc)[:200]}"
            break
        out["model_calls"] += 1
        step = _parse_step((reply or {}).get("content"))
        if step is None:
            unreadable += 1
            if unreadable >= 2:
                out["error"] = "the model's reply could not be read twice in a row"
                break
            continue
        unreadable = 0
        action = str(step["action"]).lower()
        if action == "done":
            say("done", str(step.get("why") or "enough")[:100])
            break
        if action == "open":
            name = str(step.get("account") or "").strip()
            hit = names.get(name.casefold())
            if hit is None or not hit[1]:
                seen.append(f"OPEN {name}: no tab to open for it (a line with no tab is only the Financials)")
                say("open", f"{name}: no tab behind it")
            elif hit[1] in opened:
                seen.append(f"OPEN {name}: already opened")
            else:
                opened.add(hit[1])
                text, nums = _account_digest(source, hit[1])
                known.extend(nums)
                seen.append("OPEN " + (text or f"{hit[1]}: nothing to show"))
                say("open", f"Opened {hit[0]}" + (f": {str(step.get('why'))[:80]}" if step.get("why") else ""))
        elif action == "search":
            query = str(step.get("query") or "").strip()[:80]
            hits = _search(source, query) if query else []
            for h in hits:
                known.extend(_numbers_in(str(h.get("text") or "")))
            seen.append(f"SEARCH {query!r}: " + ("; ".join(f"{h.get('location')}: {str(h.get('text') or '')[:110]}" for h in hits) or "nothing"))
            say("search", f"Searched {query!r}: {len(hits)} hit(s)")
        elif action == "read":
            from . import tools as T
            try:
                row = int(step.get("row") or 0)
            except (TypeError, ValueError):
                row = 0
            res = T.call_tool(source, "read_source_block", {"sheet": str(step.get("sheet") or ""), "row": row, "rows_before": 1, "rows_after": 6, "max_cols": 10}) if row >= 1 else None
            rows = ((res.data or {}).get("rows") or []) if res is not None and res.ok else []
            text = " / ".join(f"r{r.get('row')}: " + ", ".join(f"{k}={str(v)[:24]}" for k, v in list((r.get("cells") or {}).items())[:6]) for r in rows[:7])
            known.extend(_numbers_in(text))
            seen.append(f"READ {step.get('sheet')}!{row}: {text or 'could not read it'}")
            say("read", f"Read {step.get('sheet')} row {row}")
        elif action == "ratio":
            done = evaluate(step.get("expr"))
            label = str(step.get("label") or "ratio")[:40]
            if done is None:
                computed.append(f"{label}: the expression could not be worked out")
                say("ratio", f"{label}: not arithmetic")
            else:
                value, literals = done
                foreign = _foreign(literals, known)
                computed.append(f"{label} = {step.get('expr')} = {value:,.2f}{step.get('unit') or ''}" + (f" (the number {foreign[0]} is one you have not seen)" if foreign else ""))
                if not foreign:
                    known.append(round(value, 2))
                say("ratio", f"{label} = {value:,.1f}{step.get('unit') or ''}")
        elif action == "finding":
            finding = _clean_finding(step)
            if not finding["title"]:
                continue
            checks = [check_figure(x, known) for x in finding["figures"]]
            bad = [(x, c) for x, c in zip(finding["figures"], checks) if c["status"] != "ok"]
            tries = back.get(finding["title"], 0)
            if bad and tries < MAX_BACK:
                back[finding["title"]] = tries + 1
                why = "; ".join(f"{x.get('label')}: " + ("it works out to " + str(c.get("got")) if c["status"] == "off" else
                                                          "uses a number you have not seen (" + str(c.get("foreign")) + ")" if c["status"] == "foreign" else "not arithmetic")
                                for x, c in bad)
                seen.append(f"FINDING SENT BACK: {finding['title']}: {why}. Correct the figures and send it again.")
                say("sent_back", f"“{finding['title']}” sent back: a figure did not recompute")
                continue
            finding["checks"] = checks
            out["findings"].append(finding)
            say("finding", f"Finding {len(out['findings'])}: {finding['title']} ({finding['severity']})")
            if len(out["findings"]) >= MAX_FINDINGS:
                say("done", "enough findings")
                break
    return out
