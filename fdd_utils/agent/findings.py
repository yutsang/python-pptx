"""The key findings of the whole book: what an FDD senior reading all of it for the buyer would want looked into.

One model call reads everything at once: every line of the Financials in every period (the BS and the IS, in 万元), what the report says about each
account now, and what the survey found; and writes the findings that matter, each with what it saw, why it matters to a buyer, where to dig in and
what to ask management (ratios, how revenue and margin move, leverage and interest, working capital, cash against debt, negative or odd equity,
large lines nobody explains, part-year comparability, a total that does not follow from its lines).

The model does not get to make numbers up. A figure in a finding is written as an expression over numbers copied from the tables it was given
("(918.6-1032.9)/918.6*100"), and Python evaluates the expression itself and says whether it comes to what the model wrote and whether every
number in it is one of the tables' (or a plain constant such as 100 or 12). A finding whose figure does not recompute is shown with that said.
What the model concludes from the figures is its own view, and is shown as such.
"""
from __future__ import annotations

import ast
import json
import re
from typing import Any, Dict, List, Optional, Tuple

FINDINGS_SYSTEM = (
    "You are the senior of a financial due diligence team, reading the whole financial picture of a target for the BUYER. TABLES give every line of the\n"
    "Financials (BS and IS) in every period, in 万元; COMMENTS are what the report says about each account now; NOTES are what the survey of the workbook\n"
    "found. Write the key findings: what a buyer's adviser would want looked into. Think about how revenue, cost and margin move and what drives them\n"
    "(a part-year period is not comparable with a full year: say so, and annualise to compare); the ratios that matter (gross and operating margin,\n"
    "expense ratios, interest against profit, debt against equity and against cash, receivables and payables against revenue and cost, what the\n"
    "current assets cover); debt and debt-like items and how much of the debt falls due soon; negative or odd equity and what sits in it; lines that\n"
    "are large and unexplained, or that moved a lot; a total that does not follow from its lines; a gap between what the P&L says and what the\n"
    "balance sheet says; whatever a buyer would price, adjust or ask about. Rank by what matters to the price or the deal. 5 to 10 findings; fewer if\n"
    "there are fewer. Do not pad, and do not repeat what the comments already say unless the figures add something.\n"
    "RULES. 1. Use only the numbers in TABLES. 2. Every figure or ratio you put in a finding goes in its 'figures' as an expression over numbers copied\n"
    "from TABLES (in 万元, as printed), for example (918.6-1032.9)/918.6*100 for a margin in percent, with the value you got and its unit; Python will\n"
    "work the expression out again, so write it exactly as you worked it. A constant such as 100, 12, 4 or 365 may stand in an expression. 3. What you\n"
    "conclude from the figures is your view: word it as a view ('可能', '值得关注') where the figures alone do not settle it, and put to management what\n"
    "they cannot settle. 4. Name the accounts to open (the line names as in TABLES) so the person can go and look.\n"
    "Reply with exactly one JSON object: {\"findings\": [{\"title\": \"<short>\", \"severity\": \"high\" | \"medium\" | \"low\", \"what\": \"<what the figures show, a "
    "few sentences>\", \"figures\": [{\"label\": \"<what it is>\", \"expr\": \"<expression>\", \"value\": <number>, \"unit\": \"%\" | \"万元\" | \"x\" | \"天\"}], "
    "\"why\": \"<why it matters to the buyer>\", \"accounts\": [\"<line>\"], \"ask\": \"<what to put to management>\"}]}."
)

#: a constant that may stand in an expression without being one of the tables' numbers
FREE_CONSTANTS = {0, 1, 2, 3, 4, 5, 6, 9, 10, 12, 100, 360, 365, 1000, 10000}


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


def _comments(source: Any, limit: int = 240) -> str:
    from ..ai import claims as cl
    out = []
    for key, candidate in (getattr(source, "candidates", None) or {}).items():
        if candidate.claims:
            out.append(f"{key}: {cl.render_claims(candidate.claims)[:limit]}")
    return "\n".join(out)


def _notes(survey: Any) -> str:
    if survey is None:
        return ""
    out = [f"{x.name}: {x.gaps[0][:120]}" for x in survey.lines if x.gaps]
    out += [f"{x.name}: the agent kept {len(x.kept)} hit(s) from the workbook as notes" for x in survey.lines if x.kept]
    return "\n".join(out[:30])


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
            if isinstance(node.op, ast.Add):
                return a + b
            if isinstance(node.op, ast.Sub):
                return a - b
            if isinstance(node.op, ast.Mult):
                return a * b
            return a / b
        raise ValueError("not arithmetic")
    try:
        return walk(tree), literals
    except (ValueError, ZeroDivisionError):
        return None


def check_figure(figure: Dict[str, Any], known: List[float]) -> Dict[str, Any]:
    """Python works the expression out again. status: ok (it comes to the value, every number in it is the tables' or a plain constant),
    off (it comes to something else: `got`), foreign (a number in it is in no table), unreadable (it is not arithmetic)."""
    done = evaluate(figure.get("expr"))
    if done is None:
        return {"status": "unreadable", "got": None}
    got, literals = done
    foreign = [x for x in literals if abs(x) not in FREE_CONSTANTS and not any(abs(abs(x) - abs(k)) <= 0.06 for k in known)]
    try:
        claimed = float(figure.get("value"))
    except (TypeError, ValueError):
        return {"status": "unreadable", "got": round(got, 2)}
    if foreign:
        return {"status": "foreign", "got": round(got, 2), "foreign": foreign[:3]}
    if abs(got - claimed) <= max(0.06, abs(claimed) * 0.006):
        return {"status": "ok", "got": round(got, 2)}
    return {"status": "off", "got": round(got, 2)}


def parse(text: str) -> Optional[List[Dict[str, Any]]]:
    m = re.search(r"\{.*\}", str(text or ""), re.S)
    try:
        data = json.loads(m.group(0)) if m else None
    except ValueError:
        return None
    items = data.get("findings") if isinstance(data, dict) else None
    if not isinstance(items, list):
        return None
    out = []
    for f in items[:12]:
        if isinstance(f, dict) and str(f.get("title") or "").strip():
            out.append({"title": str(f["title"]).strip()[:120], "severity": str(f.get("severity") or "medium").lower() if str(f.get("severity") or "").lower() in ("high", "medium", "low") else "medium",
                        "what": str(f.get("what") or "").strip()[:900], "why": str(f.get("why") or "").strip()[:500], "ask": str(f.get("ask") or "").strip()[:400],
                        "accounts": [str(a)[:60] for a in (f.get("accounts") or []) if a][:6] if isinstance(f.get("accounts"), list) else [],
                        "figures": [x for x in (f.get("figures") or []) if isinstance(x, dict)][:6] if isinstance(f.get("figures"), list) else []})
    return out or None


def key_findings(source: Any, router: Any, *, role: str = "escalation", survey: Any = None) -> Dict[str, Any]:
    """One call: the model reads the tables, the comments and the survey and writes the findings; Python checks each figure. Returns
    {"findings": [...with "checks"...], "error": "", "model_error": bool}."""
    tables, known = snapshot(source)
    if not tables:
        return {"findings": [], "error": "the Financials gave no statement to read", "model_error": False}
    role = role if role in getattr(router, "roles", ()) else "primary"
    chinese = str(getattr(source, "language", "") or "") in ("Chi", "Chn")
    user = (f"WRITE IN {'简体中文' if chinese else 'English'}.\n\nTABLES:\n{tables}\nCOMMENTS (what the report says now):\n{_comments(source)}"
            + (f"\n\nNOTES (from the survey of the workbook):\n{_notes(survey)}" if _notes(survey) else ""))
    try:
        reply = router.call_as(role, FINDINGS_SYSTEM, user, 3500, "findings")
    except Exception as exc:                                                # noqa: BLE001
        return {"findings": [], "error": f"{type(exc).__name__}: {str(exc)[:200]}", "model_error": True}
    found = parse((reply or {}).get("content"))
    if found is None:
        return {"findings": [], "error": "the reply could not be read", "model_error": True}
    for f in found:
        f["checks"] = [check_figure(x, known) for x in f["figures"]]
    return {"findings": found, "error": "", "model_error": False}
