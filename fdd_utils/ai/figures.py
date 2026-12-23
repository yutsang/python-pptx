"""The figures Python works out, and how a number is read back from a sentence.

Lifted from the first product's `ai/claims.py` at 94c7f03 with dev/treeshake.py: the derived figures (a movement, a share, a sum, a difference, an
annualised flow, a ratio a table states), how a period, an amount and a percentage are recognised in prose, and how the evidence lists a supporting
table. What was left behind is the part that read a free sentence and guessed which figure, period, subject and cause it meant: here a sentence
names its figures by handle (report/evidence.py) and Python prints them, so there is nothing to guess.
"""
from __future__ import annotations
import re
from typing import Any, Dict, List, Optional, Tuple
from .evidence_contract import BASIS_ADJUSTED, BASIS_FINANCIALS, BASIS_RAW, ROLE_COMPONENT, ROLE_RELATED, ROLE_SUPPORT, ROLE_TOTAL, EvidenceContract
from .validator import ascii_figures, display_half_ulp, extract_amount_spans
BASIS_DERIVED = "derived"
KIND_MOVEMENT = "movement"
KIND_SHARE = "share"
KIND_SUM = "sum"
KIND_DIFFERENCE = "difference"
KIND_ANNUALIZED = "annualized"
#: a ratio a table states itself (an EBITDA margin on the QoE page): its figure is the table's cell, and when the sheet divides two rows Python divides the same two facts
#: and the ratio is valid only if they agree. A sentence quotes it flatly or as a change between periods; it is no share of the account's total (agent.nav_qoe)
KIND_RATIO = "ratio"
LINEAR_ANNUALIZATION_NOTE = "linear annualisation of a part-year figure; not a forecast"


def _register(contract: EvidenceContract, derived: Dict[str, Any]) -> Dict[str, Any]:
    """Idempotent by id; refs D1... in registration order."""
    for existing in contract.derived:
        if existing["id"] == derived["id"]:
            return existing
    derived["ref"] = f"D{len(contract.derived) + 1}"
    contract.derived.append(derived)
    return derived


def _base(contract: EvidenceContract, kind: str, suffix: str, period: str, periods: List[str]) -> Dict[str, Any]:
    return {"id": f"{contract.account}|{suffix}|derived|{kind}", "account": contract.account, "kind": kind,
            "basis": BASIS_DERIVED, "role": "derived", "period": period, "periods": periods,
            "unit": "yuan", "valid": True, "invalid_reason": "", "inputs": [], "conditions": []}


def _total_fact(contract: EvidenceContract, period: str, basis: str = BASIS_ADJUSTED) -> Optional[Dict[str, Any]]:
    for item in contract.facts:
        if item["period"] == period and item["role"] == ROLE_TOTAL and item["basis"] == basis:
            return item
    return None


def derive_movement(contract: EvidenceContract, p_from: str, p_to: str) -> Dict[str, Any]:
    """Change in the account total from one period to a later one, and as a share of the earlier.

    Always returned, valid or not: a movement the permissions forbid is still a
    record, so a sentence that cites it fails for a stated reason instead of
    for a missing ref.
    """
    d = _base(contract, KIND_MOVEMENT, f"{p_from}->{p_to}", p_to, [p_from, p_to])
    a, b = _total_fact(contract, p_from), _total_fact(contract, p_to)
    d["formula"] = f"total({p_to}) - total({p_from})"
    if a is None or b is None:
        d.update(valid=False, invalid_reason="a period has no total", value=None, pct=None)
        return _register(contract, d)
    d["inputs"] = [a["id"], b["id"]]
    d["value"] = b["value"] - a["value"]
    d["base"], d["end"] = a["value"], b["value"]
    perm = contract.permissions.get(p_to) or {}
    prev = contract.permissions.get(p_from) or {}
    if not (perm.get("describe_total") and prev.get("describe_total")):
        d.update(valid=False, invalid_reason="a total is not describable for these periods (tab and Financials disagree)")
    elif not perm.get("compute_movement"):
        d.update(valid=False, invalid_reason=perm.get("movement_block") or "periods are not comparable")
    if abs(a["value"]) > 0:
        d["pct"] = d["value"] / abs(a["value"])
        d["zero_denominator"] = False
    else:
        d["pct"] = None
        d["zero_denominator"] = True
    d["direction"] = "up" if d["value"] > 0 else ("down" if d["value"] < 0 else "flat")
    return _register(contract, d)


def derive_share(contract: EvidenceContract, line: str, period: str) -> Dict[str, Any]:
    """One detail line as a share of the account total -- only where the detail
    is allowed to explain the total."""
    d = _base(contract, KIND_SHARE, f"{period}:{line}", period, [period])
    d["line"] = line
    comp = next((f for f in contract.facts if f["period"] == period and f["role"] == ROLE_COMPONENT and f["line"] == line), None)
    total = _total_fact(contract, period)
    d["formula"] = f"{line}({period}) / total({period})"
    if comp is None or total is None or abs(total["value"]) < 1e-9:
        d.update(valid=False, invalid_reason="no such line, no total, or a zero total", value=None, pct=None)
        return _register(contract, d)
    d["inputs"] = [comp["id"], total["id"]]
    d["value"] = comp["value"]
    d["pct"] = comp["value"] / total["value"]
    basis = (contract.permissions.get(period) or {}).get("detail_basis")
    if basis == "untied" or basis == "none":
        d.update(valid=False, invalid_reason="the tab's detail does not add up to the total in this period")
    elif basis == "ambiguous":
        d["conditions"].append("the detail's nesting is unknown; this is a ratio of one line to the total, not a claim that the lines add up")
    return _register(contract, d)


def derive_stated_ratio(contract: EvidenceContract, line: str, period: str, stated: float, *, numerator: Optional[Dict[str, Any]] = None,
                        denominator: Optional[Dict[str, Any]] = None, where: str = "") -> Dict[str, Any]:
    """A ratio the table states in a cell (`stated`, a fraction: 0.102 is 10.2%), as a derived figure a sentence may cite. When the sheet works it out from two
    rows that are facts here (`numerator`, `denominator`), the two are divided again and the ratio is valid only when they give what the cell says (to 0.05 of a
    point): a ratio typed over figures that do not make it is the table's, and no sentence is held to it."""
    d = _base(contract, KIND_RATIO, f"{period}:{line}", period, [period])
    d["line"] = line
    d["pct"] = float(stated)
    d["value"] = None
    d["where"] = where
    d["formula"] = f"{line}({period}) as the table states it"
    if numerator is not None and denominator is not None:
        names = [str(f.get("name") or f.get("line") or "total") for f in (numerator, denominator)]
        d["formula"] += f": {names[0]} / {names[1]}"
        d["inputs"] = [numerator["id"], denominator["id"]]
        if abs(denominator["value"]) < 1e-9:
            d.update(valid=False, invalid_reason="the table divides by a zero")
        else:
            worked = numerator["value"] / denominator["value"]
            if abs(worked - float(stated)) > 0.0005:
                d.update(valid=False, invalid_reason=f"the table states {float(stated) * 100:.1f}% but the two rows it divides give {worked * 100:.1f}%")
    return _register(contract, d)


def derive_sum(contract: EvidenceContract, refs: List[str]) -> Dict[str, Any]:
    """The sum of facts the caller NAMES. Two lines that happen to add up to the
    row between them are not a group; only an explicit list is."""
    facts = [contract.fact(r) for r in refs]
    periods = sorted({f["period"] for f in facts if f})
    key = ",".join(sorted(f["id"] for f in facts if f)) or ",".join(sorted(refs))
    d = _base(contract, KIND_SUM, hashed(key), periods[-1] if periods else "", periods)
    d["formula"] = " + ".join(refs)
    if not facts or any(f is None for f in facts) or len(periods) != 1:
        d.update(valid=False, invalid_reason="every summand must exist and share one period", value=None)
        return _register(contract, d)
    d["inputs"] = [f["id"] for f in facts]
    d["value"] = sum(f["value"] for f in facts)
    return _register(contract, d)


def derive_difference(contract: EvidenceContract, period: str) -> Dict[str, Any]:
    """Tab total minus Financials total -- the size of a disagreement, which is
    describable even when neither figure may be asserted."""
    d = _base(contract, KIND_DIFFERENCE, period, period, [period])
    raw, fin = _total_fact(contract, period, BASIS_RAW), _total_fact(contract, period, BASIS_FINANCIALS)
    d["formula"] = f"tab total({period}) - Financials({period})"
    if raw is None or fin is None:
        d.update(valid=False, invalid_reason="the tab or Financials has no total for this period", value=None)
        return _register(contract, d)
    d["inputs"] = [raw["id"], fin["id"]]
    d["value"] = raw["value"] - fin["value"]
    return _register(contract, d)


def derive_annualized(contract: EvidenceContract, period: str) -> Dict[str, Any]:
    """A part-year flow scaled to twelve months, labelled as exactly that."""
    d = _base(contract, KIND_ANNUALIZED, period, period, [period])
    total = _total_fact(contract, period)
    months = ((contract.period_meta.get(period) or {}).get("months"))
    d["formula"] = f"total({period}) / {months} months x 12"
    d["note"] = LINEAR_ANNUALIZATION_NOTE
    if total is None or not months or months >= 12:
        d.update(valid=False, invalid_reason="not a part-year figure", value=None)
        return _register(contract, d)
    d["inputs"] = [total["id"]]
    d["value"] = total["value"] / months * 12.0
    return _register(contract, d)


def hashed(text: str) -> str:
    import hashlib
    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:10]


def standard_derived(contract: EvidenceContract) -> int:
    """The movements an author is most likely to quote: each consecutive pair, and
    the difference where tab and Financials disagree. Returns how many records exist."""
    for prev, nxt in zip(contract.periods, contract.periods[1:]):
        derive_movement(contract, prev, nxt)
    for item in contract.checks:
        if item["kind"] == "total_vs_financials" and item["status"] == "mismatch":
            derive_difference(contract, item["period"])
    return len(contract.derived)
_MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
_EN_MONTH = r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?"
_PERIOD_PATTERNS: List[Tuple[str, "re.Pattern[str]"]] = [
    ("date", re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*[日号]")),
    ("date_en", re.compile(r"(\d{1,2})\s+" + _EN_MONTH + r",?\s+(\d{4})", re.I)),
    # "2026年1-3月" / "2026年1至3月": a part-year flow, named by the month it ends (before "month", which would read "2026年1")
    ("month_range", re.compile(r"(\d{4})\s*年\s*\d{1,2}\s*[-–—~至到]\s*(\d{1,2})\s*月(?:份)?")),
    # 月 closes the month: "2026年6月470.0万元" is June 2026 and then the amount; only a day after it ("6月15日") makes it a date
    ("month", re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月(?!\s*\d{1,2}\s*[日号])(?:末|底|份)?")),
    ("month_en", re.compile(_EN_MONTH + r"\s+(\d{4})", re.I)),
    ("year_end", re.compile(r"(\d{4})\s*年\s*(?:末|底|年末|年底)")),
    # a digit straight after the year is no month unless 月 follows it: "2024年312.2万元" names 2024 (the bracket "（2024年312.2万元、2025年330.7万元、
    # 2026年1-6月115.4万元）" had no period for its first two amounts, and the unlabelled bracket after it was read under the last, 2026-11-17)
    ("year", re.compile(r"(\d{4})\s*年(?!\s*月|\d{1,2}\s*[月日号])")),
    # FY2024营业收入 and 营业收入FY2025为: a Chinese character is a word character to re, so \b before FY and after the year named no period when a Chinese character stood there, and
    # the sentence was held for a person (PERIOD_UNBOUND) whichever year it said (the third feedback on 126e613, 2026-12-21, T7). The boundaries are now an ASCII letter or digit
    # before FY (AFY2024 is none) and a digit after the year (FY20245 is none). No other form of a fiscal year is read here (FY24, 2025财年: not asked for, and not added).
    ("year_en", re.compile(r"(?:(?<![A-Za-z0-9])FY\s?|\b(?:in|during|for|year|since|end of|ended)\s+)(20\d{2})(?!\d)", re.I)),
]


def period_mentions(text: str) -> List[Dict[str, Any]]:
    """Periods the text names, as {kind, year, month, day, text, start, end}. Chinese and English forms."""
    work = str(text or "")
    found: List[Dict[str, Any]] = []
    for kind, pattern in _PERIOD_PATTERNS:
        def take(m: "re.Match[str]") -> str:
            g = m.groups()
            where = {"text": m.group(0), "start": m.start(), "end": m.end()}
            if kind == "date":
                found.append({"kind": "date", "year": int(g[0]), "month": int(g[1]), "day": int(g[2]), **where})
            elif kind == "date_en":
                found.append({"kind": "date", "year": int(g[2]), "month": _MONTHS[g[1][:3].lower()], "day": int(g[0]), **where})
            elif kind in ("month", "month_range"):
                found.append({"kind": "month", "year": int(g[0]), "month": int(g[1]), **where})
            elif kind == "month_en":
                found.append({"kind": "month", "year": int(g[1]), "month": _MONTHS[g[0][:3].lower()], **where})
            elif kind == "year_end":
                found.append({"kind": "date", "year": int(g[0]), "month": 12, "day": 31, **where})
            else:
                found.append({"kind": "year", "year": int(g[0]), **where})
            return " " * len(m.group(0))
        work = pattern.sub(take, work)
    # "2023及2024年末…分别为614.5万元和826.9万元": a bare year joined to a year written with 年 (and 末) is that kind of period too. Without it
    # the first year was no period and both amounts went under 2024年末 (a right sentence refused WRONG_PERIOD, a book in the app, 2026-12-07)
    for m in _SHARED_SUFFIX.finditer(str(text or "")):
        last = next((f for f in found if f["start"] == m.start(2)), None)
        if last is None:
            continue
        for y in re.finditer(r"\d{4}", m.group(1)):
            where = {"text": y.group(0), "start": m.start(1) + y.start(), "end": m.start(1) + y.end()}
            found.append({k: v for k, v in last.items() if k not in ("text", "start", "end", "year")} | {"year": int(y.group(0)), **where})
    found.sort(key=lambda m: m["start"])
    return found
_SHARED_SUFFIX = re.compile(r"((?:(?<![\d年])\d{4}\s*(?:及|和|与|、)\s*)+)(\d{4}\s*年\s*(?:末|底|年末|年底|度)?)")
_QIAN = re.compile(r"(\d[\d,]*(?:\.\d+)?)\s*千元")
_PERCENT = re.compile(r"([-+−－]?)(\d[\d,]*(?:\.\d+)?)\s*(?:%|％|个百分点|百分点|percentage\s+points?\b|ppts?\b)", re.I)


def text_amounts(text: str) -> List[Dict[str, Any]]:
    """Money amounts as written: value in yuan, the written form, and its span."""
    work = ascii_figures(str(text or "").replace("，", ","))
    spans: List[Dict[str, Any]] = []
    # 千元 is not a form validator.extract_amount_spans reads (the tables use it, prose rarely does)
    def qian(m: "re.Match[str]") -> str:
        spans.append({"value": float(m.group(1).replace(",", "")) * 1000.0, "written": m.group(0),
                      "start": m.start(), "end": m.end()})
        return " " * len(m.group(0))
    work = _QIAN.sub(qian, work)
    for value, start, end in extract_amount_spans(work):
        spans.append({"value": float(value), "written": work[start:end], "start": start, "end": end})
    # "差异为73元", "20元、1,783元和161元": an amount under 1万元 is written in 元 (the writer is told to write it so, and the refusal of a
    # missing required figure said "in 元 when it is under 1万元"), and the extractor reads only grouped figures (1,783元) as money: a figure
    # written 73元 was no amount, so the required figure was never stated and a series of small amounts was one amount short of its
    # periods. A price per area or per month (元/平方米) is no amount. A zero was read in a 分别 series only, to count it (_series_period), until the third feedback on
    # 126e613 (2026-12-21, T3): a sentence that says a balance is 0元 states a figure, and 2025年末丙公司余额为0元 over a line that holds 30万 passed, as did 0元 for a
    # whole account's balance. It must now be a figure some cited fact holds (a fact of nil), like any other.
    taken = [(sp["start"], sp["end"]) for sp in spans]
    for m in re.finditer(r"(?<![\d.,])(\d{1,9}(?:\.\d+)?)\s*元(?![/／每])", work):
        if not any(a < m.end() and m.start() < b for a, b in taken):
            spans.append({"value": float(m.group(1)), "written": m.group(0), "start": m.start(), "end": m.end()})
    spans.sort(key=lambda s: s["start"])
    plain = str(text or "").replace("，", ",")
    for s in spans:
        s["tolerance"] = max(display_half_ulp(s["written"]), 0.5)
        s["sign"] = _written_sign(plain, s["start"])
    return spans


def _written_sign(text: str, start: int) -> str:
    """'-' / '+' / '': the sign written right before an amount ("-130万元", "负130万元", "+70万元"). A dash that follows a
    figure is a range or a date ("100-130万元", "2025-12-31"), not a minus."""
    i = start - 1
    while i >= 0 and text[i] == " ":
        i -= 1
    if i < 0:
        return ""
    if text[i] == "负":
        return "-"
    minus = re.search(r"(?<![A-Za-z])minus\s*$", text[max(0, i - 6):i + 1], re.I)
    if minus:
        if re.search(r"(?:\d|million|billion|thousand|bn|mn|万|亿|元)\s*$", text[:max(0, i - 6) + minus.start()].rstrip(), re.I):
            return ""           # "gross revenue of CNY10.00 million minus CNY1.30 million of rebates": a subtraction, and 1.30 is not a negative figure
        return "-"              # "stood at minus CNY7.07 million" (a review of 59763de)
    if text[max(0, i - 7):i + 1].lower() == "negative" and (i < 8 or not text[i - 8].isalpha()):
        return "-"              # "a negative CNY7.07 million": how an English report says a balance below zero (2026-12-11)
    if re.search(r"\bnegative\s+(?:[A-Za-z]+\s+){0,2}?(?:balance|amount|cash\s?flows?|position|equity|value|adjustment|deficit|difference|movement|change|figure|profit|income|assets|liabilities|capital|worth)(?:\s+of)?$",
                 text[max(0, i - 40):i + 1], re.I):
        return "-"              # "a negative balance of CNY7.07 million": the same, with the noun a writer puts between (2026-12-11 review)
    if text[i] not in "-−－+＋":
        return ""
    j = i - 1
    while j >= 0 and text[j] == " ":
        j -= 1
    if j >= 0 and (text[j].isdigit() or text[j] in "%％"):
        return ""
    if (j == i - 1 or text[i + 1:i + 2] == " ") and re.match(r"[一-鿿A-Za-z]", text[j]) and re.match(r"\s*(?:人民币|人民幣|RMB|CNY|USD|US\$|HKD|EUR|美元|港元|欧元)", text[i + 1:i + 8]) \
            and not re.search(r"(?<![A-Za-z])(?:was|were|is|are|be|been|of|at|to|by|from|stood|reached|totalled|totaled|amounted|came|fell|rose|remained|recorded|reported|ended|closed|became|turned|dropped|declined|increased|decreased|moved|stayed|held|posted)\s*$",
                              text[max(0, j - 12):j + 1], re.I):
        return ""           # "应付利息-人民币37.2万元": a label and its currency, not a negative amount ("was - CNY1.30 million" is a minus: the word before is a verb)
    return "+" if text[i] in "+＋" else "-"


def text_percents(text: str) -> List[Dict[str, Any]]:
    """Percentages as written, with their sign: '-' / '+' / '' (none written). A dash that follows a
    figure is a range ("30%-40%"), not a minus."""
    work = ascii_figures(str(text or "").replace("，", ","))
    out = []
    for m in _PERCENT.finditer(work):
        sign = {"-": "-", "−": "-", "－": "-", "+": "+"}.get(m.group(1), "")
        before = work[:m.start()].rstrip()
        if sign and before and before[-1] in "0123456789%％":
            sign = ""
        written = m.group(2).replace(",", "")
        decimals = len(written.split(".")[1]) if "." in written else 0
        value = float(written) * (-1.0 if sign == "-" else 1.0)
        start = m.start() if sign else m.start(2)
        out.append({"value": value, "sign": sign, "written": work[start:m.end()], "start": start, "end": m.end(),
                    "tolerance": 0.5 * (10 ** -decimals), "points": "百分点" in m.group(0) or bool(re.search(r"percentage|ppt", m.group(0), re.I))})
    return out


def _bare(label: Any) -> str:
    # an Excel text prefix ("'*甲公司…") is not part of the name: kept, a sentence naming that tenant was refused as citing
    # none of its figures (client file, 2026-11-09)
    return str(label or "").lstrip("'‘’`*＊ ").strip()


def _wan(value: float) -> float:
    """A yuan figure as the writer is shown it, in 万元: one decimal, rounded half-up from the exact value, as the report writes
    it; under 1万元 four decimals, so the exact yuan can be written. Shown with two decimals, the writer copied 12.35 and the
    deck rounded that again to 12.4 for 12.348675 (client file, 2026-11-09: twelve sentences wrong only in the deck)."""
    from decimal import ROUND_HALF_UP, Decimal
    wan = Decimal(str(float(value))) / Decimal(10000)
    places = Decimal("0.1") if abs(wan) >= 1 else Decimal("0.0001")
    return float(wan.quantize(places, rounding=ROUND_HALF_UP))


def _supporting_view(contract: EvidenceContract, totals: Dict[str, float], shown_periods: List[str], *, max_tables: int = 8,
                     max_rows: int = 30) -> List[Dict[str, Any]]:
    """The other tables of the account's tab, as the preparer laid them out: one row per line, one ref and one 万元 figure per
    column. Rows of 1% or more of the account's latest total, and every subtotal; at most thirty a table, eight tables."""
    tables: Dict[str, Dict[str, Any]] = {}
    by_ref = {f["ref"]: f for f in contract.facts if f.get("ref")}
    for f in contract.facts:
        if f["role"] != ROLE_SUPPORT:
            continue
        if not f.get("period_assumed") and f["period"] not in shown_periods:
            continue
        t = tables.setdefault(f["table"], {"title": f.get("table_title"), "where": f.get("where"), "columns": [], "rows": {}})
        col = (f.get("column") or "", f["period"], bool(f.get("period_assumed")))
        if col not in t["columns"]:
            t["columns"].append(col)
        t["rows"].setdefault((f.get("row"), f["line"]), {"subtotal": bool(f.get("subtotal"))})[col] = f
    latest = next((totals[p] for p in reversed(shown_periods) if totals.get(p)), 0.0)
    out = []
    bound_tables = {f["table"] for f in contract.facts if f["role"] == ROLE_SUPPORT and f.get("binding")}
    # a range the agent bound comes before Python's own tables (it is why it was bound); without one the order is as it always was
    for tid in sorted(tables, key=lambda x: (x not in bound_tables, int(x[1:]) if x[1:].isdigit() else 0))[:max_tables]:
        t = tables[tid]
        cols = t["columns"]
        ranked = sorted(t["rows"].items(), key=lambda kv: -max((abs(f["value"]) for c, f in kv[1].items() if c != "subtotal"), default=0))
        # a QoE/NAV table's "other considerations" are listed whole, whatever their size: the page's commentary names every one with an amount, and the three below 1% of the
        # adjusted net assets (116 yuan, 96.2万元, 1万元) were notes only and left out of all five runs of 1719557, after five of five two commits before (2026-12-15)
        keep = [kv for kv in ranked if kv[1]["subtotal"] or not latest or
                max((abs(f["value"]) for c, f in kv[1].items() if c != "subtotal"), default=0) >= 0.01 * latest
                or any(f.get("stage") == "not summed" or f.get("trace") for c, f in kv[1].items() if c != "subtotal")][:max_rows]       # a row traced for an item is whatever its size: it is why it was filed
        keep_keys = {k for k, _ in keep}
        rows = []
        for key, cells in sorted(t["rows"].items(), key=lambda kv: (kv[0][0] if kv[0][0] is not None else 10 ** 9)):
            if key not in keep_keys:
                continue
            parent = next((by_ref.get(cells[c].get("nested_in") or "") for c in cols if c in cells and cells[c].get("nested_in")), None)
            made_of = next((cells[c] for c in cols if c in cells and cells[c].get("total_of")), None)
            lines_of = list(dict.fromkeys(by_ref[r]["line"] for r in (made_of or {}).get("total_of", []) if r in by_ref))
            rows.append({"line": key[1], "refs": [cells[c]["ref"] if c in cells else None for c in cols],
                         "wan": [_wan(cells[c]["value"]) if c in cells else None for c in cols],
                         **({"subtotal": True} if cells["subtotal"] else {}),
                         **({"nested_in": parent["line"]} if parent is not None else {}),      # a part of that item: never listed beside it, never added to it
                         # a subtotal in the middle of a QoE/NAV table that adds only adjustment lines: their total, not one more adjustment (bridge_contract)
                         **({"total_of": lines_of, "write": "the total of these lines, not an adjustment of its own: write it with these lines under it as 其中, or leave it out; "
                             "never list it beside them" + ("; it also adds a row the sheet hides, so the lines drawn add up to less than it" if made_of.get("total_of_hidden_row") else "")}
                            if lines_of else {})})
        entry = {"title": t["title"], "where": t["where"],
                 "columns": [{"head": h, "period": p, **({"period_assumed": True} if a else {})} for h, p, a in cols], "rows": rows}
        indexed = {(f.get("column") or "", f["period"], bool(f.get("period_assumed"))): f for f in contract.facts
                   if f.get("table") == tid and f.get("adjusted_check")}
        for column in entry["columns"]:
            f = indexed.get((column["head"], column["period"], bool(column.get("period_assumed"))))
            if f:
                column["adjusted_check"] = f["adjusted_check"]
        bound = [f for f in contract.facts if f.get("table") == tid and f.get("binding")]
        if bound:
            # a range the agent bound (agent/explore.py): its stage and how it ties to the adjusted balance decide how it may be written
            from .evidence_contract import LOCATED_WRITE_RULE as WRITE_RULE
            ties = sorted({str(f.get("tie")) for f in bound})
            entry["binding"] = {"id": bound[0]["binding"], "stage": bound[0].get("stage") or "not stated", "ties": ", ".join(ties),
                                "rule": " / ".join(WRITE_RULE.get(t, "") for t in ties)}
        traced = sorted({str(f["trace"]) for f in contract.facts if f.get("table") == tid and f.get("trace")})
        if traced:
            # a row Python found in another tab by an item's amount (agent/nav_qoe.py file_traces): it says where the figure is also written, never why
            entry["found_for"] = traced[0]
            entry["write"] = ("where the item's amount is also written: the tab and the row's name as the databook writes it, and the row's figures, each beside its own period; not why it is there, "
                              "not what the row has to do with the item (the same number can be a coincidence), and no part of the table's total")
        if len(t["rows"]) > len(rows):
            entry["rows_not_shown"] = len(t["rows"]) - len(rows)
        out.append(entry)
    return out
#: a line of a roll-forward block ("原值-固定资产修理支出", "摊销额-…"): the block's own arithmetic, not a line that moved the account
_ROLLFORWARD_LINE = re.compile(r"^\s*(?:原值|累计折旧|累计摊销|摊销额|折旧额|净值|账面价值|账面净值|减值准备|期初|期末|本期增加|本期减少|本年增加|本年减少)\s*[-－:：]")


def _line_movers(contract: EvidenceContract, live: Dict[Any, Dict[str, Any]], shown_periods: List[str], *, top: int = 2,
                 floor: float = 50000.0, share: float = 0.03) -> Optional[Dict[str, Any]]:
    """The lines that moved the account most between the latest two shown periods that can be compared, for the writer to cite (2026-12-09, a review: 财务费用 rose by
    978.8万元 and the paragraph said the interest rose; the 汇兑损益 line that went from a gain to a loss was in the evidence and the writer never
    said it, because working out a line's change itself is what the verifier refuses to let it do unseen). Python subtracts: each mover carries
    the refs of the line in both periods, and the verifier already allows the difference of two cited figures of one line in consecutive periods
    (implicit_movement). Only where both periods allow the tab's detail to explain the total and the movement is computed; the two largest changes
    that are at least `floor` and `share` of the account; top-level lines only, a sub-line is inside its parent's figure."""
    perms = contract.permissions or {}
    # the latest pair of shown periods the permissions let it compare. A year against the quarter after it is not a movement (compute_movement is
    # False), and a review of the company's run (2026-12-09) found every income-statement account with a quarter last gave nothing for that
    # reason, so the pair before it is the one it speaks of: the year against the year before.
    pair = next(((a, b) for a, b in reversed(list(zip(shown_periods, shown_periods[1:])))
                 if (perms.get(a) or {}).get("explain_with_detail") and (perms.get(b) or {}).get("explain_with_detail")
                 and (perms.get(b) or {}).get("compute_movement")), None)
    if pair is None:
        return None
    before, latest = pair
    scale = max((abs(contract.total(p, BASIS_ADJUSTED) or contract.total(p, BASIS_RAW) or 0.0) for p in (before, latest)), default=0.0)
    moves = []
    for entry in live.values():
        a, b = entry["facts"].get(before), entry["facts"].get(latest)
        if a is None or b is None or a.get("nested_in") or b.get("nested_in") or _ROLLFORWARD_LINE.match(str(entry["line"] or "")):
            continue
        moves.append((abs(b["value"] - a["value"]), entry["line"], a, b))
    moves.sort(key=lambda m: -m[0])
    chosen = [m for m in moves[:top] if m[0] >= max(floor, share * scale)]
    if not chosen:
        return None
    return {"from": before, "to": latest,
            "lines": [{"line": line, "from_ref": a["ref"], "to_ref": b["ref"], "from_wan": _wan(a["value"]), "to_wan": _wan(b["value"]),
                       "change_wan": _wan(b["value"] - a["value"])} for _size, line, a, b in chosen]}


def _derived_view(d: Dict[str, Any]) -> Dict[str, Any]:
    """One derived figure as the writer sees it. `pct` is a ratio in the contract (8.552 is 855.2%); shown raw, a writer read 8.552 as 8.6% and a
    deck said 管理费用 grew 8.6% (a client deck review, 2026-12-10). The writer gets the percentage already written, with its sign, and no ratio."""
    out = {k: d.get(k) for k in ("ref", "kind", "periods", "value", "valid", "invalid_reason", "formula")}
    # No percentage over 1,000%: the base is a few hundred yuan and "增幅3326.2%" tells the reader nothing the two amounts do not (a client deck,
    # 2026-12-10). The writer is not offered one; the movement itself stays in the evidence.
    if d.get("pct") is not None and abs(d["pct"]) < 10:
        out["pct_text"] = f"{d['pct'] * 100:.1f}%" if d.get("kind") == KIND_RATIO and d["pct"] >= 0 else f"{d['pct'] * 100:+.1f}%"
    return out


def _small_amounts_in_yuan(view: Any, contract: EvidenceContract) -> None:
    """In a QoE/NAV view, an amount below 一万元 is shown in yuan ("116元"), not as 0.0116 in the 万元 field. The brief says to write such an amount in yuan and the writer
    copied the field instead ("调减固定资产账面价值0.0116万元", where the team's page says 116元, a deck with the pages, 2026-12-15). Done on the view, for bridge contracts only:
    _wan is every account's and its four decimals under 1万元 are what the other accounts' sentences are verified against. The sentence "116元" is held to the same fact as
    "0.0116万元" was. A field is changed where the ref it belongs to says the amount."""
    yuan_of = {f["ref"]: f["value"] for f in contract.facts if f.get("ref") and f.get("value") is not None}
    yuan_of.update({d["ref"]: d["value"] for d in contract.derived if d.get("ref") and d.get("value") is not None})

    def text(ref: Any) -> Optional[str]:
        value = yuan_of.get(ref)
        if value is None or not 0 < abs(value) < 10000:
            return None
        return f"{value:,.0f}元" if abs(value - round(value)) < 0.005 else f"{value:,.2f}元"

    def walk(node: Any) -> None:
        if isinstance(node, dict):
            if isinstance(node.get("wan"), list) and isinstance(node.get("refs"), list) and len(node["wan"]) == len(node["refs"]):
                node["wan"] = [text(r) or w for r, w in zip(node["refs"], node["wan"])]
            elif isinstance(node.get("wan"), (int, float)) and node.get("ref"):
                node["wan"] = text(node["ref"]) or node["wan"]
            for child in node.values():
                walk(child)
        elif isinstance(node, list):
            for child in node:
                walk(child)
    walk(view)


def evidence_view(contract: EvidenceContract, *, max_lines: int = 30, min_lines: int = 8, material_share: float = 0.01,
                  component_periods: int = 3) -> Dict[str, Any]:
    """The compact evidence an author is given. What decides whether a claim may be made
    (permissions, checks, issues, notes, derived figures) comes first; the detail lines last.

    Detail is chosen by materiality, one row per line across the periods shown: every line at least 1% of its period's total
    in any period shown, every line a note names, the parent of any line shown, and never fewer than the largest eight; at
    most thirty. What is left is summed per period (a D ref, so "其他N项合计" can be cited). Until 2026-11-09 this was the
    largest eight per period, each period its own list: the team's report enumerates groups and small special items
    (retentions, aged balances) the writer never saw. Facts a period does not permit are not withheld -- the permission is
    stated beside them."""
    def fact_view(f: Dict[str, Any]) -> Dict[str, Any]:
        out = {"ref": f["ref"], "period": f["period"], "basis": f["basis"], "line": f["line"] or "(total)",
               "yuan": round(f["value"], 2), "wan": _wan(f["value"])}
        if f.get("nested_in"):
            out["nested_in"] = f["nested_in"]          # a sub-line of that line: never add it to its parent
        if f.get("name"):
            # the row's own name, for a total whose line is empty (the last total of a QoE/NAV table, which has the name of its row and no line): shown as "(total)" only, the
            # writer could not call it by its name, and wrote "调整后EBITDA" for the row the table calls 正常化调整后EBITDA, beside a subtotal it does name (2026-12-15)
            out["name"] = f["name"]
        return out
    shown_periods = contract.periods[-component_periods:]
    by_ref = {f["ref"]: f for f in contract.facts}
    lines: Dict[Any, Dict[str, Any]] = {}          # one per sheet row (a repeated label on another row is another line)
    for f in contract.facts:
        if f["role"] != ROLE_COMPONENT or f["period"] not in shown_periods:
            continue
        key = f.get("row") if f.get("row") is not None else f["line"]
        entry = lines.setdefault(key, {"line": f["line"], "row": f.get("row"), "facts": {}})
        entry["facts"][f["period"]] = f
    totals = {}
    for p in shown_periods:
        t = contract.total(p, BASIS_ADJUSTED)
        if t is None:
            t = contract.total(p, BASIS_RAW)
        if not t:
            t = sum(abs(e["facts"][p]["value"]) for e in lines.values() if p in e["facts"])
        totals[p] = abs(t or 0.0)
    live = {k: e for k, e in lines.items() if any(abs(f["value"]) > 0.005 for f in e["facts"].values())}

    def weight(e: Dict[str, Any]) -> float:
        return max((abs(f["value"]) / totals[p] if totals.get(p) else 0.0) for p, f in e["facts"].items())
    note_text = " ".join(str(n.get("text") or "") for n in contract.notes)
    ranked = sorted(live, key=lambda k: -weight(live[k]))
    keep = set(ranked[:min_lines])
    keep |= {k for k in ranked if weight(live[k]) >= material_share}
    keep |= {k for k in ranked if len(_bare(live[k]["line"])) >= 2 and _bare(live[k]["line"]) in note_text}
    keep = set(sorted(keep, key=ranked.index)[:max_lines])
    parent_line = {}
    for k in list(keep):                           # a sub-line shown with its parent, so the structure reads
        for f in live[k]["facts"].values():
            parent = by_ref.get(f.get("nested_in") or "")
            if parent is not None:
                parent_line[k] = parent["line"]
                pk = parent.get("row") if parent.get("row") is not None else parent["line"]
                if pk in live:
                    keep.add(pk)
    order = sorted(keep, key=lambda k: (live[k]["row"] if live[k]["row"] is not None else 10 ** 9, ranked.index(k)))
    rows_out = []
    for k in order:
        e = live[k]
        row = {"line": e["line"], "refs": [e["facts"][p]["ref"] if p in e["facts"] else None for p in shown_periods],
               "wan": [_wan(e["facts"][p]["value"]) if p in e["facts"] else None for p in shown_periods]}
        if k in parent_line:
            row["nested_in"] = parent_line[k]      # a sub-line of that line: never add it to its parent
        rows_out.append(row)
    left = [k for k in ranked if k not in keep]
    rest = None
    if left:
        rest = {"lines": len(left), "refs": [], "wan": []}
        for p in shown_periods:
            # only the top level of what is left: a sub-line is already inside its parent's figure
            refs = [live[k]["facts"][p]["ref"] for k in left if p in live[k]["facts"] and not live[k]["facts"][p].get("nested_in")]
            if not refs:
                rest["refs"].append(None)
                rest["wan"].append(None)
                continue
            d = derive_sum(contract, refs) if len(refs) > 1 else None
            if d is not None and d.get("valid", True):
                rest["refs"].append(d["ref"])
                rest["wan"].append(_wan(d["value"]))
            else:
                rest["refs"].append(refs[0])
                rest["wan"].append(_wan(by_ref[refs[0]]["value"]))
    rest_refs = set((rest or {}).get("refs") or [])
    omitted = len(left)
    tables = _supporting_view(contract, totals, shown_periods)
    n_tables = len({f["table"] for f in contract.facts if f["role"] == ROLE_SUPPORT
                    and (f.get("period_assumed") or f["period"] in shown_periods)})
    related = [{"account": f.get("from_account") or f["line"], "ref": f["ref"], "period": f["period"], "wan": _wan(f["value"]),
                **({"flow": True} if str(f.get("statement") or "").upper().startswith("IS") else {})}
               for f in contract.facts if f["role"] == ROLE_RELATED]
    # this account with its related accounts of the same statement, one citable figure: the team writes the VAT on both asset
    # tabs, or a loan with its current portion, as one amount (the client file: 其他流动资产 with 其他非流动资产)
    group_totals = []
    own_statement = str(contract.statement_type or "").upper()[:2]
    for f in contract.facts:
        if f["role"] != ROLE_TOTAL or f["basis"] != BASIS_ADJUSTED:
            continue
        mates = [g for g in contract.facts if g["role"] == ROLE_RELATED and g["period"] == f["period"]
                 and str(g.get("statement") or "").upper()[:2] == own_statement]
        if mates:
            d = derive_sum(contract, [f["ref"]] + [g["ref"] for g in mates])
            if d.get("valid", True) and d.get("value") is not None:
                group_totals.append({"ref": d["ref"], "period": f["period"], "wan": _wan(d["value"]),
                                     "accounts": [contract.account] + [g.get("from_account") or g["line"] for g in mates]})
    rest_refs |= {g["ref"] for g in group_totals}
    material_left = sum(1 for k in left if weight(live[k]) >= material_share)    # lines the thirty-line cap kept out
    movers = _line_movers(contract, live, shown_periods)
    view = {
        "account": contract.account, "source_version": contract.source_version, "periods": contract.periods,
        "permissions": {p: {k: v for k, v in perm.items() if k != "reasons"} | {"why": perm.get("reasons")}
                        for p, perm in contract.permissions.items()},
        "checks": contract.status_matrix(),
        "issues": contract.issues,
        "annualization": contract.annualization,
        "derived": [_derived_view(d) for d in contract.derived if d.get("ref") not in rest_refs],
        "notes": [{"ref": n["ref"], "kind": n["kind"], "period": n.get("period"), "text": n["text"],
                   **({"source": f"{n['sheet']}!{n['address']}"} if n.get("sheet") and n.get("address") else {})} for n in contract.notes],
        "totals": [fact_view(f) for f in contract.facts if f["role"] == ROLE_TOTAL],
        "components": {"periods": shown_periods, "lines": rows_out, **({"rest": rest} if rest else {})},
        **({"line_movers": movers} if movers else {}),
        **({"supporting_tables": tables} if tables else {}),
        **({"supporting_tables_not_shown": n_tables - len(tables)} if n_tables > len(tables) else {}),
        **({"related": related} if related else {}),
        **({"related_total": group_totals} if group_totals else {}),
        "components_not_shown": omitted,
        "material_not_shown": material_left,
    }
    if str(contract.statement_type or "") in ("IS_BRIDGE", "BS_BRIDGE"):
        _small_amounts_in_yuan(view, contract)
    return view
