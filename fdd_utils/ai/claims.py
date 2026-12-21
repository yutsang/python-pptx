"""Claims: what a sentence says, what it cites, and whether the two agree.

`SourceIndex.matches` answers "is there a number near this one somewhere in the
pool". That is useful for diagnosis and it is how a wrong figure that happens to
equal another account's balance passed as "data-backed". A claim is checked the
other way round: the author names the facts a sentence rests on, Python computes
every derived figure, and the check is whether the TEXT says what the CITED facts
say -- same period, same line, same basis, same sign and unit, rounded the way it
is printed. A number that is right but cited from the wrong place fails.

The author is a model or a person editing a paragraph; either produces claims:

    {"account": "应收账款", "kind": "movement", "periods": ["2024-12-31", "2025-12-31"],
     "text": "应收账款较上年末增加120.0万元，增幅10.0%",
     "cites": ["F7", "F3", "D2"],              # facts, or derived facts Python computed
     "cause_cites": [], "inference": false}

Verdicts keep the questions apart, because folding them is how "the number was
found" came to mean "the claim was verified":

    citations   every ref exists, belongs to this account and this source version
    amounts     every amount in the text is accounted for by a cited fact or by a
                figure Python derived from cited facts
    binding     the right period, line and basis: not just the right number
    arithmetic  percentages, sums, annualisation, zero denominators
    causal      a stated cause rests on a cited note, or is marked as inference
    coverage    nothing numeric in the text is left unaccounted for

Severity: `failed` stops a deliverable; `info` is disclosed (an inference marked
as such is what the deck renders in orange).
"""
from __future__ import annotations

import itertools
import math
import re
from functools import lru_cache
from dataclasses import dataclass, field
from typing import Any, Dict, Iterable, List, Optional, Tuple

from .evidence_contract import (
    BASIS_ADJUSTED, BASIS_FINANCIALS, BASIS_RAW, ROLE_COMPONENT, ROLE_RELATED, ROLE_SUPPORT, ROLE_TOTAL, TIE_ABSOLUTE, EvidenceContract,
    tie_tolerance,
)
from .validator import _WRITTEN_NUMBER, ascii_figures, display_half_ulp, extract_amount_spans

# ---------------------------------------------------------------------------
# Derived facts: Python computes the numbers
# ---------------------------------------------------------------------------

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


# ---------------------------------------------------------------------------
# What the text says
# ---------------------------------------------------------------------------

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


_RUN_JOIN = re.compile(r"^\s*(?:[、，,]|和|及|与|以及)\s*$")
_LIST_JOIN = re.compile(r"^[度末底期份]?\s*(?:[、，,]|和|及|与|以及)\s*$")


def _amount_run(text: str, start: int) -> List[Dict[str, Any]]:
    """The amounts written as one list ("108.1万元、107.4万元、47.6万元") that holds the amount at `start`; just it when it stands alone."""
    spans = sorted(text_amounts(text), key=lambda sp: sp["start"])
    runs: List[List[Dict[str, Any]]] = []
    for sp in spans:
        if runs and _RUN_JOIN.match(text[runs[-1][-1]["end"]:sp["start"]]):
            runs[-1].append(sp)
        else:
            runs.append([sp])
    return next((r for r in runs if any(sp["start"] == start for sp in r)), [])


def _period_list(text: str, before: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """The periods named as one list ("2024年度、2025年度及2026年1-6月") that came last before the amount; [] when the last period named
    stands alone."""
    ordered = sorted(before, key=lambda m: m["start"])
    lists: List[List[Dict[str, Any]]] = []
    for m in ordered:
        if lists and _LIST_JOIN.match(text[lists[-1][-1]["end"]:m["start"]]):
            lists[-1].append(m)
        else:
            lists.append([m])
    return lists[-1] if lists else []


def _range_years(text: str, start: int, n: int) -> List[Dict[str, Any]]:
    """"2023-2025年各年调减…44.2万、45.8万、45.8万元": the run of amounts after a range of years is one year each, when the counts agree."""
    found = None
    for found in re.finditer(r"(\d{4})\s*年?\s*(?:至|到|-|－|—|~)\s*(\d{4})\s*年", text[:start]):
        pass
    if found is None or re.search(r"[。；;]", text[found.end():start]):
        return []
    years = list(range(int(found.group(1)), int(found.group(2)) + 1))
    if len(years) != n:
        return []
    end_of_year = "末" in text[found.end():start]
    out = []
    for y in years:
        where = {"text": f"{y}年", "start": found.start(), "end": found.end()}
        out.append({"kind": "date", "year": y, "month": 12, "day": 31, **where} if end_of_year else {"kind": "year", "year": y, **where})
    return out


def _labelled_series(text: str, before: List[Dict[str, Any]], n: int) -> List[Dict[str, Any]]:
    """"（2024年312.2万元、2025年330.7万元、2026年1-6月115.4万元）…（142.7万元、139.1万元、64.3万元）": a run of n amounts with no period
    of its own, right after n periods each written with its amount, in order, is the same periods again."""
    ordered = sorted(before, key=lambda m: m["start"])[-n:]
    if len(ordered) < n:
        return []
    keys = [(m["year"], m.get("month") or 0, m.get("day") or 0) for m in ordered]
    if keys != sorted(set(keys)):
        return []
    amounts = text_amounts(text)
    if not all(any(0 <= sp["start"] - m["end"] <= 3 for sp in amounts) for m in ordered):
        return []
    return ordered


def attached_period(text: str, start: int, end: int, mentions: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    """The period an amount at [start, end) is written under: the nearest mention before it in the
    same sentence, else the nearest after it ("余额130万元（2025年12月31日）"). None if the sentence names none."""
    before = [m for m in mentions if m["end"] <= start and "。" not in text[m["end"]:start]]
    found = _series_period(text, start, mentions, before)
    if found is not None:
        return found
    return _single_period(text, start, end, mentions, before)


def _series_period(text: str, start: int, mentions: List[Dict[str, Any]], before: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    """The period of the amount at `start` when it is one of a series whose place says its period (分别, a run of amounts after a list of
    periods, a range of years); None when it is not, or the series and the periods do not line up. Taken out of attached_period unchanged
    (2026-12-18) so that check_reading holds an agent's reading to the same place-by-place rule."""
    # "2023年和2024年…分别调减614.5万元和826.9万元": the n-th amount after 分别 is the n-th period before it
    split = text.rfind("分别", 0, start)
    # A clause ends at 。 or ； : 分别 binds the amounts of its own clause to the periods of its own clause, or, where the clause names
    # none ("…；广告及推广费用分别为0.8万元、1.9万元、3.7万元"), to the list the nearest earlier clause gave. Before 2026-11-17 the amounts
    # counted ran to the sentence's end and the periods back to its start: a second 分别 clause (six amounts for three periods) switched
    # the rule off and every amount of the first was read under the last period, and three clauses of one period and three lines each
    # (a 3x3 table in one sentence) switched it on wrongly, reading the third clause's amounts under the first clause's years.
    if split >= 0 and not re.search(r"[。；;]", text[split:start]):
        boundaries = [m.end() for m in re.finditer(r"[。；;]", text[:split])]
        clause_start = boundaries[-1] if boundaries else 0
        listed = sorted((m for m in before if clause_start <= m["start"] and m["end"] <= split), key=lambda m: m["start"])
        if not listed:                 # a clause with no period of its own takes the list of the nearest earlier clause that has one
            edges = [0] + boundaries
            for lo, hi in zip(reversed(edges[:-1]), reversed(edges[1:])):
                own = sorted((m for m in before if lo <= m["start"] and m["end"] <= hi), key=lambda m: m["start"])
                if len(own) >= 2:
                    listed = own
                    break
        stop = re.search(r"[。；;]|分别|其中", text[split + 2:])
        limit = split + 2 + stop.start() if stop else len(text)
        # a period named after 分别 starts the next statement ("…分别为304.2万元和315.5万元，2025年度较上年增加11.3万元") and an amount in a
        # bracket is a part of the one before it ("分别为179.2万元、155.3万元和73.9万元（其中物业费108.1万元…）"): neither is counted as
        # one of the series, or its length stops matching the periods and every amount is read under the last one (two refused right
        # sentences of one book, 2026-11-17)
        later = [m["start"] for m in mentions if m["start"] > split + 2]
        if later:
            limit = min(limit, min(later))
        shut = _bracket_spans(text)
        # The series is the one the figure at `start` belongs to. "2023年度、2024年度及2025年10月，EBITDA率分别为10.2%、12.9%及11.8%" is a series of percentages, and counting the
        # amounts of the sentence (none) left the index empty, so every percentage was read under the last period named and refused WRONG_PERIOD (the QoE band of a
        # company-machine run, 2026-12-16: the margin sentence was left out of the page, and its three figures with it).
        percents = [sp for sp in text_percents(text) if not sp["points"]]
        in_percents = any(sp["start"] == start for sp in percents)
        series = [sp for sp in (percents if in_percents else text_amounts(text)) if split < sp["start"] < limit and not any(b0 <= sp["start"] < b1 for b0, b1 in shut)]
        # "分别为0元、0元、281.1万元和0元": a bare zero is no amount to the extractor and the series came up one short of its periods, so
        # the one amount went under the last period (a refused right sentence, 2026-11-17)
        if not in_percents:
            series += [{"start": m.start(), "end": m.end(), "value": 0.0} for m in re.finditer(r"(?<![\d.,])0(?:\.0+)?元|零元", text)
                       if split < m.start() < limit and not any(sp["start"] <= m.start() < sp["end"] for sp in series)]
        series.sort(key=lambda sp: sp["start"])
        index = next((i for i, sp in enumerate(series) if sp["start"] == start), None)
        if len(listed) >= 2 and index is not None and len(series) == len(listed):
            return listed[index]
        # "2023年至2025年各年末…分别为A、B和C": a range of years is one year per amount (a portfolio book wrote its differences
        # this way four times and each was refused as written under the last year, 2026-11-10)
        span = None
        for span in re.finditer(r"(\d{4})\s*年?\s*(?:至|到|-|－|—|~)\s*(\d{4})\s*年", text[:split]):
            pass
        if span is not None and index is not None:
            years = list(range(int(span.group(1)), int(span.group(2)) + 1))
            if 2 <= len(years) == len(series):
                where = {"text": f"{years[index]}年", "start": span.start(), "end": span.end()}
                if "末" in text[span.end():split]:
                    return {"kind": "date", "year": years[index], "month": 12, "day": 31, **where}
                return {"kind": "year", "year": years[index], **where}
    # "…（108.1万元、107.4万元、47.6万元）" after "2024年度、2025年度及2026年1-6月": a run of amounts as long as the list of periods the
    # sentence gave last is that list again, one period for each
    run = _amount_run(text, start)
    if len(run) >= 2:
        index = next((i for i, sp in enumerate(run) if sp["start"] == start), None)
        last = _period_list(text, before)
        if index is not None:
            if last and len(last) == len(run):
                return last[index]
            for found in (_range_years(text, start, len(run)), _labelled_series(text, before, len(run))):
                if found:
                    return found[index]
    return None


#: what a bracket may hold besides a period and still be only that period ("本期营业成本（2026年1月）为130.1万元"): anything more makes it a date (_event_date)
_PURE = re.compile(r"[\s，,。；;：:]|截至|截止|期末|年末|年度|当期|本期|为|的")


def _event_date(text: str, m: Dict[str, Any], start: int, shut: List[Tuple[int, int]]) -> bool:
    """A date something happened on is no period the sentence reports: "（房屋建筑物于2024年3月完工转固）", "目标公司成立于2024年3月", "…完工转固". A bracket that
    holds only the period ("本期营业成本（2026年1月）为130.1万元") is the amount's own period, and so is any mention in the bracket the amount at `start` is itself
    in ("甲所22.36万元（含2025年审计费18.36万元）"). A review of 59763de reproduced the first, a review of 1f496ac the other three. Taken out of _single_period
    unchanged (2026-12-20) so that a reading is held to the same rule (_admitted, _reading_periods)."""
    for b0, b1 in shut:
        if b0 <= m["start"] < b1:
            if b0 <= start < b1:
                return False
            if _PURE.sub("", text[b0 + 1:m["start"]] + text[m["end"]:b1 - 1]):
                return True
    return bool(re.search(r"(?:成立|设立|签署|签订|取得|开业|收购|完工|竣工)于\s*$", text[max(0, m["start"] - 6):m["start"]])
                or re.match(r"[^，。；;（(]{0,4}(?:完工|竣工|转固|成立|设立|签署|签订|取得|开业|收购|投入使用|启用|交付|入账|到期|起息)", text[m["end"]:m["end"] + 8]))


def _two_periods(text: str, start: int, mention: Dict[str, Any], mentions: List[Dict[str, Any]], periods: Iterable[str]) -> Optional[Tuple[Dict[str, Any], Dict[str, Any]]]:
    """(the period written before a bracket, `mention` alone in that bracket) when both stand before the amount at `start`, the amount is outside the bracket, and they are
    different periods of the account: two periods written for one amount ("2024年末应收账款余额（2025年12月31日）为130.0万元"). The same rule on both sides: the rules hold such a
    sentence for a person (PERIOD_UNBOUND) and a reading does not choose between the two (reading_proofs). The third feedback on 126e613 (2026-12-21, T6): the period in the
    bracket was the one the amount was written under, so the sentence passed for the 2025 balance with 2024年末 written first."""
    shut = [b for b in _bracket_spans(text) if b[0] <= mention["start"] < b[1] and not b[0] <= start < b[1]]
    if not shut:
        return None
    b0 = shut[0][0]
    edge = max([0] + [sp["end"] for sp in text_amounts(text) if sp["end"] <= b0] + [i + 1 for i, ch in enumerate(text[:b0]) if ch in "。；;"])
    outside = [m for m in _admitted(text, start, [m for m in mentions if edge <= m["start"] and m["end"] <= b0])
               if not _BASE_CUE.search(text[max(0, m["start"] - 3):m["start"]])]
    mine = {p for p in periods if mention_matches(mention, p)}
    other = [m for m in outside if {p for p in periods if mention_matches(m, p)} - mine]
    return (other[-1], mention) if other else None


def _admitted(text: str, start: int, before: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """The mentions before the amount at `start` the rules take for a period it can be written under: every one that is not a date something happened on,
    or all of them when each is one."""
    shut = _bracket_spans(text)
    return [m for m in before if not _event_date(text, m, start, shut)] or before


_BASE_CUE = re.compile(r"(?:较|比|相比|相较|对比)\s*$")


def _change_base(text: str, start: int, mentions: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    """The period the amount at `start` is a change FROM, when the sentence writes one: the last period before it that follows 较/比/相比/相较/对比, with a word of a change
    (增加, 减少...) between it and the amount and no sentence end ("较2024年末增加30.0万元": the change that starts at 2024年末). _single_period sets such a period aside as the
    one an amount is written under, on the same words. The third feedback on 126e613 (2026-12-21, T4) holds the movement the amount matches to it, and a reading too
    (reading_proofs), which both left to the period the movement is written under: 较2025年末增加30.0万元 passed for the change from 2024 to 2025 because 2025年末 is one of its ends."""
    bases = [m for m in mentions if m["end"] <= start and _BASE_CUE.search(text[max(0, m["start"] - 3):m["start"]])
             and _has(text[m["end"]:start], _UP + _DOWN) and "。" not in text[m["end"]:start]]
    return bases[-1] if bases else None


def _movement_ends(item: Dict[str, Any]) -> Optional[Tuple[str, str]]:
    """(the period a movement starts in, the one it ends in); None for any other fact or derived figure."""
    periods = [str(p) for p in item.get("periods") or []]
    if (item.get("role") == "movement" or item.get("kind") == KIND_MOVEMENT) and len(periods) == 2 and periods[0] != periods[1]:
        return periods[0], periods[1]
    return None


def _single_period(text: str, start: int, end: int, mentions: List[Dict[str, Any]], before: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    """attached_period for an amount that is no member of a series (the rest of it, unchanged)."""
    # "较2025年末减少705.67万元": the period after 较 is what the change is measured from, not the period of an amount written
    # after the change word (client file, 2026-11-09: such amounts were refused as written under the wrong period)
    before = [m for m in before if not (re.search(r"(?:较|比|相比|相较|对比)\s*$", text[max(0, m["start"] - 3):m["start"]])
                                        and _has(text[m["end"]:start], _UP + _DOWN))]
    # "2026年1月分别为102.8万元和10.3万元，均自2024年3月起计提；同期物业管理费9.6万元": 同期 is the period the sentence is about, not a date named on
    # the way (2024年3月 is when the charge began). 9.6万元 was read under 2024年3月 and the one right sentence of a client deck was refused
    # WRONG_PERIOD, blocking it (2026-12-11). The period is the nearest one written that is not a date something began on (自…起, …以来); the first
    # version took the EARLIEST mention, which read "2024年度…，2025年度…，同期物业管理费103.2万元" under 2024 (a review of fc289d7). A period that names
    # its own 同期 ("2024年同期") and 上年同期 and the like are another period and are not this rule's.
    def _same_period(h: "re.Match[str]") -> bool:
        return (not any(m["end"] == h.start() for m in mentions)
                and not re.search(r"(?:上年|去年|上期|前期|上季度)$", text[max(0, h.start() - 4):h.start()]) and "。" not in text[h.end():start])

    # a date something happened on is no period the sentence reports (_event_date, _admitted)
    before = _admitted(text, start, before)
    if before and any(_same_period(h) for h in re.finditer(r"同期", text[:start])):
        # and a date something began on (自…起, …以来) is not the reporting period either
        reporting = [m for m in before if not (re.search(r"(?:自|从|自从)$", text[max(0, m["start"] - 2):m["start"]])
                                               or re.match(r"\s*(?:起|以来|开始|至今)", text[m["end"]:m["end"] + 3]))]
        return max(reporting or before, key=lambda m: m["end"]) if reporting else min(before, key=lambda m: m["start"])
    if before:
        return max(before, key=lambda m: m["end"])
    after = [m for m in mentions if m["start"] >= end and "。" not in text[end:m["start"]]]
    if not after:
        return None
    first = min(after, key=lambda m: m["start"])
    # "甲所22.36万元（含2025年审计费18.36万元…）": a period followed by an amount of its own, before the bracket or clause closes, is
    # that amount's period; it labels the earlier amount only when nothing else follows it ("余额130万元（2025年12月31日）")
    tail = re.split(r"[）)。；;]", text[first["end"]:], maxsplit=1)[0]
    if any(sp["start"] >= first["end"] and sp["start"] < first["end"] + len(tail) for sp in text_amounts(text)):
        return None
    return first


def mention_matches(mention: Dict[str, Any], period: str) -> bool:
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", str(period))
    if not m:
        return False
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if mention["kind"] == "date":
        return (mention["year"], mention["month"], mention["day"]) == (y, mo, d)
    if mention["kind"] == "month":
        return (mention["year"], mention["month"]) == (y, mo)
    return mention["year"] == y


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


_UP = ("增加", "增长", "上升", "提高", "上涨", "增至", "升至", "新增", "扩大", "增幅", "调增", "increase", "rose", "grew", "higher")
_DOWN = ("减少", "下降", "降低", "下滑", "减至", "降至", "缩减", "收窄", "降幅", "调减", "decrease", "fell", "declined", "lower")
_CHANGE_CUES = ("变动", "变化", "change")
_COMPOSITION_CUES = ("其中", "包括", "主要为", "主要是", "主要来自", "分别", "构成", "组成", "占比", "占总", "占该", "比重", "份额",
                     "of which", "including", "composed of", "share of")
_NEUTRAL_CHANGE = ("变动", "变化", "波动", "幅度", "changed by", "change of", "variation")
_NIL = ("无余额", "余额为零", "余额为0", "未发生", "首次形成", "首次产生", "首次出现", "为零", "nil", "first arose", "no balance")
# Why-language and forward-looking language. validator._CAUSAL_RE also lists 年化 and
# annualis -- right for flagging judgement in the legacy pipeline, wrong here, where an
# annualised figure is arithmetic with its own rules and must not be asked for a "cause".
_CAUSE_RE = re.compile(
    r"driven by|attributed to|due to|owing to|as a result|because|thanks to|resulted from|caused by|"
    r"由于|因为|主要系|主要由于|所致|导致|归因于|得益于|受[^，。；]{1,40}影响|系因|源于|源自|"
    r"以致|致使|使得|鉴于|(?<![原起])因(?![素此子])|since |on account of|result of", re.IGNORECASE)
# 预计净残值率 / 预计使用年限 and 预期信用损失 are the wording of an accounting policy, not a forecast: "房屋建筑物按直线法20年折旧，预计净残值率10%" cited the policy
# note and was still refused as an unsupported cause, because the note was in cites and not in cause_cites (a client deck, 2026-12-11)
_FORWARD_RE = re.compile(r"预计(?!净?残值|使用|可使用|受益|摊销|折旧|剩余|寿命|年限|负债|总成本|合同总成本|退货)|预期(?!信用)|有望|expected to|is expected|forecast", re.IGNORECASE)
#: "较上年末减少50.0万元，系正常摊销": a movement explained with a bare 系 is a cause like 主要系. Kept out of _CAUSE_RE, which
#: also finds the why-marker inside one clause for direction binding; this one spans the comma.
_MOVEMENT_CAUSE_RE = re.compile(r"(?:增加|减少|上升|下降|增长|下滑|回落|回升|变动)[^，。；]{0,24}[，,]\s*(?:主要)?系(?!统|列)")
#: the adjusted figure said to equal the book, or no adjustment said to exist
_ADJUSTMENT_DENIED_RE = re.compile(
    r"调整后[^，。；]{0,24}(?:与|和|同)[^，。；]{0,10}(?:账面|调整前|未经?调整|报表|管理层)[^，。；]{0,8}(?:一致|相同|相等|无差异|没有差异)|"
    r"(?:无|未作|未发现|不存在|没有)(?:需|须|任何)?(?:示意性|审计)?调整(?:事项)?(?![前后])")
#: an item put in a period range: "为应收2025年10-12月的水电费"
_ITEM_PERIOD_RE = re.compile(r"(?:为|系|均为|全部为|属于)\s*(?:应收|应付|预收|预付)?\s*(\d{4})年\s*(\d{1,2})(?:\s*[-－—至~]\s*(\d{1,2}))?\s*月(?:份)?\s*的?\s*([\u4e00-\u9fff]{2,4})")
#: a threshold in years on an ageing or a maturity: "账龄超1年", "到期时间为1年以上"
_TERM_SPAN_RE = re.compile(r"(账龄|到期(?:时间|期限|日)?|剩余期限|期限)\s*(?:为|在|均)?\s*(超过|超出|超|大于|多于|长于|小于|少于|短于|不足|未满|未超过)?"
                           r"\s*(一|二|两|三|1|2|3)\s*年\s*(以上|以内|以下|之内)?")
_YEARS = {"一": 1, "二": 2, "两": 2, "三": 3, "1": 1, "2": 2, "3": 3}
#: a sentence about the databook itself rather than the company: a hidden tab, a workpaper not updated
_WORKBOOK_META_RE = re.compile(r"隐藏(?:的)?(?:工作表|表|页)|(?:工作)?底稿未(?:及时)?更新|明细表未更新")
#: an adjustment given as the reason: "主要系管理层调整调增600.0万元所致"
_ALL_ONE_RE = re.compile(r"(?:均为|均系|全部为|全部是|全部系|全为|皆为|全部由|完全为|完全是)\s*(?P<what>[^，。；;,]{2,48})")
_ADJUSTED_BALANCE_RE = re.compile(r"调整后(?:的)?(?:余额|金额|账面(?:余额|价值)?|数)(?:为|是|达|约|共|合计)?[约共]?负?$"
                                  r"|adjusted\s+(?:closing\s+|net\s+)?(?:balance|amount|carrying\s+(?:amount|value))(?:\s+of\s+[^.,;\d]{1,30}?)?"
                                  r"(?:\s+(?:was|is|of|at|stood\s+at|amounted\s+to|totalled|totaled))?\s*(?:negative\s+|minus\s+|-\s*)?(?:CNY|RMB)?\s*$", re.IGNORECASE)
_ADJUSTMENT_CAUSE_RE = re.compile(r"(?P<why>主要系|主要因|主要由于|由于|系|因)[^，。；]{0,6}?(?:管理层|审计|示意性)?调整(?:调增|调减|增加|减少)?")
_MOVE_WORD_RE = re.compile(r"(?:增加|减少|上升|下降|增长|下滑)\s*(?:了|约)?\s*$")

#: what a reason clause may hold besides the name of a line and its figure: the words of a movement and of a balance
_DRIVER_FILLER = re.compile(r"新增|增加|增长|上升|上涨|减少|下降|下滑|降低|余额|金额|账面|本期|当期|期末|年末|较上年|较上期|所致|导致|合计|共计|约为?|为|了|的|万元|亿元|元|主要|其中|其|及|和|与|、|应付|应交|应收|预付|预收")
_BARE_SYSTEM_RE = re.compile(r"[，,]\s*(?:主要)?系(?![统列])")


def _line_names(label: str) -> set:
    """How a sentence may name a line of the tab: as written, its last part after "-", and without 应付/应交/应收/预付/预收 in front ("应付土地使用税"
    is written 土地使用税)."""
    return {label, label.split("-")[-1], re.sub(r"^(?:应付|应交|应收|预付|预收)", "", label.split("-")[-1])}


@lru_cache(maxsize=2048)
def _in_chinese(label: str) -> tuple:
    """What a line of an English tab is called in a Chinese sentence, from the glossary the deck's own tables use (pptx/localize.py): 'Deposits with
    banks' is 银行存款, 'Other monetary funds' 其他货币资金. A Chinese report over an English databook is the usual case, and 均为银行存款 over a tab
    whose lines are English was never compared with anything (the client deck of 2026-12-11 shipped it black). Words of two characters (其他, 合计,
    土地) are left out: too common to say which line a sentence means. Imported when needed: the glossary lives with the deck, not the verifier."""
    try:
        from ..pptx.localize import translate_label
        said = translate_label(label.split("-")[-1].strip(), True, None)
    except Exception:                                                  # noqa: BLE001 -- no glossary: the names as written, as before
        return ()
    return (said,) if said and said != label and len(said) >= 3 else ()


def _line_driver_only(text: str, contract: EvidenceContract, account: str, claim_periods: Iterable[str]) -> Optional[str]:
    """A sentence whose only reason is the movement of one of the account's own lines ("较上年末增加4.86万元，主要因预提成本新增4.9万元"):
    every reason clause names a line of the tab and writes only figures of that line (its balance in a period, or its change between
    two), and says nothing else. That is a statement of which line moved, which the databook shows, not a cause that a note must give.
    Returns the line named, or None. With 主要 the line's change must be at least half of the account's, as far as both are known.
    Before 2026-11-17 such a clause was refused as an unsupported cause; flash kept it through three repair rounds (a book of six)."""
    if _FORWARD_RE.search(text):
        return None
    marks = [m.end() for m in _CAUSE_RE.finditer(text)] + [m.end() for m in _BARE_SYSTEM_RE.finditer(text)]
    if not marks:
        return None
    lines: Dict[str, Dict[str, float]] = {}
    for f in contract.facts:
        if f["role"] == ROLE_COMPONENT and f.get("line") and f.get("value") is not None:
            lines.setdefault(_bare(f["line"]), {})[f["period"]] = f["value"]
    named: Optional[str] = None
    for at in marks:
        end = next((i for i in range(at, len(text)) if text[i] in "，,。；;"), len(text))
        clause = text[at:end]
        found = [lab for lab in lines if lab != account and any(len(n) >= 2 and n in clause for n in _line_names(lab))]
        # a clause may name several of the tab's lines, each with its figure: "主要系应付房产税106.6万元及土地使用税36.8万元" is the make-up of
        # the balance (refused as an unsupported cause, two accounts of a book in the app, 2026-12-07); a line inside another's name is the longer
        found = [lab for lab in found if not any(o != lab and lab in o for o in found)]
        if not found:
            return None
        spans = text_amounts(clause)
        if not spans:
            return None
        allowed = []
        for lab in found:
            series = lines[lab]
            ordered = sorted(series)
            allowed += [(abs(v), 0.0) for v in series.values()] + [(abs(b - a), 0.0) for a, b in zip((series[p] for p in ordered), (series[p] for p in ordered[1:]))]
        for sp in spans:
            if not any(abs(sp["value"] - v) <= sp["tolerance"] for v, _ in allowed):
                return None
        rest = clause
        for sp in sorted(spans, key=lambda x: -x["start"]):
            rest = rest[:sp["start"]] + rest[sp["end"]:]
        for n in sorted({x for lab in found for x in _line_names(lab)}, key=len, reverse=True):
            rest = rest.replace(n, "")
        if len(re.findall(r"[\u4e00-\u9fff]", _DRIVER_FILLER.sub("", rest))) > 1:
            return None
        if text[max(0, at - 4):at].find("主要") >= 0:
            periods = sorted(p for p in claim_periods if p in contract.periods)[-2:]
            if len(periods) == 2 and contract.total(periods[0]) is not None and contract.total(periods[1]) is not None:
                whole = contract.total(periods[1]) - contract.total(periods[0])
                part = sum(lines[lab].get(periods[1], 0.0) - lines[lab].get(periods[0], 0.0) for lab in found)
                if whole and abs(part) < 0.5 * abs(whole):
                    return None
        named = "、".join(found)
    return named



def _plain_number(written: str) -> Optional[float]:
    try:
        return float(re.sub(r"[,\s]", "", written).replace("−", "-").replace("－", "-"))
    except ValueError:
        return None


def _term_spans(text: str) -> set:
    """(ageing or maturity, more or less than, years) for each threshold a text states; one with no direction is skipped."""
    out = set()
    for m in _TERM_SPAN_RE.finditer(text or ""):
        word, tail = m.group(2) or "", m.group(4) or ""
        more = word in ("超过", "超出", "超", "大于", "多于", "长于") or (not word and tail == "以上")
        less = word in ("小于", "少于", "短于", "不足", "未满", "未超过") or (not word and tail in ("以内", "以下", "之内"))
        if more or less:
            out.add(("age" if m.group(1) == "账龄" else "due", ">" if more else "<", _YEARS[m.group(3)]))
    return out
_ANNUAL_WORD = ("年化", "annualis", "annualiz")
_FORECAST_WORD = ("预计全年", "全年预测", "全年预计", "预计全年度", "full-year forecast", "expected full-year", "forecast")
_ANNUAL_ANY = _ANNUAL_WORD + _FORECAST_WORD + ("全年", "full year", "full-year")
#: share of a cause sentence's content bigrams that must be in the notes it cites for it to read as the note's own statement
NOTE_FAITHFUL = 0.6

_GENERIC_LINE = re.compile(r"^(?:原值|净值|账面价值|账面净值|累计折旧|累计摊销|减值准备|坏账准备|直线法|合计|小计|总计|其他|其中|"
                           r"本金|利息|余额|期初|期末|本年增加|本年减少|本期增加|本期减少)$")
#: A line of one tab can be named like a verb ("计提", "转回", "摊销") and a sentence uses the word as the verb: "已按月计提" says how the company
#: books it, it does not quote the line, and refusing it for "names '计提' but cites none of its figures" refused a right sentence (2026-12-09, a
#: review of the last two blocked accounts of a client file). Skipped only when EVERY place the label stands in the text reads as a verb: after a
#: word that makes it one, or before a word that makes it a noun for a policy ("计提比例", "计提方法"). "其中计提50.0万元" quotes the line and is
#: still held to its figure, and a figure written after the verb is still checked against the facts by every other rule (AMOUNT_ELSEWHERE).
_VERB_LINE = frozenset({"计提", "转回", "转销", "核销", "摊销", "冲回", "结转", "偿还", "归还", "收回", "支付", "重分类"})
_VERB_BEFORE = re.compile(r"(?:新增|按月|按季|按年|按期|已经|已|拟|需要|需|应|将|未|尚未|继续|持续|分期|全额|足额|及时|如数|逐步|不再|重新|须|会|可|并)$")
_VERB_AFTER = re.compile(r"^(?:了|比例|政策|方法|标准|基础|率|情况|是否|完整|不足|充分)")


def _used_as_verb(text: str, label: str) -> bool:
    places = [m.start() for m in re.finditer(re.escape(label), text)]
    return bool(places) and all(
        _VERB_BEFORE.search(text[max(0, at - 6):at]) or _VERB_AFTER.match(text[at + len(label):at + len(label) + 4]) for at in places)


#: a point date written directly against a flow word ("2026年3月31日营业收入", "截至2026年3月31日的财务费用", "目标公司营业收入于2026年3月31日为…"): the flow has
#: no balance date. A period's end ("截至2026年3月31日止三个月", "2026年3月31日止期间") is followed by 止 and does not match, and neither does the END of a
#: range ("2026年1月1日至2026年3月31日的营业收入", "计提至2026年3月31日的费用": a date after 至 (but 截至 is not one) or 到), which is a period written out.
#: A range is a period whichever way it is written, so a date that opens one (followed by 至 / 到 / 起 or a dash) and a date that closes one (after a dash or
#: wave: "2026年1月1日-2026年3月31日营业收入", "营业收入在2026年1月1日至2026年3月31日期间") are not points either; the first fix knew only 至 and 到 before
#: the date and 止 after it, and a review of 2026-12-09 showed eight right wordings refused.
#: Not caught on purpose: "截至2026年3月31日，营业收入为…" with a comma, which is how a year-to-date figure is written and is often right (a first version
#: caught it, and flagged 80 generated sentences a book and a test's right sentences), and the same date with a word between it and the flow word
#: ("截至2026年3月31日目标公司营业收入"): any list of such words is a list of guesses, and a flow figure read as a balance is still caught by the checks of
#: its period and its figure.
_FLOW_WORD = r"(?:营业收入|营业成本|收入|成本|费用|利润|税金及附加)"
_RANGE_JOINER = r"[-—–－~～/]"
_FLOW_DATE = (
    # not the end of a range: after 至 (but 截至 is not one) or 到, or after a date and a dash, each with or without a space (a review of 2026-12-10: "2026年1月1日 - 2026年3月31日",
    # "2026-01-01/2026-03-31"). A dash after something that is no date ("营业收入—2026年3月31日营业收入") is no range.
    r"(?<!(?<!截)至)(?<!(?<!截)至\s)(?<!到)(?<!到\s)"
    r"(?<![\d日]" + _RANGE_JOINER + r")(?<![\d日]\s" + _RANGE_JOINER + r")(?<![\d日]" + _RANGE_JOINER + r"\s)(?<![\d日]\s" + _RANGE_JOINER + r"\s)"
    r"(?:\d{4}年\d{1,2}月\d{1,2}日|\d{4}-\d{2}-\d{2})"
    # not the start of one: a joiner and then another date, not any 至 / 到 ("到账", "至918.6万元" and "—即报告期末—" are no range)
    r"(?!止)(?!\s*(?:(?:起|开始)\s*(?:至|到)?|至|到|" + _RANGE_JOINER + r")\s*(?:\d{4}年|\d{4}-\d{2}|\d{1,2}月))")
_FLOW_AT_DATE = re.compile(_FLOW_DATE + r"\s*(?:的)?\s*" + _FLOW_WORD + "|" + _FLOW_WORD + r"\s*(?:于|在)\s*" + _FLOW_DATE)
_ADJUST_WORDS = ("调增", "调减")
_ORG = re.compile(r"[一-鿿A-Za-z（）()·]{2,40}?(?:股份有限公司|有限责任公司|有限公司|分公司|公司|银行|事务所|集团)")
_ORG_END = re.compile(r"(?:股份有限公司|有限责任公司|有限公司|分公司|公司|银行|事务所|集团)$")
_ORG_GENERIC = re.compile(r"^(?:目标|本|该|母|子|关联|项目|总|分|上市|贵|我|其|一家|两家|多家|各|上述|以上|该等)?(?:公司|银行|集团|事务所)$")
# "我方认为，该转回可能反映目标公司将……", "可能反映目标公司对主要承包商的依赖": the sentence's own words ending in a word for the
# target (or for a related party in general) read as one company name, refused NAME_NOT_IN_EVIDENCE (a client file 2026-12-04, and
# the acceptance run 2026-12-07, written as the adviser). A match that ends in such a word names no company.
_ORG_GENERIC_TAIL = re.compile(r"(?:目标|本|该|我|贵|上述|该等|关联|非关联)(?:公司|集团)$")


def _org_core(name: str) -> str:
    """A company name for comparison: no brackets or their contents, no spaces."""
    return re.sub(r"[（(][^）)]*[）)]|\s|[·*＊'‘’]", "", str(name or ""))


def names_not_in_evidence(text: str, contract: Any) -> List[str]:
    """Company, bank and firm names the sentence writes that the account's evidence (its lines, notes and tables, the related
    accounts' included) does not contain. A model wrote one insurer's name for the other insurer the tab names, and nothing
    checked a name (client file, 2026-11-09). A name is accepted when it is in the evidence, or a company name from the
    evidence is inside it (the sentence's own words run into the match: "其中应付甲公司")."""
    pool_text = " ".join([str(f.get("line") or "") for f in contract.facts] + [str(n.get("text") or "") for n in contract.notes]
                         + [str(f.get("table_title") or "") for f in contract.facts])
    pool = _org_core(pool_text)
    known = {_org_core(m.group(0)) for m in _ORG.finditer(pool_text)}
    known |= {_org_core(_bare(f.get("line"))) for f in contract.facts if _ORG_END.search(_bare(f.get("line")))}
    known = {k for k in known if len(k) >= 3 and not _ORG_GENERIC.match(k)}
    out = []
    for m in _ORG.finditer(str(text or "")):
        # the sentence's own words run into the match: "原值系支付给上海甲公司", "（含乙公司": cut at the last of them
        # "货币资金中银行存款为主要项目": 中 after an account word is the sentence's own, not the start of a bank's name
        raw = re.split(r"支付给|付给|支付|应付|应收|预付|预收|系|为|含|包括|其中|主要|向|对|与|和|及|给|自|由|于|在|的|、|，|,|（含|\(含|(?<=[金款产债入本用税益项])中",
                       m.group(0))[-1]
        name = _org_core(raw)
        if len(name) < 6 or _ORG_GENERIC.match(name) or _ORG_GENERIC_TAIL.search(name):
            continue
        if name in pool or any(k in name for k in known):
            continue
        out.append(raw)
    return out


_GENERIC = {"金额", "余额", "增加", "减少", "主要", "所致", "导致", "由于", "因为", "本期", "期末", "上升", "下降", "原因",
            "较上", "上年", "增长", "变动", "系因", "主要系", "其中", "包括", "合计", "公司", "款项", "万元", "亿元"}


_CURRENCY_WORDS = (("USD", re.compile(r"美元|美金|USD|US\$|(?<![A-Za-z])\$", re.I)), ("HKD", re.compile(r"港元|港币|HKD|HK\$", re.I)),
                   ("EUR", re.compile(r"欧元|EUR", re.I)))


def _currency_at(text: str, start: int, end: int) -> str:
    """The currency an amount at [start, end) is written in: a currency word inside it, right after it, or right before it."""
    # a currency word of the next or the last clause is not this amount's: "银行存款-人民币户1,820.3万元，美元户无余额" read the figure
    # as US dollars and found no cited fact for it (a book of the 2026-11-17 trials, refused three rounds running)
    before = re.split(r"[，,。；;、]", text[max(0, start - 4):start])[-1]
    after = re.split(r"[，,。；;、]", text[end:end + 4])[0]
    window = before + text[start:end] + after
    for code, pattern in _CURRENCY_WORDS:
        if pattern.search(window):
            return code
    # "198.87百万及12.35百万美元": two amounts of one clause that share the currency written after the last (not when the first is written in yuan itself)
    if not re.search(r"元|人民币|人民幣|RMB|CNY", text[max(0, start - 4):end], re.I):
        shared = re.match(r"\s*(?:及|和|与|以及|、)\s*[\d,.]+\s*(?:亿|万|千万|百万|million|billion)?\s*(美元|美金|港元|港币|欧元|USD|HKD|EUR)",
                          re.split(r"[。；;，,]", text[end:end + 40])[0], re.I)
        if shared:
            word = shared.group(1)
            return next(code for code, pattern in _CURRENCY_WORDS if pattern.search(word))
    return "CNY"


_NOTE_TAG = re.compile(r"「(?:(\d{1,2})M(\d{2})|(\d{4}))」")


def note_period(note: Dict[str, Any], periods: List[str]) -> Optional[str]:
    """The period a note's figures belong to: its own, or its tag ("「2025」", "「3M26」") when exactly one period matches."""
    if note.get("period"):
        return str(note["period"])
    m = _NOTE_TAG.search(str(note.get("text") or ""))
    if not m:
        return None
    if m.group(3):
        hits = [p for p in periods if p.startswith(m.group(3) + "-12")] or [p for p in periods if p.startswith(m.group(3))]
    else:
        month, year = int(m.group(1)), 2000 + int(m.group(2))
        hits = [p for p in periods if p.startswith(f"{year}-{month:02d}")]
    return hits[0] if len(hits) == 1 else None


def _significant_digits(written: str) -> int:
    """How many digits of a written figure say something: "198.87百万" 5, "300万" 1, "1,500万" 2, "200.00百万" 5, "0.125" 3. A figure of one or two digits meets
    another by chance. The zeros after a decimal point count (they are the precision it is written with); those of a whole number do not."""
    m = _WRITTEN_NUMBER.search(ascii_figures(str(written or "")))
    if not m:
        return 0
    digits = re.sub(r"\D", "", m.group(0))
    return len(digits.lstrip("0") if "." in m.group(0) else digits.strip("0"))


def currency_conflicts(contract: Any) -> List[Dict[str, Any]]:
    """Notes that write an amount in another currency (US dollars, Hong Kong dollars, euros) that is, to the rounding it is written with, a figure of the
    account's own table, which is in yuan: "未还本金约198.87百万美元" beside a table of 198,870 CNY'000. The same number cannot be both, so one of the two
    labels is wrong, and a sentence that quotes the note carries the mistake into the deck. Only a person can say which (the verifier holds the sentence to
    the note, and the note is the databook's own). Amounts under 100,000 yuan are not compared: a small number meets another by chance."""
    out: List[Dict[str, Any]] = []
    facts = [f for f in contract.facts if f.get("value") is not None]
    for note in contract.notes:
        seen = set()
        # A note that belongs to a period is compared with that period's facts: a loan limit of 300万美元 written for 2023 is no clash with an interest
        # payable of 3,000,000 yuan of 2025 (a review of 59763de).
        own = note_period(note, contract.periods)
        if own is None:
            # A tag the table has no period for ("「2022」历史授信额度") is history, and so is a year the note names that the table does not have; one
            # period named ("2024年授信额度为305.5万美元") is the note's period.
            tag = _NOTE_TAG.search(str(note.get("text") or ""))
            if tag and not any(p.startswith(str(2000 + int(tag.group(2))) if tag.group(2) else tag.group(3)) for p in contract.periods):
                continue
            said = period_mentions(str(note.get("text") or ""))
            if said and not any(mention_matches(m, p) for m in said for p in contract.periods):
                continue
            own = next((p for p in contract.periods if said and all(mention_matches(m, p) for m in said)), None)
        elif own not in contract.periods:
            continue
        pool = [f for f in facts if not own or not (f.get("period") or f.get("periods"))
                or own == f.get("period") or own in (f.get("periods") or [])]
        for amount in note_figures(note, contract.periods)["amounts"]:
            if amount["currency"] == "CNY" or abs(amount["value"]) < 100_000 or amount["written"] in seen or _significant_digits(amount["written"]) < 3:
                continue
            # (three digits that say something keep the rounding under half a percent of the figure: 1百万 had a half-ulp of 500,000 and met 1,490,000 yuan)
            tolerance = max(display_half_ulp(amount["written"]), 0.5)
            hit = next((f for f in pool if abs(abs(f["value"]) - abs(amount["value"])) <= tolerance), None)
            if hit is not None:
                seen.add(amount["written"])
                out.append({"note": note.get("ref"), "written": amount["written"], "currency": amount["currency"], "fact": hit.get("ref"),
                            "line": hit.get("line") or "", "period": hit.get("period") or ""})
    return out


def note_figures(note: Dict[str, Any], periods: List[str]) -> Dict[str, Any]:
    """What a note's text states: amounts (value, currency), percentages, dates. A number with no unit is read only where it is
    plainly yuan (below); a remark's cell values are read with the period they carry."""
    text = str(note.get("text") or "")
    own = note_period(note, periods)
    # a written sign is kept: "ADJ#4：-50.0万元" is a reduction (dropping it failed every adjustment written with its sign)
    amounts = [{"value": sp["value"] * (-1.0 if sp.get("sign") == "-" else 1.0), "currency": _currency_at(text, sp["start"], sp["end"]),
                "written": sp["written"], "period": own} for sp in text_amounts(text)]
    # "183,600+40,000元": the unit written once covers each figure of the list (a fee was refused as uncited, 2026-11-09)
    scale = {"元": 1.0, "千元": 1e3, "万元": 1e4, "亿元": 1e8}
    for m in re.finditer(r"((?:\d[\d,]*(?:\.\d+)?\s*[+＋、和及]\s*)+)(\d[\d,]*(?:\.\d+)?)\s*(亿元|万元|千元|元)", text):
        for figure in re.findall(r"\d[\d,]*(?:\.\d+)?", m.group(1)):
            amounts.append({"value": float(figure.replace(",", "")) * scale[m.group(3)], "currency": "CNY", "written": figure + m.group(3),
                            "period": own})
    # a remark's cell values carry their period ("2026-03-31: 1234567.0"): yuan, like the facts, and bound to that period
    for m in _REMARK_VALUE.finditer(text):
        if m.group(1) in periods:
            amounts.append({"value": float(m.group(3)), "currency": "CNY", "written": m.group(0), "period": m.group(1),
                            "annualised": bool(m.group(2))})
    # "2025审计费183600和2026Q1审计费40000": a whole number of five or more digits written straight after the words, with no
    # unit, is yuan like the facts (a fee was refused as uncited, 2026-11-09). A decimal ("1234.567...") is a cell value in some
    # other unit and is not read; nor is a figure followed by a unit or a count word.
    for m in re.finditer(r"(?:(?<=[\u4e00-\u9fff])|^)(\d{5,10})(?=$|[和及与、，,。；;）)\s])", text):
        if not re.fullmatch(r"(?:19|20)\d{2}", m.group(1)):
            amounts.append({"value": float(m.group(1)), "currency": "CNY", "written": m.group(1), "period": own})
    dates = [m for m in period_mentions(text) if m["kind"] in ("date", "month")]
    # "2026.3.21-3.31": a date written with dots (and the end of a range after it, in the same year)
    for m in re.finditer(r"(20\d{2})[.．/](\d{1,2})[.．/](\d{1,2})(?:\s*[-~～至到]\s*(\d{1,2})[.．/](\d{1,2}))?", text):
        year = int(m.group(1))
        dates.append({"kind": "date", "year": year, "month": int(m.group(2)), "day": int(m.group(3)), "text": m.group(0)})
        if m.group(4):
            dates.append({"kind": "date", "year": year, "month": int(m.group(4)), "day": int(m.group(5)), "text": m.group(0)})
    signs = {w["sign"] for w in direction_words(text)} | {1 if sp.get("sign") == "+" else -1 for sp in text_amounts(text) if sp.get("sign")}
    return {"amounts": amounts, "percents": [abs(sp["value"]) for sp in text_percents(text) if not sp["points"]],
            "dates": dates, "period": own,
            "years": {int(y) for y in re.findall(r"(?<!\d)(20\d{2})(?!\d)", text)}, "signs": signs}


_REMARK_VALUE = re.compile(r"(\d{4}-\d{2}-\d{2})( annualised)?:\s*(-?\d+(?:\.\d+)?)")


_INTERNAL_TERMS = re.compile(r"[（(]\s*[FDN]\d{1,4}(?:\s*[,，、]\s*[FDN]\d{1,4})*\s*[)）]|(?<![A-Za-z])[FDN]\d{1,4}(?![\d])|authority_adjusted|"
                             r"raw_schedule|detail_basis|explain_with_detail|describe_total|(?<![A-Za-z])financials口径")


_LINE_ROLES = (ROLE_COMPONENT, ROLE_SUPPORT)


def _bare(label: Any) -> str:
    # an Excel text prefix ("'*甲公司…") is not part of the name: kept, a sentence naming that tenant was refused as citing
    # none of its figures (client file, 2026-11-09)
    return str(label or "").lstrip("'‘’`*＊ ").strip()


def _has(text: str, words: Iterable[str]) -> bool:
    low = str(text or "").lower()
    return any(w.lower() in low for w in words)


def _bigrams(text: str) -> set:
    out = set()
    for run in re.findall(r"[一-鿿]+", str(text or "")):
        out.update(run[i:i + 2] for i in range(len(run) - 1))
    for word in re.findall(r"[A-Za-z]{4,}", str(text or "")):
        out.add(word.lower())
    return {b for b in out if b not in _GENERIC}


# ---------------------------------------------------------------------------
# Claims and verdicts
# ---------------------------------------------------------------------------

CLAIM_KINDS = ("amount", "movement", "composition", "share", "difference", "annualized", "cause", "descriptive")


@dataclass
class ClaimFinding:
    code: str
    dimension: str
    severity: str          # "failed" | "info"
    message: str
    #: for a failed finding: "contradicts" (a fact of the workbook says otherwise) or "unsupported" (nothing in the workbook backs it, or the
    #: sentence is wrong in form). Read by to_legacy_result under agent.harness "grade"; otherwise it decides nothing.
    grade: str = ""

    def to_dict(self) -> Dict[str, str]:
        return dict(self.__dict__)


def _flag(value: Any) -> bool:
    """A declared flag is true only when it says so. bool("false") is True, which would let a model switch a
    waiver on by writing the word that means off."""
    if isinstance(value, (bool, int, float)):
        return bool(value) and value == 1
    return str(value or "").strip().lower() in ("true", "yes", "y", "1")


def normalize_claim(raw: Dict[str, Any], default_account: str = "", index: int = 0) -> Dict[str, Any]:
    """The claim as the verifier reads it. `kind`, `inference` and `cross_account` are declarations by whoever wrote
    the sentence. `kind` is kept for display and decides no check: which checks a sentence needs follows from what
    its text asserts and what it cites. `inference` waives exactly one thing (a cause with no note behind it, and a
    linear annualisation worded as a forecast); never a figure, period, unit or sign. `cross_account` cannot make
    another account's figure this account's."""
    kind = str(raw.get("kind") or "amount").strip().lower()
    return {
        "id": str(raw.get("id") or f"c{index + 1}"),
        "account": str(raw.get("account") or default_account),
        "kind": kind if kind in CLAIM_KINDS else "amount",
        "text": str(raw.get("text") or "").strip(),
        "periods": [str(p) for p in (raw.get("periods") or [])],
        "cites": [str(c) for c in (raw.get("cites") or [])],
        "cause_cites": [str(c) for c in (raw.get("cause_cites") or [])],
        "inference": _flag(raw.get("inference")),
        "cross_account": _flag(raw.get("cross_account")),
        "source_version": raw.get("source_version"),
        "judged": raw.get("judged") if isinstance(raw.get("judged"), dict) else None,
    }


def _lookup(ref: str, contracts: Dict[str, EvidenceContract], account: str) -> Tuple[Optional[Dict[str, Any]], Optional[EvidenceContract]]:
    own = contracts.get(account)
    if own is not None:
        hit = own.fact(ref)
        if hit is not None:
            return hit, own
    for contract in contracts.values():
        hit = contract.fact(ref)
        if hit is not None:
            return hit, contract
    return None, None


def attached_label(text: str, start: int, labels: List[str], reach: int = 40) -> Optional[str]:
    """The line name an amount at `start` is attached to: the label ending nearest before it
    (the longest, where a short name sits inside a long one: 工程款 / 电力水力工程款), with no
    other figure in between and at most `reach` characters between the name and the figure. The
    name's own length does not count, and neither do blanks, so a period written between them
    ("Provision for bad and doubtful debts占比由2025年12月31日的88.9%") costs nothing.
    None when the amount is not written against a line."""
    before = text[:start]
    best: Optional[Tuple[int, int, str]] = None
    for label in labels:
        position = before.rfind(label)
        if position < 0 or len(before[position + len(label):].replace(" ", "")) > reach:
            continue
        candidate = (position + len(label), len(label), label)
        if best is None or candidate[:2] > best[:2]:
            best = candidate
    if best is None or re.search(r"\d", before[best[0]:]):
        return None
    return best[2]


def mask_mentions(text: str, mentions: List[Dict[str, Any]]) -> str:
    """The text with each period mention blanked (same width), so a line name and the figure after it
    stay adjacent when a period is written between them: 甲公司2025年末占比53.8%."""
    chars = list(text)
    for m in mentions:
        for i in range(m["start"], min(m["end"], len(chars))):
            chars[i] = " "
    return "".join(chars)


_SHARE_CUES = ("占比", "比重", "份额", "占总", "占该", "占", "比例", "构成", "share of", "% of")
_CHANGE_CUES = ("增幅", "增长", "增加", "上升", "涨幅", "下降", "降幅", "减少", "下滑", "变动", "同比", "环比", "变化", "降低",
                "growth", "increase", "decrease", "decline")


def percent_cue(text: str, start: int, window: int = 24) -> Optional[str]:
    """'share' or 'change': the kind of ratio the words just before a percentage say it is, or None.
    A direction word that leads into a level ("下降至53.8%") says where the ratio ended up, not that
    the figure is a rate of change, so it is not a cue."""
    before = text[max(0, start - window):start].lower()
    last, kind = -1, None
    for cues, name in ((_SHARE_CUES, "share"), (_CHANGE_CUES, "change")):
        for cue in cues:
            for m in re.finditer(re.escape(cue), before):
                if name == "change" and before[m.end():m.end() + 1] in ("至", "到", "达"):
                    continue
                if m.end() > last:
                    last, kind = m.end(), name
    return kind


def _consecutive_pairs(facts: List[Dict[str, Any]]) -> List[Tuple[Dict[str, Any], Dict[str, Any]]]:
    """(earlier, later) for cited facts of the same line and basis in different periods."""
    groups: Dict[Tuple[str, str, str], List[Dict[str, Any]]] = {}
    for f in facts:
        groups.setdefault((f["role"], f["line"], f["basis"]), []).append(f)
    pairs = []
    for group in groups.values():
        ordered = sorted(group, key=lambda g: g["period"])
        pairs.extend((a, b) for a, b in zip(ordered, ordered[1:]) if a["period"] != b["period"])
    return pairs


def names_of(candidate: Dict[str, Any]) -> str:
    return {"share": "share", "points": "difference of the two shares", "ratio": "ratio the table states"}.get(candidate["kind"], "change")


def share_movements(derived: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """For each line, the change in its share between consecutive cited periods:
    {line, value (fraction of the total, signed), periods, ref}."""
    by_line: Dict[str, List[Dict[str, Any]]] = {}
    for d in derived:
        if d.get("kind") in (KIND_SHARE, KIND_RATIO) and d.get("pct") is not None and d.get("line"):
            by_line.setdefault(d["line"], []).append(d)
    out = []
    for line, group in by_line.items():
        ordered = sorted(group, key=lambda g: g["period"])
        out.extend({"line": line, "value": b["pct"] - a["pct"], "periods": [a["period"], b["period"]],
                    "ref": f"points({a['ref']},{b['ref']})",
                    # a deduction line (a provision) has a negative share; written without a sign, "升至" is about its size
                    "magnitude": (abs(b["pct"]) - abs(a["pct"])) if a["pct"] < 0 and b["pct"] < 0 else b["pct"] - a["pct"]}
                   for a, b in zip(ordered, ordered[1:]) if a["period"] != b["period"])
    return out


def _fmt(value: Optional[float]) -> str:
    return "n/a" if value is None else f"{value:,.2f}"


_DIRECTION_WORDS = {**{w.lower(): 1 for w in _UP}, **{w.lower(): -1 for w in _DOWN}}
_DIRECTION_RE = re.compile("|".join(re.escape(w) for w in sorted(_DIRECTION_WORDS, key=len, reverse=True)), re.IGNORECASE)
_CLAUSE_BREAK = re.compile(r"[，；。;\n]|,(?!\d)")
_SHARE_SUBJECT = ("占比", "比重", "份额", "占总", "占该", "比例", "构成", "share")
_AMOUNT_SUBJECT = ("金额", "余额", "账面", "本金", "总额", "规模", "合计", "balance", "amount")
_BACKWARD_RE = re.compile(
    r"driven by|attributed to|due to|owing to|because|thanks to|resulted from|caused by|on account of|result of|since |"
    r"由于|因为|主要系|归因于|得益于|受[^，。；]{1,12}影响|系因|源于|源自|鉴于|随着|伴随|(?<![原起])因(?![素此子])", re.IGNORECASE)
_FORWARD_RE_CAUSE = re.compile(r"所致|导致|致使|使得|以致|resulted in|led to|leading to", re.IGNORECASE)
_CONSEQUENCE = re.compile(r"而|从而")
_FIGURE_TAIL = r"\s*(?:了|约|近|超过?|达到?|至|为)?\s*[-+−－]?\d[\d,]*(?:\.\d+)?\s*"


def direction_words(text: str) -> List[Dict[str, Any]]:
    """Every direction word in the sentence: {start, end, sign (+1 rise / -1 fall), word}."""
    # "无新增投入", "未增加": a negated direction word says nothing moved (a sentence saying capital had no new contribution was
    # refused as claiming an increase, 2026-11-09 review)
    # "同期新增租赁面积仅53,975平方米": a word whose first number is an area or a count speaks of that, not of an amount (a right sentence on a
    # revenue fall was marked DIRECTION_UNBOUND for this 新增, a book in the app, 2026-12-07)
    return [{"start": m.start(), "end": m.end(), "sign": _DIRECTION_WORDS[m.group(0).lower()], "word": m.group(0)}
            for m in _DIRECTION_RE.finditer(text) if not re.search(r"(?:无|未|没有|并无|尚无|不)\s*$", text[max(0, m.start() - 3):m.start()])
            and not _COUNT_AFTER.match(text[m.end():])]


#: Words that speak of the SIZE of something, not of where its figure sits on the number line. Beside a balance below zero the two move apart: a
#: deficit of -7,067.7 against -6,362.1 is 扩大 (the figure fell by 705.6) and 收窄 is the figure rising. The prompt teaches "累计亏损X万元，较上年末
#: 扩大Y万元" (BUYSIDE_RULES 13) and the verifier read 扩大 as a rise of the figure, refusing it as SIGN_ERROR while the wording the rule forbids (减少)
#: passed (2026-12-09). The first fix turned the word when the sentence said 亏损 before it; a review the same day showed a sentence that says
#: 亏损 of the company and 扩大 of its revenue turned wrongly, and 亏损 written after the word not at all. The words of the sentence cannot say what
#: the word is about; the cited figures can: a movement whose two ends are both below zero is read by its size (`magnitude`), any other by its figure.
_SIZE_WORDS = {"扩大", "收窄"}


def _size_change(before: Optional[float], after: Optional[float], value: float) -> float:
    """The movement of a quantity's size. When either end is below zero the size is the deficit (what lies below zero): both ends below it, |after| - |before|;
    a balance that went from 100 to -500, or from nothing to -704, has a deficit that grew (a review of 2026-12-10: the first version read only the case
    of both ends below zero, so "亏损扩大" of a balance that turned negative was refused as SIGN_ERROR and "亏损收窄" of it passed). Both ends at or above
    zero: the movement itself."""
    if before is not None and after is not None and (before < 0 or after < 0):
        return max(-after, 0.0) - max(-before, 0.0)
    return value


_COUNT_AFTER = re.compile(r"[^，,。；;\d%元]{0,12}?\d[\d,]*(?:\.\d+)?\s*(?:平方米|平米|㎡|亩|家|户|人|名|间|套|台|辆|吨|笔|份|张|个(?!百分点))")


def _clause_of(text: str, pos: int) -> Tuple[int, int]:
    start = max((m.end() for m in _CLAUSE_BREAK.finditer(text, 0, pos)), default=0)
    end = _CLAUSE_BREAK.search(text, pos)
    return start, (end.start() if end else len(text))


def _on_cause_side(text: str, word: Dict[str, Any], c_start: int, c_end: int) -> bool:
    """The word describes a cause: it follows a why-marker with no 而 in between, sits inside 受…影响,
    or precedes a 所致 / 导致 marker in the same clause."""
    clause = text[c_start:c_end]
    for m in _BACKWARD_RE.finditer(clause):
        m_start, m_end = c_start + m.start(), c_start + m.end()
        if m_start <= word["start"] < m_end:
            return True
        if m_end <= word["start"] and not _CONSEQUENCE.search(text[m_end:word["start"]]):
            return True
    return any(c_start + m.start() >= word["end"] for m in _FORWARD_RE_CAUSE.finditer(clause))


def _subject_of(text: str, word: Dict[str, Any], lead_from: int, c_end: int,
                percent_kinds: List[Tuple[int, str]]) -> Optional[str]:
    """'share' / 'amount' / None: the quantity the word describes. The nearest cue before it, after the
    previous direction word ("金额增加但占比下降": 占比 goes with 下降); else the figure that follows it,
    and a percentage that follows is the quantity the percent check bound it to ("2025年末降至53.8%" is
    the share when 53.8% is the share, and a growth rate of the amount when it is a growth rate)."""
    low = text.lower()
    lead = low[lead_from:word["start"]]
    best: Tuple[int, Optional[str]] = (-1, None)
    for cues, name in ((_SHARE_SUBJECT, "share"), (_AMOUNT_SUBJECT, "amount")):
        for cue in cues:
            at = lead.rfind(cue)
            if at >= 0 and at + len(cue) > best[0]:
                best = (at + len(cue), name)
    if best[1]:
        return best[1]
    tail = low[word["end"]:c_end][:16]
    if re.match(_FIGURE_TAIL + r"(?:个?百分点|\s*(?:percentage\s+points?|ppts?)\b)", tail):
        return "share"
    if re.match(_FIGURE_TAIL + r"(?:亿|百万|千万|万|千)?元", tail):
        return "amount"
    if re.match(_FIGURE_TAIL + r"[%％]", tail):
        figure = next((kind for start, kind in sorted(percent_kinds) if start >= word["end"]), "change")
        return "share" if figure in ("share", "points", "ratio") else "amount"
    return None


def _pick(truths: List[Dict[str, Any]], line: str) -> List[Dict[str, Any]]:
    """The truths for the line the clause names; with no line named, the account's own (total) first."""
    if line:
        return [t for t in truths if t["line"] == line]
    return [t for t in truths if not t["line"]] or list(truths)


def _sign(value: float) -> int:
    return (value > 1e-9) - (value < -1e-9)


def _name_on_cause_side(text: str, start: int, end: int) -> bool:
    c_start, c_end = _clause_of(text, start)
    return _on_cause_side(text, {"start": start, "end": end}, c_start, c_end)


def _placement_uncertain(text: str, w: Dict[str, Any], c_start: int, c_end: int) -> bool:
    """A word with no quantity of its own, whose side of a cause cannot be told: it comes after 导致 / 致使
    ("…导致坏账风险上升": the account, or a further effect?), or it sits in a clause after one that gave a
    reason ("主要系A，B": B may carry on the list of reasons)."""
    clause = text[c_start:c_end]
    if any(c_start + m.end() <= w["start"] for m in _FORWARD_RE_CAUSE.finditer(clause)):
        return True
    if _BACKWARD_RE.search(clause):
        return False
    start = c_start
    while start > 0 and text[start - 1] not in "。\n":
        prev_start, prev_end = _clause_of(text, start - 1)
        if _BACKWARD_RE.search(text[prev_start:prev_end]):
            return True
        start = prev_start
    return False


def _adjustment_words_bound(text: str, bound: List[Tuple[Dict[str, Any], Dict[str, Any]]]) -> set:
    """The signs a sentence's 调增/调减 are backed by when EVERY such word sits on an amount the sentence names by its line and that line's own figure has that sign:
    "调减固定资产账面价值116元，调减长期待摊费用96.2万元" on two lines of the table that are -116 yuan and -962,000 yuan. Each word is read with the amount after it, up to the next
    comma, full stop or direction word; the line must be named between the word and the amount or just before the word; one word that sits on nothing, or on a line of
    the other sign, and the set is empty (the sentence is checked as it was). `bound` is (amount span, the fact it was matched to)."""
    words = list(re.finditer("|".join(_ADJUST_WORDS), text))
    if not words:
        return set()
    out = set()
    for k, m in enumerate(words):
        cut = re.search(r"[，,；;。]", text[m.end():])
        stop = m.end() + cut.start() if cut else len(text)
        if k + 1 < len(words):
            stop = min(stop, words[k + 1].start())
        hit = next(((sp, src) for sp, src in sorted(bound, key=lambda b: b[0]["start"]) if m.end() <= sp["start"] < stop and src.get("value") is not None), None)
        want = 1 if m.group(0) == "调增" else -1
        if hit is None or _sign(hit[1]["value"]) != want:
            return set()
        core = re.sub(r"^(?:调增|调减)", "", _bare(hit[1].get("line")))
        if len(core) < 2 or core not in text[max(0, m.start() - len(core) - 1):hit[0]["end"]]:
            return set()
        out.add(want)
    return out


def _mask_adjustment_names(text: str, labels: Iterable[Any]) -> str:
    """The sentence with the 调增/调减 that begin the name of a line of the table written out as that name masked ("〇〇"), so they are read as the name they are. The NAV of a
    real databook has lines called 调减固定资产账面价值 and 调减长期待摊费用, and a sentence that only lists the considerations by name ("包括目标物业的溢价、调减固定资产账面价值、
    调减长期待摊费用") was refused DIRECTION_UNSUPPORTED: no movement backs a direction that is only in a name (company machine, 2026-12-15). A word that is not the start of a
    line's own name stays: 调增固定资产账面价值, where the line is called 调减固定资产账面价值, is a claim and is checked as before. The amount is checked by its own rule."""
    out = text
    for label in sorted({_bare(x) for x in labels if x}, key=len, reverse=True):
        lead = re.match(r"调增|调减", label)
        if not lead or len(label) - len(lead.group(0)) < 2:
            continue
        for found in re.finditer(re.escape(label), out):
            out = out[:found.start()] + "〇" * len(lead.group(0)) + out[found.start() + len(lead.group(0)):]
    return out


def verify_directions(text: str, line_names: List[str], amount_truths: List[Dict[str, Any]],
                      share_truths: List[Dict[str, Any]],
                      percent_kinds: Optional[List[Tuple[int, str]]] = None,
                      note_signs: Optional[set] = None, counter_accounts: Iterable[str] = ()) -> List[Tuple[str, str, str, str]]:
    """[(severity, code, dimension, message)] for the direction words of one sentence.

    The result clause and the cause clause are read apart. A word in the result clause is a statement about the
    account and must be backed: against the amount's or the share's own sign, for the line the clause names. A word
    in the cause clause is a reason, which the cause check owns, unless it names a line and a quantity the
    citations can test ("主要系甲公司余额增加所致"), in which case it must agree with them. A word with no quantity of
    its own is compared with every cited reading; when the readings differ, or the word cannot be placed on one side
    of a cause, a person decides. Nothing here looks at what the author called the claim."""
    out: List[Tuple[str, str, str, str]] = []
    infos: List[Dict[str, Any]] = []
    words = direction_words(text)
    for w in words:
        c_start, c_end = _clause_of(text, w["start"])
        before = [x for x in words if x["end"] <= w["start"] and x["start"] >= c_start]
        lead_from = max([c_start] + [x["end"] for x in before])
        # a line named on the far side of a why-marker is part of the cause ("甲公司回款增加导致余额下降"),
        # not the line the effect is about
        reasons = [c_start + m.end() for m in _CAUSE_RE.finditer(text[c_start:w["start"]])]
        if reasons:                                  # "因甲公司回款增加而余额下降": the effect starts after 而
            reasons += [c_start + m.end() for m in _CONSEQUENCE.finditer(text[c_start:w["start"]]) if c_start + m.end() > reasons[0]]
        label_from = max([c_start] + reasons)
        lead_labels = [(text.rfind(lab, max(lead_from, label_from), w["start"]) + len(lab), len(lab), lab) for lab in line_names
                       if text.rfind(lab, max(lead_from, label_from), w["start"]) >= 0]
        clause_labels = [(text.rfind(lab, label_from, w["start"]) + len(lab), len(lab), lab) for lab in line_names
                         if text.rfind(lab, label_from, w["start"]) >= 0]
        found = max(lead_labels or clause_labels, default=None)
        subject = _subject_of(text, w, lead_from, c_end, percent_kinds or [])
        cause = _on_cause_side(text, w, c_start, c_end)
        infos.append({"w": w, "line": found[2] if found else "", "subject": subject, "cause": cause,
                      "uncertain": (not subject and not cause and _placement_uncertain(text, w, c_start, c_end))})

    def word_text(w):
        return ("an increase" if w["sign"] > 0 else "a decrease") + f" ('{w['word']}')"

    def verdict_of(signs):
        return "an increase" if signs == {1} else ("a decrease" if signs == {-1} else "no change")

    spans = text_amounts(text)
    mentions = period_mentions(text)

    def by_written_amount(w: Dict[str, Any], truths: List[Dict[str, Any]]) -> Optional[set]:
        """The sign a direction word is bound to by the amounts written beside it, when several cited movements disagree:
        the movement written right after it ("2024年度减少13.8万元，2025年度增加6.7万元"), the one written just before a
        percentage word ("减少20.0万元，降幅50.0%"), or from-to figures ("由2.00亿元增加至2.50亿元"). Refused before as
        unbound: a sentence listing a total's movements over several periods (client file, 2026-11-09)."""
        gap = re.match(r"[\s了约为额度幅至到]{0,3}", text[w["end"]:])
        after = next((sp for sp in spans if w["end"] <= sp["start"] <= w["end"] + (gap.end() if gap else 0)), None)
        if after is not None:
            tied = [t for t in truths if abs(abs(t["value"]) - after["value"]) <= after["tolerance"]]
            hit = {_sign(t["value"]) for t in tied}
            if len(hit) > 1:
                # a balance that went up by an amount and came back down by the same one: two movements of one size and opposite
                # signs. The periods written between the amount before and this one tell which is meant ("2024年较2023年增加2.4万元，
                # 2025年较2024年减少2.4万元"); before 2026-11-17 this was refused as unbound on four of six real books.
                start = max([sp["end"] for sp in spans if sp["end"] <= after["start"]] + [0])
                written = [m for m in mentions if m["start"] >= start and m["end"] <= after["start"]]
                score = {id(t): sum(any(mention_matches(m, p) for m in written) for p in t.get("periods") or []) for t in tied}
                best = max(score.values(), default=0)
                narrowed = [t for t in tied if score[id(t)] == best] if best else tied
                if len({_sign(t["value"]) for t in narrowed}) == 1:
                    hit = {_sign(narrowed[0]["value"])}
            if hit:
                return hit
            before = [sp for sp in spans if sp["end"] <= w["start"] and w["start"] - sp["end"] <= 16]
            if text[w["end"]:w["end"] + 2].lstrip()[:1] in ("至", "到") and before:
                return {_sign(after["value"] - before[-1]["value"])}
        if text[w["end"]:w["end"] + 4].lstrip()[:1].isdigit() or re.match(r"\s*[为约]?\s*-?\d[\d.,]*\s*%", text[w["end"]:]):
            before = [sp for sp in spans if sp["end"] <= w["start"] and w["start"] - sp["end"] <= 6]
            if before:
                hit = {_sign(t["value"]) for t in truths if abs(abs(t["value"]) - before[-1]["value"]) <= before[-1]["tolerance"]}
                if hit:
                    return hit
        # no movement written beside it: the periods written before it in its own clause, the comma's first and then the sentence's
        # ("2024年度营业收入2,364.6万元，较2023年度3,692.1万元下降35.96%…；2025年度回升至2,779.2万元，增长17.54%" names a balance and a
        # percentage, never a movement; a right sentence of a book in the app was refused as unbound on all three words, 2026-12-07)
        for stop in (r"[，,。；;]", r"[。；;]"):
            start = max([m.end() for m in re.finditer(stop, text[:w["start"]])] + [0])
            written = [m for m in mentions if m["start"] >= start and m["end"] <= w["start"]]
            score = {id(t): sum(any(mention_matches(m, p) for m in written) for p in t.get("periods") or []) for t in truths}
            best = max(score.values(), default=0)
            narrowed = [t for t in truths if score[id(t)] == best]
            if best and len({_sign(t["value"]) for t in narrowed}) == 1:
                return {_sign(narrowed[0]["value"])}
        return None

    def readings(w: Dict[str, Any], truths: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """扩大 / 收窄 speak of the size of the quantity: the cited movements as they move its size (see _SIZE_WORDS)."""
        if w["word"] in _SIZE_WORDS:
            return [{**t, "value": t["magnitude"]} if t.get("magnitude") is not None else t for t in truths]
        return truths

    seen_unsupported = set()
    adjusted = set()
    for i in infos:
        w = i["w"]
        if w["word"] in _ADJUST_WORDS and any(name in text[max(0, w["start"] - 12):w["end"] + 12] for name in counter_accounts):
            # "调增一年内到期的非流动负债，相应调减长期借款": the word is the other account's side of the entry (a needless red
            # mark on the client file, 2026-11-09); that account's paragraph carries its own direction
            adjusted.add(id(i))
            continue
        if w["word"] in _ADJUST_WORDS and note_signs and not i["cause"]:
            # an adjustment's direction is the cited note's (each bridge entry says 调增 or 调减 for this account), not a
            # movement's: "调减" beside a movement of the other sign was refused as unbound (2026-11-09)
            adjusted.add(id(i))
            if w["sign"] not in note_signs:
                out.append(("failed", "SIGN_ERROR", "arithmetic",
                            f"{word_text(w)}, but the cited adjustment note says the opposite for this account"))
    for i in infos:
        w, subject, line = i["w"], i["subject"], i["line"]
        if not subject or id(i) in adjusted:
            continue
        truths = readings(w, _pick(share_truths if subject == "share" else amount_truths, line))
        signs = {_sign(t["value"]) for t in truths}
        if len(signs) > 1 and subject != "share":
            signs = by_written_amount(w, truths) or signs
        if i["cause"]:
            if line and len(signs) == 1 and signs != {w["sign"]}:
                out.append(("failed", "SIGN_ERROR", "arithmetic",
                            f"the cause clause says {word_text(w)} of the {subject} of {line}; the cited figures show {verdict_of(signs)}"))
            continue
        if not truths and note_signs and w["sign"] in note_signs:
            continue                                 # the cited note states this direction (its own words, or the adjustment's sign)
        if not truths:
            if (subject, line) not in seen_unsupported:
                seen_unsupported.add((subject, line))
                out.append(("failed", "DIRECTION_UNSUPPORTED", "arithmetic",
                            f"{word_text(w)} of the {subject}{' of ' + line if line else ''} is stated, but "
                            + ("no pair of cited shares" if subject == "share" else "no cited movement") + " backs it"
                            + ("; a movement of another quantity does not stand in for it" if (amount_truths or share_truths) else "")))
        elif len(signs) > 1:
            out.append(("review", "DIRECTION_UNBOUND", "binding",
                        f"{word_text(w)} of the {subject} could mean more than one cited line, and they do not move the same way; "
                        "name the line"))
        elif signs != {w["sign"]}:
            out.append(("failed", "SIGN_ERROR", "arithmetic",
                        f"the text says {word_text(w)} of the {subject}{' of ' + line if line else ''}; the cited figures show {verdict_of(signs)}"))

    result_words = [i for i in infos if not i["cause"]]
    seen_loose = set()
    for i in result_words:
        w, line = i["w"], i["line"]
        if i["subject"] or id(i) in adjusted:
            continue
        truths = readings(w, _pick(amount_truths, line) + [t for t in share_truths if not line or t["line"] == line])
        signs = {_sign(t["value"]) for t in truths}
        others = [o for o in result_words if o is not i and o["w"]["sign"] != w["sign"]]
        if len(signs) > 1:
            bound = by_written_amount(w, readings(w, _pick(amount_truths, line)))
            if bound:                                # the written amount says which movement: a mismatch is a sign error
                signs, others = bound, []
        if not truths and note_signs and w["sign"] in note_signs:
            continue
        if not truths:
            if i["uncertain"]:
                out.append(("review", "DIRECTION_UNBOUND", "binding",
                            f"{word_text(w)} cannot be placed on the account or on a cause, and nothing cited backs it"))
            elif "unsupported" not in seen_loose:
                seen_loose.add("unsupported")
                out.append(("failed", "DIRECTION_UNSUPPORTED", "arithmetic",
                            f"{word_text(w)} is stated and no cited movement or pair of shares backs it"))
        elif len(signs) > 1:
            out.append(("review", "DIRECTION_UNBOUND", "binding",
                        f"{word_text(w)} could mean the amount or the share, and they do not move the same way; "
                        "say which one the sentence describes"))
        elif signs != {w["sign"]}:
            if i["uncertain"] or others:
                out.append(("review", "DIRECTION_UNBOUND", "binding",
                            f"{word_text(w)} disagrees with the cited figures ({verdict_of(signs)}), but the sentence also says the "
                            "opposite elsewhere or the word sits beside a cause: it cannot be told whether it describes the account"))
            else:
                out.append(("failed", "SIGN_ERROR", "arithmetic",
                            f"the text says {word_text(w)}{' of ' + line if line else ''}; the cited figures show {verdict_of(signs)}"))
    return out


#: A sentence that says the lines it quotes are the tab's, before the audit adjustments, has stated their basis.
_BEFORE_ADJUSTMENT = ("调整前", "未经调整", "未调整", "未含审计调整", "未包含审计调整", "不含审计调整", "未计入审计调整",
                      "before adjustment", "before audit adjustment", "unadjusted")


def _tab_detail_total(contract: EvidenceContract, period: str) -> Optional[float]:
    """The tab's own total for the period when the tab's detail lines add up to it (flat, or its top level where lines sit under
    their own sub-lines): then the lines are what the tab says and nothing else. None when there is no such total or they differ."""
    raw = contract.total(period, BASIS_RAW)
    parts = [f for f in contract.facts if f["period"] == period and f["role"] == ROLE_COMPONENT]
    if raw is None or not parts:
        return None
    flat, top = sum(f["value"] for f in parts), sum(f["value"] for f in parts if not f.get("nested_in"))
    return raw if any(abs(x - raw) <= tie_tolerance(x, raw) for x in (flat, top)) else None


#: "…，其余8项小额项目合计14.6万元": the words before 合计 that make the amount after it the rest of a total, not the sum of what was listed
#: "其余各项（保险费、设施保养费、检测费、维修费）合计23.8万元": a bracket of names, with no figure in it, between the rest word and its total is
#: the rest's own list of lines, not a total of the figures before it (refused as SUM_STATED, 2026-11-17, one book of six)
_REST_BEFORE_TOTAL_RE = re.compile(r"(?:其余|剩余|余下|其他|其它|另外)[^，。；,;（()）]{0,14}(?:[（(][^）)\d]{0,60}[）)][^，。；,;（()）]{0,6})?$")


_COMPANY_FORM = re.compile(r"股份有限公司|有限责任公司|有限公司|分公司|集团|公司")


def _short_name_before(own: str, text: str, start: int, named: str) -> bool:
    """The clause an amount sits in names the line it cites by part of that line's name ("其中华东星河16.3万元" for the line
    C0229华东星河实业有限公司; "甲银行账户余额为负（-1,204.3万元）" for ZHTC-009甲银行某某分行1006), not by the line named earlier. A piece of
    three characters or more, outside the code and the company form, counts, unless it is the earlier line's own name: a child written
    under its parent's name is the parent's WRONG_LINE (2026-11-17: two right sentences refused three rounds each)."""
    core = _COMPANY_FORM.sub("·", re.sub(r"^[A-Za-z0-9_\-－]+", "", own))
    window = text[:start]
    cut = max((window.rfind(ch) for ch in "，,。；;、"), default=-1)
    clause = window[cut + 1:][-40:]
    for size in range(min(len(core), 8), 2, -1):
        for i in range(len(core) - size + 1):
            piece = core[i:i + size]
            if "·" not in piece and piece in clause and piece not in named and not (named and named in piece):
                return True
    return False


def _lines_put_under_another(text: str, matched: List[Tuple[Dict[str, Any], Dict[str, Any], str]],
                             cited: Optional[List[Dict[str, Any]]] = None) -> set:
    """"其中押金122.3万元，主要为甲41.6万元、乙33.6万元": after a line's figure a marker (其中, 主要为, 包括) and lines that together are no more than
    it put those lines under it. Two right sentences of a trial were refused as a make-up larger than the balance, the parent counted with
    its own children (2026-11-17)."""
    parts = sorted(((span, src) for span, src, _h in matched if span is not None and src.get("role") == ROLE_COMPONENT
                    and src.get("basis") != BASIS_DERIVED), key=lambda x: x[0]["start"])
    under: set = set()
    for i, (span, src) in enumerate(parts[:-1]):
        nxt = parts[i + 1][0]
        if not re.search(r"其中|主要为|主要由|主要是|包括|含", text[span["end"]:nxt["start"]]) or re.search(r"[。；;]", text[span["end"]:nxt["start"]]):
            continue
        group = []
        for sp, sr in parts[i + 1:]:
            if re.search(r"[。；;]", text[span["end"]:sp["start"]]):
                break
            group.append((sp, sr))
        if group and sum(abs(sr["value"]) for _sp, sr in group) <= abs(src["value"]) * 1.05 + span["tolerance"] \
                and all(sr.get("period") == src.get("period") for _sp, sr in group):
            under |= {(sr.get("id") or sr.get("ref")) for _sp, sr in group}
    # a line named with no figure of its own ("主要为仓储服务，其中A16.3万元、B18.9万元"): the lines after its marker are under it when they
    # are no more than it
    for f in cited or []:
        if f.get("role") != ROLE_COMPONENT or not f.get("line") or f.get("basis") == BASIS_DERIVED:
            continue
        name = _bare(f["line"])
        at = text.find(name)
        if at < 0 or any(sp["start"] >= at and sp["end"] <= at + len(name) + 1 for sp, _s in parts):
            continue
        tail = text[at + len(name):]
        marker = re.match(r"[^，,。；;]{0,4}[，,]?\s*(?:其中|包括|主要为|主要是|含)", tail)
        if not marker:
            continue
        stop = re.search(r"[。；;]", tail)
        end = at + len(name) + (stop.start() if stop else len(tail))
        group = [(sp, sr) for sp, sr in parts if at + len(name) + marker.end() <= sp["start"] < end and sr.get("period") == f.get("period")]
        if group and sum(abs(sr["value"]) for _sp, sr in group) <= abs(f["value"]) * 1.05 + 1.0:
            under |= {(sr.get("id") or sr.get("ref")) for _sp, sr in group}
    return under


def _movement_remedy(contract: EvidenceContract, d: Dict[str, Any]) -> str:
    """What a sentence may say instead of a change Python did not compute. A sentence that writes the change and says it cannot be
    described is refused the same way again (three rounds each, 2026-11-17)."""
    reason = str(d.get("invalid_reason") or "")
    periods = d.get("periods") or []
    if "disagree" in reason:
        diff = [x for x in contract.derived if x.get("kind") == KIND_DIFFERENCE and (x.get("period") in periods or set(x.get("periods") or []) & set(periods))]
        return ("; do not write the change in any form (nor that it cannot be described): state the tab's figure and Financials' for each "
                "period and the difference Python computed" + (f" ({', '.join(x['ref'] for x in diff[:3])})" if diff else ""))
    if "differ in length" in reason:
        annual = [x for x in contract.derived if x.get("kind") == KIND_ANNUALIZED and x.get("period") in periods]
        return ("; do not compare a part-year figure with a year in any form (nor say that it is not annualised): state each period's "
                "figure, and the annualised one" + (f" ({', '.join(x['ref'] for x in annual[:2])})" if annual else "") + " with its basis")
    return ""


def _cn_period(period: str) -> str:
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", str(period))
    if not m:
        return str(period)
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    return f"{y}年末" if (mo, d) == (12, 31) else f"{y}年{mo}月{d}日"


def _inside_named_range(text: str, mentions: List[Dict[str, Any]], period: str) -> bool:
    """"2024年12月31日至2026年6月30日，实收资本各期均为9,653.7万元，无变动": a period between the two ends of a range the sentence names is
    named by it (the writer was refused three rounds for not writing 2025年末 as well)."""
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", str(period))
    if not m:
        return False
    target = (int(m.group(1)), int(m.group(2)), int(m.group(3)))

    def low(x: Dict[str, Any]) -> tuple:
        return (x["year"], x.get("month") or 1, x.get("day") or 1)

    def high(x: Dict[str, Any]) -> tuple:
        return (x["year"], x.get("month") or 12, x.get("day") or 31)
    ordered = sorted(mentions, key=lambda x: x["start"])
    return any(re.match(r"^\s*(?:至|到|-|－|—|–|~|及至)\s*$", text[a["end"]:b["start"]]) and low(a) <= target <= high(b)
               for a, b in zip(ordered, ordered[1:]))


def _line_remedy(contract: EvidenceContract, label: str, claim_periods: Iterable[str]) -> str:
    """Which figures the sentence would cite for a line it names: the line's own, else the lines under it, else the periods it has."""
    wanted = set(claim_periods)
    own = [f for f in contract.facts if f["role"] == ROLE_COMPONENT and _bare(f.get("line")) == label and f.get("basis") != BASIS_DERIVED]
    here = [f for f in own if not wanted or f["period"] in wanted]

    def show(items: List[Dict[str, Any]]) -> str:
        return "; ".join(f"{f['ref']} ({f['period']}, {f['value'] / 1e4:,.2f}万元)" for f in items[:4])
    if here:
        return f": cite {show(here)}"
    if own:
        return f": the account has no '{label}' figure for {', '.join(sorted(wanted))} (it has {show(own)}): leave the name out, or cite the lines that make it up"
    under = [f for f in contract.facts if f["role"] == ROLE_COMPONENT and _bare(f.get("line")).startswith(label + "-")
             and (not wanted or f["period"] in wanted)]
    if under:
        return f": no figure of that name exists; the lines under it are {show(under)}: cite those, or leave the name out"
    return ": no line of that name exists in the account; leave it out"


def _bracket_spans(text: str) -> List[Tuple[int, int]]:
    return [(m.start(), m.end()) for m in re.finditer(r"（[^（）]*）|\([^()]*\)", text)]


def _signed(text: str, span: Dict[str, Any]) -> float:
    before = text[max(0, span["start"] - 1):span["start"]]
    return -span["value"] if before in ("-", "−", "－", "负") else span["value"]


def _rest_analysis(text: str, amounts: List[Dict[str, Any]], total_word: "re.Match[str]", rest_word: "re.Match[str]",
                   contract: EvidenceContract, claim_periods: Iterable[str], nested_starts: set) -> Optional[Dict[str, Any]]:
    """"主要包括A、B，其余8项合计X": X is what is left of the period's total after the lines named before 其余. The lines inside a bracket
    ("物管成本73.9万元（其中物业费47.6万元…）") and lines the contract found nested in another are parts of a line already named. Returns
    {stated, parts, period, base, expected, slack}, or None when it cannot be tested (no period, the lines belong to more than one
    period, no total)."""
    spans = sorted(amounts, key=lambda a: a["start"])
    after = [a for a in spans if a["start"] >= total_word.end()]
    if not after:
        return None
    stated, rest_at = after[0], rest_word.start()
    boundary = max([m.end() for m in re.finditer(r"[。；;]", text[:rest_at])] or [0])
    brackets = _bracket_spans(text)
    inside = lambda pos: any(b0 <= pos < b1 for b0, b1 in brackets)               # noqa: E731
    # the lines are the ones after "其中" / "主要为" / "包括" (outside a bracket): an amount before it is the balance, not a part of it
    opener = next((m for m in re.finditer(r"其中|主要为|主要包括|主要由|包括", text[boundary:rest_at]) if not inside(boundary + m.start())), None)
    first = boundary + opener.end() if opener else boundary
    claimed = list(claim_periods)
    mentions = period_mentions(text)

    def period_of(a: Dict[str, Any]) -> Optional[str]:
        mention = attached_period(text, a["start"], a["end"], mentions)
        if mention is not None:
            return next((p for p in sorted(contract.periods) if mention_matches(mention, p)), None)
        return claimed[0] if len(claimed) == 1 else None
    period = period_of(stated)
    if period is None:
        return None
    base = contract.total(period, BASIS_RAW) if _has(text, _BEFORE_ADJUSTMENT) else None
    if base is None:
        base = contract.total(period)
    if base is None:
        return None
    parts = [a for a in spans if first <= a["start"] and a["end"] <= rest_at and a["start"] not in nested_starts and not inside(a["start"])
             and abs(a["value"] - abs(base)) > a["tolerance"] + 1.0]               # an amount equal to the total is the balance
    if not parts or any(period_of(a) != period for a in parts):
        return None
    named = sum(_signed(text, a) for a in parts)
    return {"stated": stated, "parts": parts, "period": period, "base": base, "named": named, "expected": base - named,
            "given": _signed(text, stated),
            "slack": sum(a["tolerance"] for a in parts) + stated["tolerance"] + max(1.0, 0.0005 * abs(base))}


def _stated_rest_problem(text: str, amounts: List[Dict[str, Any]], total_word: "re.Match[str]", rest_word: "re.Match[str]",
                         contract: EvidenceContract, claim_periods: Iterable[str], nested_starts: set) -> Optional[str]:
    """The refusal when the rest a sentence gives is not the remainder of the period's total after the lines it names, else None."""
    a = _rest_analysis(text, amounts, total_word, rest_word, contract, claim_periods, nested_starts)
    if a is None or abs(a["given"] - a["expected"]) <= a["slack"]:
        return None
    return (f"'{a['stated']['written']}' is given as what is left of {a['period']}'s total of {a['base'] / 1e4:,.2f}万元 after the "
            f"{len(a['parts'])} lines named ({a['named'] / 1e4:,.2f}万元), but the total less those lines is {a['expected'] / 1e4:,.2f}万元: "
            "write that figure for the rest (cite the D ref that sums the lines not named, if there is one), or name the lines that make "
            "the difference")


def _exact_parts(named: List[Dict[str, Any]], tab: List[Dict[str, Any]], most: int = 8) -> set:
    """ids of named lines that, with at most two lines of the tab the sentence leaves out, add up to another named line to the yuan: its
    parts, whatever the tab marks. "包括应付甲公司二期项目质保尾款725.0万元，以及一期漏水修复合同尾款1.1万元等" names 甲公司 (7,312,705元)
    and two of its three contracts (7,249,929 and 11,400; the third 51,376). A parent with a single row under it elsewhere on the tab
    left its nesting unknown, and the make-up check counted the company and its contracts both (a book in the app, 2026-12-07)."""
    ident = lambda f: f.get("id") or f.get("ref")            # noqa: E731
    names = {ident(f) for f in named}
    rest = [f["value"] for f in tab if ident(f) not in names and abs(f.get("value") or 0) > TIE_ABSOLUTE]
    fills = [0.0] + rest + [a + b for i, a in enumerate(rest) for b in rest[i + 1:]]
    out: set = set()
    for parent in sorted(named, key=lambda f: -abs(f["value"])):
        if ident(parent) in out:
            continue
        smaller = [f for f in named if f is not parent and ident(f) not in out and 0 < abs(f["value"]) < abs(parent["value"])][:most]
        for k in range(len(smaller), 0, -1):
            group = next((g for g in itertools.combinations(smaller, k)
                          if any(abs(parent["value"] - sum(f["value"] for f in g) - v) <= TIE_ABSOLUTE for v in fills)), None)
            if group:
                out |= {ident(f) for f in group}
                break
    return out


def _prefix_children(sources: List[Dict[str, Any]]) -> set:
    """ids of the lines whose name continues another's with a dash ("管理费用-行政-Leasing" under "管理费用-行政"): its parts, not another line."""
    names = {(s.get("id") or s.get("ref")): _bare(s.get("line")) for s in sources if s.get("line")}
    return {i for i, n in names.items() if any(n != m and n.startswith(m + "-") for m in names.values() if m)}


def _norm_figure(written: Any) -> str:
    return re.sub(r"[\s,，]", "", str(written or ""))


def _line_overlap(line: str, said: str) -> bool:
    a, b = _bare(line), _bare(said)
    if not a or not b:
        return False
    if a in b or b in a:
        return True
    return any(a[i:i + 3] in b for i in range(max(1, len(a) - 2)) if len(a[i:i + 3]) == 3)


def _same_mention(a: Dict[str, Any], b: Dict[str, Any]) -> bool:
    """Two period mentions name the same period (a year against a year, a month against a month, a day against a day)."""
    keys = {"date": ("year", "month", "day"), "month": ("year", "month"), "year": ("year",)}
    if a.get("kind") != b.get("kind"):
        return False
    return all(a.get(k) == b.get(k) for k in keys.get(str(a.get("kind")), ("year",)))


def _reading_periods(text: str, sp: Dict[str, Any], mentions: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """The periods the figure at `sp` can be written under, from its place in the sentence (check_reading, 2026-12-18). A figure in a
    series (分别, a run after a list of periods, a range of years) has the one period at its place. Any other has the last period written
    before it in the sentence, and the period the verifier's own reading gives it (attached_period: 较, 同期, a date something happened
    on, a period written after the figure). The reader may correct the verifier on which of those applies; it may not move a figure to a
    period written for another figure (2024年末…130万元，2025年末…100万元 read as 130万元 under 2025年末 because the words are in the sentence).

    The third review of 7490578 (2026-12-20, P0-1, reproduced before the change): "the last period written before it" counted a date the rules set aside as one
    something happens on, so "2024年末应收账款余额（到期日为2025年12月31日）为130.0万元" read under 2025年12月31日 cleared the refusal of the 2025 balance written
    under 2024年末. The last one before it is now the last one the rules admit there (_admitted): a reading chooses among the periods the rules would."""
    before = [m for m in mentions if m["end"] <= sp["start"] and "。" not in text[m["end"]:sp["start"]]]
    series = _series_period(text, sp["start"], mentions, before)
    if series is not None:
        return [series]
    out: List[Dict[str, Any]] = []
    admitted = _admitted(text, sp["start"], before)
    if admitted:
        out.append(max(admitted, key=lambda m: m["end"]))
    attached = attached_period(text, sp["start"], sp["end"], mentions)
    if attached is not None and not any(_same_mention(attached, m) for m in out):
        out.append(attached)
    return out


_NAME_JOIN = re.compile(r"、|以及|及|和|与|，|,")


def _reading_line_at(text: str, sp: Dict[str, Any], run_start: int, words: str) -> Tuple[bool, str]:
    """Whether the line words a reading gives for the figure at `sp` are written where they name it: before the figure (or before the run
    of amounts it is in), in the same sentence, with no other amount between, and, in a 分别 series, the name at the figure's own place in
    the list of names. (True, '') or (False, why)."""
    pattern = r"\s*".join(re.escape(ch) for ch in re.sub(r"\s+", "", words))
    if not pattern:
        return True, ""
    spans = sorted(text_amounts(text), key=lambda a: a["start"])
    places = [m for m in re.finditer(pattern, text) if m.end() <= run_start and not re.search(r"[。；;]", text[m.end():run_start])]
    places = [m for m in places if not any(m.end() <= a["start"] < run_start for a in spans)]
    if not places:
        return False, f"'{words}' is not written before {sp['written']} in its own clause (another figure or the end of a clause is in between)"
    split = text.rfind("分别", 0, sp["start"])
    if split >= 0 and not re.search(r"[。；;]", text[split:sp["start"]]):
        lo = max([m.end() for m in re.finditer(r"[。；;]", text[:split])] or [0])
        segment = text[lo:split]
        for m in sorted(period_mentions(segment), key=lambda m: -m["start"]):
            segment = segment[:m["start"]] + segment[m["end"]:]
        names = [n for n in (re.sub(r"^[\s度末底份]+|[\s度末底份]+$", "", x) for x in _NAME_JOIN.split(segment)) if n]
        stop = re.search(r"[。；;]|其中", text[split + 2:])
        limit = split + 2 + stop.start() if stop else len(text)
        shut = _bracket_spans(text)
        series = [a for a in spans if split < a["start"] < limit and not any(b0 <= a["start"] < b1 for b0, b1 in shut)]
        index = next((i for i, a in enumerate(series) if a["start"] == sp["start"]), None)
        if index is not None and len(names) >= 2 and len(names) == len(series):
            if re.sub(r"\s+", "", words) not in re.sub(r"\s+", "", names[index]):
                return False, f"{sp['written']} is the figure for '{names[index].strip()}' in the list before 分别, not for '{words}'"
    return True, ""


def _cited_components(contract: EvidenceContract, cites: set, period: Optional[str]) -> List[Dict[str, Any]]:
    return [f for f in contract.facts if f.get("ref") in cites and f.get("role") == ROLE_COMPONENT and f.get("basis") != BASIS_DERIVED
            and (period is None or f.get("period") == period)]


def _squash(name: Any) -> str:
    return re.sub(r"[\s\-－—_·•/／]", "", _bare(name))


def _line_score(line: Any, said: Any) -> int:
    """How closely the line words a reading gives name a line: 3 its name, 2 one written inside the other, 1 three characters in common, 0 none."""
    a, b = _squash(line), _squash(said)
    if not a or not b:
        return 0
    if a == b:
        return 3
    if a in b or b in a:
        return 2
    return 1 if _line_overlap(line, said) else 0


def _other_line_named(contract: EvidenceContract, own: Any, said: Any, floor: int) -> Optional[str]:
    """A line of the account other than `own` that the words `said` name at least as closely as `floor` ('公司' names 甲公司, 乙公司 and 丙公司
    alike, so it identifies none of them). A line nested in `own` or holding it ('物管' / '物管-物业费') is not another line."""
    mine = _squash(own)
    for f in contract.facts:
        other = _squash(f.get("line"))
        if f.get("role") != ROLE_COMPONENT or not other or other == mine or (mine and (mine.startswith(other) or other.startswith(mine))):
            continue
        if _line_score(f.get("line"), said) >= max(floor, 1):
            return str(f.get("line"))
    return None


# ---------------------------------------------------------------------------
# The third review of 7490578 (2026-12-20): which period and which line a sentence writes a figure under, read the same way by the second model's
# reading (reading_proofs) and by the two structural rules (R_PERIOD, R_LINE in verify_claim)
# ---------------------------------------------------------------------------

def _periods_of(item: Dict[str, Any], owner: Optional[EvidenceContract]) -> set:
    """The periods a fact or a derived figure is of: its own, a derived figure's periods, and those of the facts it is computed from."""
    out = {str(p) for p in [item.get("period"), *(item.get("periods") or [])] if p}
    for iid in (item.get("inputs") or []) if owner is not None else []:
        inner = owner.fact(iid)
        if inner is not None and inner.get("period"):
            out.add(str(inner["period"]))
    return out


def unbacked_periods(text: str, cites: Iterable[Any], contracts: Dict[str, EvidenceContract], account: str) -> List[Dict[str, Any]]:
    """The mentions of the account's periods in a sentence that writes an amount and cites a fact or figure, where nothing it cites is of the period named
    ("2024年末应收账款余额，与2025年末相同，为130.0万元" cites the 2025 balance alone, and passed). A period the account has no figure for (a maturity date, the
    year a contract was signed) is no one's to back. The third review of 2026-12-20: R_PERIOD, and a reading proves no period of such a sentence."""
    contract = contracts.get(account)
    if contract is None or not text_amounts(text):
        return []
    found = [_lookup(str(r), contracts, account) for r in cites or []]
    found = [(item, owner) for item, owner in found if item is not None]
    if not found:
        return []
    backed = set().union(*(_periods_of(item, owner) for item, owner in found))
    out = []
    for m in period_mentions(text):
        named = [p for p in contract.periods if mention_matches(m, p)]
        if named and not backed & set(named):
            out.append(m)
    return out


def _registered(label: Any) -> set:
    """The names the rules know a line by, squashed: as written, its last part after "-", that without 应付/应交/应收/预付/预收 (_line_names), and the
    glossary's Chinese for an English line (_in_chinese). Nothing else: a piece of a name ('甲' of 甲公司) is no name of it."""
    bare = _bare(label)
    return {_squash(n).lower() for n in _line_names(bare) | set(_in_chinese(bare)) if _squash(n)}


def _name_inside(words_key: str, line: Any, contract: EvidenceContract) -> Optional[str]:
    """The registered name of `line` (_registered) that the squashed `words_key` holds, the longest, when it holds the name of no other line of the account: '物管成本' holds
    '物管'. None when it holds none of this line's names, or holds another line's as well ('物管及保安成本' holds two lines: it does not say which). A name of one character is
    no name to find inside words (the third review of 2026-12-20, P0-2: '甲' was found in 甲方)."""
    own = [n for n in _registered(line) if len(n) >= 2 and n in words_key]
    if not own:
        return None
    for f in contract.facts:
        if f.get("role") == ROLE_COMPONENT and _bare(f.get("line")) and not _nested(f.get("line"), line) \
                and any(len(n) >= 2 and n in words_key for n in _registered(f.get("line"))):
            return None
    return max(own, key=len)


def _nested(a: Any, b: Any) -> bool:
    """One line is the other, or holds it, or is held by it ('物管' / '物管-物业费')."""
    x, y = _squash(a), _squash(b)
    return bool(x and y and (x.startswith(y) or y.startswith(x)))


def _line_forms(contract: EvidenceContract, account: str) -> Dict[str, str]:
    """Each way a sentence writes a line of the account that the rules know (_registered, as written) -> the line. A form two lines share names neither;
    the account's own name, a word of one character and the generic words (其他, 合计: _GENERIC_LINE) name none. A line named after the account
    (其他应付款-押金) is known by its last part, as the verifier knows it: until the paper exercise of stage 1a (2026-12-20) every line whose name held the
    account's was skipped here, and R_LINE could not see a figure written under 押金 at all."""
    forms: Dict[str, Optional[str]] = {}
    for f in contract.facts:
        label = _bare(f.get("line"))
        if f.get("role") != ROLE_COMPONENT or not label or label == account or label in account:
            continue
        for form in {_bare(x) for x in _line_names(label) | set(_in_chinese(label))}:
            if len(form) < 2 or _GENERIC_LINE.match(form) or form in account:
                continue
            forms[form] = label if forms.get(form, label) == label else None
    return {form: label for form, label in forms.items() if label}


def written_under(text: str, forms: Dict[str, str]) -> Dict[int, str]:
    """The line each amount is written under, by place: the line named nearest before it with no other amount between, and where a list of n names is followed
    by n amounts, the n-th name for the n-th amount ("2025年末甲公司及乙公司余额分别为70万元及30万元"). A period between a name and its amount costs nothing, a
    clause ends at 。 or ；, and where the names and the amounts after them are not as many, only the first amount is the last name's. {amount start: line}."""
    masked = mask_mentions(text, period_mentions(text))
    taken = [False] * len(masked)
    tokens: List[Tuple[int, str, Any]] = []
    for form in sorted(forms, key=len, reverse=True):                 # the longest first: a short name inside a long one is no second name
        for m in re.finditer(re.escape(form), masked):
            if not any(taken[m.start():m.end()]):
                tokens.append((m.start(), "L", forms[form]))
                taken[m.start():m.end()] = [True] * (m.end() - m.start())
    tokens += [(sp["start"], "A", sp["start"]) for sp in text_amounts(text)]
    tokens += [(m.start(), "S", None) for m in re.finditer(r"[。；;]", masked)]
    tokens.sort(key=lambda t: t[0])
    out: Dict[int, str] = {}
    names: List[str] = []
    i = 0
    while i < len(tokens):
        kind = tokens[i][1]
        if kind == "S":
            names = []
        elif kind == "L":
            if i and tokens[i - 1][1] != "L":
                names = []
            names.append(tokens[i][2])
        else:
            run = []
            while i < len(tokens) and tokens[i][1] == "A":
                run.append(tokens[i][2])
                i += 1
            i -= 1
            if names and len(names) == len(run):
                out.update(zip(run, names))
            elif names:
                out[run[0]] = names[-1]
            names = []
        i += 1
    return out


def lines_under_another(text: str, cites: Iterable[Any], contract: EvidenceContract, account: str) -> List[Tuple[Dict[str, Any], str, List[str]]]:
    """(the amount, the line it is written under, the cited lines it is the figure of) for each amount that is the figure of a cited line and is written under
    another line's name (written_under): "2025年末，除甲公司外，乙公司余额为70万元" writes 甲公司's 70万元 after 乙公司. A line nested in the one named is the
    same line. Where the sentence does not write the cited line's name anywhere, a part of it in the clause names it (_short_name_before: 甲乙丙丁 for
    A001甲乙丙丁实业有限公司). The third review of 2026-12-20: R_LINE."""
    cited = [f for f in (contract.fact(str(r)) for r in cites or []) if f is not None and f.get("role") == ROLE_COMPONENT and _bare(f.get("line"))
             and f.get("basis") != BASIS_DERIVED and f.get("value") is not None]
    if not cited:
        return []
    forms = _line_forms(contract, account)
    under = written_under(text, forms)
    written_lines = set(under.values()) | {label for form, label in forms.items() if form in text}
    out = []
    for sp in text_amounts(text):
        name = under.get(sp["start"])
        if name is None:
            continue
        lines = sorted({_bare(f["line"]) for f in cited if abs(abs(sp["value"]) - abs(float(f["value"]))) <= sp["tolerance"] + 1.0})
        if not lines or any(_nested(name, line) for line in lines):
            continue
        if any(line not in written_lines and _short_name_before(line, text, sp["start"], name) for line in lines):
            continue
        out.append((sp, name, lines))
    return out


#: a figure the sentence writes as an operation on what it writes before it (reading_proofs): the sum after 合计, the rest after 其余, the change
#: after 较…增加. Python computes it from the sentence whatever the reader calls it (其余额 is 其+余额, "its balance", not a rest).
_SUM_AT = re.compile(r"(合计|共计|总计|合共)[^，,。；;：:]{0,6}$")
_REST_AT = re.compile(r"(?:其余(?!额)|剩余|余下|其他\s*\d+\s*项|其他各项)[^，,。；;]{0,14}$")
_CHANGE_AT = re.compile(r"(增加|减少|上升|下降|增长|下滑|降低)了?\s*(?:约|为|达)?\s*[负-]?\s*$")
_COMPARED = re.compile(r"较|相比|相较|同比|环比")
#: what an agent's reading must prove before verify_claim lets it clear each refusal about reading (2026-12-18, AUDIT P0); a refusal whose
#: kind the reading did not prove stays at its grade. The second review the same day: the proof is of the one thing the refusal is about (the
#: figure at its place, a period written, a cited fact, a line named, a period's make-up), never of the sentence as a whole; reading_proofs
#: names each proof "<kind>@<what>" and verify_claim's fail(..., at=) says what each refusal is about. A refusal of a percentage is never
#: cleared: a reading reads amounts, and one that holds for 130万元 said nothing of the 53.8% beside it.
PROOF_OF = {"WRONG_PERIOD": "period", "PERIOD_UNBOUND": "period", "FLOW_AS_BALANCE_DATE": "flow", "MOVEMENT_END_UNSTATED": "movement",
            "WRONG_LINE": "line", "LINE_NOT_CITED": "named", "COMPOSITION_BASIS": "basis", "COMPOSITION_EXCEEDS_BALANCE": "parts",
            "SUM_STATED": "sum", "REST_NOT_REMAINDER": "rest", "REST_INCOMPLETE": "rest"}
_PROOF_NEEDS = {"period": "the figure, period or cited fact it is about read under the period written at its place (a percentage never is), and every "
                          "period of the account the sentence names being the period of a fact or figure it cites",
                "flow": "every figure read under a period it covers, written at its place, and no percentage in the sentence",
                "movement": "the change read as the movement it cites, with the period it ends in written in its clause",
                "line": "the figure it is about read under its own line's name, whole, and no other line named nearer before it (a percentage never is)",
                "named": "the line it names being the line of a figure the sentence cites and is read as",
                "parts": "the lines it names for that period adding up to no more than the balance",
                "basis": "the lines it names for that period adding up to the adjusted balance",
                "sum": "the figure after 合计 computed from the figures written before it",
                "rest": "the figure after 其余 computed from the total and the lines named before it"}


def reading_proofs(claim: Dict[str, Any], reading: List[Dict[str, Any]],
                   contracts: Dict[str, EvidenceContract]) -> Tuple[bool, str, frozenset]:
    """check_reading's work: (holds, why not, what the reading proves the checker wrong about). Each proof is "<kind>@<what>" (PROOF_OF's kinds; what:
    a<start> the figure written there, m<start> the period written there, r<ref> a cited fact, l<line> a line named, p<period> that period's make-up;
    "flow" alone is about the sentence). verify_claim clears a refusal about reading only when the proof of its kind about the same thing is among them
    (fail(..., at=)); check_reading asks for every refusal the sentence has. Nothing here is about a percentage, so no refusal of one is cleared.

    2026-12-18 (docs/agentic-fdd/review/AUDIT.md P0, regression_cases.py Readings, each reproduced before the change): a reading that left the period
    empty cleared a sentence whose date was wrong (2024年12月31日 over the 2025 balance); a reading that named a year (2025年) at a date
    (2025年12月31日) passed as that date, so a year's revenue stood at a balance date; '公司' was taken for the line 甲公司 though it names 乙公司 and
    丙公司 as well; a figure after 合计 read as the balance it equals escaped the sum the sentence writes (70万元、30万元，合计130万元); and one
    reading that held cleared every refusal of the sentence, those it proved nothing about included. Now the period written at a figure's place
    must be read, whole; line words must name the cited line and no other; a figure after 合计, 其余 or 较…增加 is computed from what the
    sentence writes before it whatever the reader calls it; and each refusal is cleared only by a proof of its own kind.

    The second review the same day (each reproduced before the change): those proofs were of the sentence as a whole, so a reading of 130万元 alone
    cleared the refusal of the 53.8% beside it (put on 乙公司, or under 2024年末), and a change of three periods read under the period it starts from
    cleared MOVEMENT_END_UNSTATED though the period it ends in was written nowhere. Now each proof is of one figure, period, fact, line or make-up;
    a change ends in a period its clause names, or in the latest one."""
    none: frozenset = frozenset()
    account = str(claim.get("account") or "")
    contract = contracts.get(account)
    if contract is None:
        return False, "no contract", none
    text = str(claim.get("text") or "")
    spans = sorted(text_amounts(text), key=lambda a: a["start"])
    if not spans:
        return False, "the sentence writes no amount", none
    pool: Dict[str, List[Dict[str, Any]]] = {}

    def figure_key(written: Any) -> str:                          # the sign is the sentence's to show (_signed below): -130.0万元 is read as 130.0万元
        return _norm_figure(written).lstrip("-−－")
    for r in reading:
        if isinstance(r, dict):
            pool.setdefault(figure_key(r.get("written")), []).append(r)
    seen: Dict[str, int] = {}
    declared = list(claim.get("periods") or [])
    cites = {str(c) for c in claim.get("cites") or []}
    mentions = period_mentions(text)
    flow = str(contract.statement_type or "").upper().startswith("IS")
    shut = _bracket_spans(text)
    line_at = written_under(text, _line_forms(contract, account))
    rows: List[Dict[str, Any]] = []
    for sp in spans:
        key = figure_key(sp["written"])
        seen[key] = seen.get(key, 0) + 1
        queue = pool.get(key) or []
        if not queue:
            twice = f" (its {seen[key]}. time): a figure written twice is read twice" if seen[key] > 1 else ""
            return False, f"the reading has no entry for {sp['written']}{twice}", none
        r = queue.pop(0)
        ref, role = str(r.get("ref") or ""), str(r.get("role") or "other").lower()
        for words in (r.get("under_period"), r.get("under_line")):
            if str(words or "").strip() and _norm_figure(words) not in _norm_figure(text):
                return False, f"'{words}' is not in the sentence: the words a figure is written under are copied from it", none
        under = str(r.get("under_period") or "").strip()
        said = period_mentions(under)
        place = _reading_periods(text, sp, mentions)
        two = next((t for t in (_two_periods(text, sp["start"], m, mentions, contract.periods) for m in place) if t), None)
        if two:
            return False, (f"{sp['written']} is written after {two[0]['text']} and after {two[1]['text']} in a bracket: two periods for one figure, and a reading does "
                           "not choose between them"), none
        if place and not said:
            return False, (f"{sp['written']} is written under {' / '.join(m['text'] for m in place)} where it stands in the sentence, and the "
                           "reading names no period for it: copy the period words written at its place"), none
        # the reader's words name a period written at the figure's place, whole: '2025年' is no reading of 2025年12月31日
        at = [m for m in place if said and _same_mention(said[0], m)] or \
             [m for m in place if said and _norm_figure(m["text"]) in _norm_figure(under)]
        if said and not at:
            return False, (f"{sp['written']} is written under {' / '.join(m['text'] for m in place) or 'no period'} where it stands in the "
                           f"sentence, not under {r.get('under_period')}"), none
        for m in at if flow else []:
            # an income-statement line covers a period; a balance date is right only as a period's end (截至2025年12月31日止年度)
            if m["kind"] == "date" and not re.search(r"止|期间|期間", text[m["end"]:m["end"] + 6]):
                return False, f"{sp['written']} is a flow of {account}: it is written under {m['text']}, a balance date, not the period it covers", none
        item, fact_periods = None, []
        if ref not in ("rest", "movement", "sum"):
            item = contract.fact(ref) or next((d for d in contract.derived if d.get("ref") == ref), None)
            if item is None or ref not in cites:
                return False, f"{sp['written']} is read as {ref or '(no ref)'}, which the sentence does not cite", none
            if item.get("value") is None or abs(abs(item["value"]) - sp["value"]) > sp["tolerance"]:
                return False, f"{sp['written']} is read as {ref}, whose value is {_fmt(item.get('value') or 0)} yuan", none
            if _signed(text, sp) < 0 < float(item["value"]):
                return False, f"{sp['written']} is written as a negative figure and {ref} is {_fmt(item['value'])} yuan", none
            fact_periods = [item.get("period")] if item.get("period") and item.get("basis") != BASIS_DERIVED \
                else ([(item.get("periods") or [None])[-1]] if item.get("kind") == KIND_MOVEMENT else list(item.get("periods") or [item.get("period")]))
            if at:
                if not any(mention_matches(m, p) for m in at for p in fact_periods if p):
                    return False, (f"{sp['written']} is {ref}, a figure of {', '.join(str(p) for p in fact_periods)}; the sentence writes it under "
                                   f"{r.get('under_period')}"), none
            elif len(declared) > 1:
                return False, f"the sentence writes no period for {sp['written']} and the claim declares {len(declared)}", none
            elif declared and fact_periods and declared[0] not in fact_periods:
                return False, (f"the sentence writes no period for {sp['written']}, which leaves it under the period the claim declares ({declared[0]}); "
                               f"{ref} is a figure of {', '.join(str(p) for p in fact_periods)}"), none
            move = _movement_ends(item)
            base = _change_base(text, sp["start"], mentions) if move is not None else None
            if base is not None and not mention_matches(base, move[0]):
                # the rules hold the movement a change matches to the period it is written from (WRONG_PERIOD at the figure), and a reading may not clear what they refuse by the
                # period the change ends in (the third feedback on 126e613, 2026-12-21, T4)
                return False, (f"{sp['written']} is {ref}, the change from {move[0]} to {move[1]}; the sentence writes it as the change from {base['text']}"), none
            if item.get("role") == ROLE_COMPONENT and item.get("line") and item.get("basis") != BASIS_DERIVED:
                # the line words are the line's name or a short name the rules know for it (_registered), whole: until the third review of 2026-12-20
                # (P0-2) one character in common was enough, and '甲' copied from 经甲方确认 cleared WRONG_LINE for 甲公司's 70万元 written after 乙公司
                words = str(r.get("under_line") or "")
                said_key = _squash(words).lower()
                # the words the sentence writes it under are copied (controller.py and inquiry.py ask for them so), and a sentence writes a line's name with the word that goes with
                # it (物管成本, 甲公司余额): words that hold this line's registered name and no other line's stand for it (the third feedback of 2026-12-21, N3: until then the
                # whole words had to equal the name, and the right reading of 2025年度物管成本为70万元 was refused). The place and the nearest line named are held below.
                said_key = _name_inside(said_key, item["line"], contract) or said_key
                if not said_key or said_key not in _registered(item["line"]):
                    return False, (f"{sp['written']} is {ref} ({item['line']}); the sentence writes it under '{words}', which is not that line's name: line "
                                   f"words are the line's name ({' / '.join(sorted(_registered(item['line'])))}) as the sentence writes it"), none
                other = next((str(f.get("line")) for f in contract.facts if f.get("role") == ROLE_COMPONENT and _bare(f.get("line"))
                              and not _nested(f.get("line"), item["line"]) and said_key in _registered(f.get("line"))), None)
                if other is not None:
                    return False, (f"'{words}' names {other} as well as {item['line']}: the line words read for {sp['written']} do not tell "
                                   "which line it is; copy the name written at its place"), none
                near = line_at.get(sp["start"])
                if near is not None and not _nested(near, item["line"]):
                    return False, (f"the line named nearest before {sp['written']} is {near}: the sentence writes it under that line, not under "
                                   f"{item['line']}"), none
        elif not at and len(declared) > 1:
            return False, f"the sentence writes no period for {sp['written']} and the claim declares {len(declared)}", none
        if str(r.get("under_line") or "").strip():
            run = _amount_run(text, sp["start"]) or [sp]
            ok, why = _reading_line_at(text, sp, run[0]["start"], str(r.get("under_line")))
            if not ok:
                return False, why, none
        period = (fact_periods[0] if fact_periods else None) or next(
            (p for p in contract.periods if at and mention_matches(at[0], p)), None) or (declared[-1] if declared else None)
        # what the sentence does with the figure, from the words between it and what it writes before it in its clause
        clause = max([m.end() for m in re.finditer(r"[。；;]", text[:sp["start"]])] or [0])
        lo = max([clause] + [a["end"] for a in spans if a["end"] <= sp["start"]])
        before = text[lo:sp["start"]]
        sum_at = _SUM_AT.search(before)
        if sum_at and item is not None and _bare(item.get("line")).endswith(sum_at.group(1)) and \
                text[:lo + sum_at.end(1)].rstrip().endswith(_bare(item.get("line"))):
            sum_at = None       # "成本费用截止性调整合计44.0万元": 合计 ends the name of the row the figure is (the verifier's own_row)
        change_at = _CHANGE_AT.search(before)
        if ref == "rest" or role == "rest" or _REST_AT.search(before):
            op = "rest"
        elif ref == "sum" or (sum_at and not _has(text, ("等", "主要"))):
            op = "sum"
        elif ref == "movement" or (item is not None and item.get("kind") == KIND_MOVEMENT) or (
                change_at and _COMPARED.search(text[clause:sp["start"]])):
            op = "change"
            if item is not None and item.get("basis") != BASIS_DERIVED:
                return False, (f"{sp['written']} is written as a change ({change_at.group(1) if change_at else 'movement'}) and is read as {ref}, "
                               "a figure of one period: a change is read as the change (movement) or as the computed change it cites"), none
        else:
            op = ""
        rows.append({"sp": sp, "r": r, "ref": ref, "role": role, "item": item, "period": period, "at": bool(at), "mentions": at, "op": op, "lo": lo,
                     "clause": clause, "bracketed": any(b0 <= sp["start"] < b1 for b0, b1 in shut)})
    # roles: a figure read as part of another is held to that figure, resolved by place (the nearest one before it written so)
    by_start = {row["sp"]["start"]: row for row in rows}

    def parent_of(row: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        of = _norm_figure(row["r"].get("of"))
        if not of:
            return None
        named = [x for x in rows if _norm_figure(x["sp"]["written"]) == of and x is not row]
        earlier = [x for x in named if x["sp"]["start"] < row["sp"]["start"]]
        return max(earlier, key=lambda x: x["sp"]["start"]) if earlier else (named[0] if named else None)

    children: Dict[int, List[float]] = {}
    nested: set = set()                 # figures read as a part of another figure the sentence writes
    parts: Dict[str, List[Tuple[Dict[str, Any], float]]] = {}
    for row in rows:
        value = row["sp"]["value"]
        if row["role"] in ("part", "subpart") and str(row["r"].get("of") or "").strip():
            parent = parent_of(row)
            if parent is None:
                return False, f"{row['sp']['written']} is read as a part of {row['r'].get('of')}, which the sentence does not write", none
            children.setdefault(parent["sp"]["start"], []).append(value)
            nested.add(row["sp"]["start"])
        elif row["role"] == "part":
            parts.setdefault(str(row["period"]), []).append((row["sp"], value))
        elif row["role"] == "subpart":
            return False, f"{row['sp']['written']} is read as a subpart of nothing", none
    for start, kids in children.items():
        if sum(kids) > by_start[start]["sp"]["value"] * 1.05 + 1.0:
            return False, f"the figures read as parts of {by_start[start]['sp']['written']} add up to {_fmt(sum(kids))} yuan, more than it", none
    rest_periods = {str(row["period"]) for row in rows if row["op"] == "rest"}
    for period, items in parts.items():
        base = contract.total(period) if period not in ("None", "") else None
        if base is None or base <= 0 or period in rest_periods:
            continue
        made = sum(v for _sp, v in items)
        if made > base + max(0.10 * base, 10000.0):
            return False, f"the parts add up to {_fmt(made)} yuan, more than the balance of {_fmt(base)}", none

    def listed(row: Dict[str, Any], first: int, same_period: bool) -> List[Dict[str, Any]]:
        """The figures the sentence writes from `first` up to `row` as what it operates on: not one read as part of another figure, not one in a
        bracket, not the account's balance, not a change."""
        return [x for x in rows if first <= x["sp"]["start"] < row["lo"] and x is not row and not x["bracketed"] and x["sp"]["start"] not in nested
                and x["op"] != "change" and not (x["item"] is not None and x["item"].get("role") == ROLE_TOTAL)
                and (not same_period or str(x["period"]) == str(row["period"]))]
    # each proof names what it is about (PROOF_OF): a@<start> the figure written there, m@<start> the period written there, r<ref> a cited fact,
    # l<line> a line the sentence names, p<period> that period's make-up; "flow" alone is about the sentence
    proven = set()
    sums = [row for row in rows if row["op"] == "sum"]
    for row in sums:
        sp = row["sp"]
        first = max([row["clause"]] + [x["sp"]["end"] for x in rows if x["op"] in ("sum", "rest") and row["clause"] <= x["sp"]["start"] < sp["start"]])
        items = listed(row, first, False)
        box = next((b for b in shut if 0 <= b[0] - sp["end"] <= 2), None)
        inside = [a for a in spans if box and box[0] <= a["start"] < box[1]]
        if items:
            signed = [_signed(text, x["sp"]) for x in items]
            slack = sum(x["sp"]["tolerance"] for x in items) + sp["tolerance"] + 1.0
            holds = min(abs(abs(sum(signed)) - sp["value"]), abs(sum(abs(v) for v in signed) - sp["value"])) <= slack
        elif len(inside) >= 2:
            holds = abs(sum(a["value"] for a in inside) - sp["value"]) <= sum(a["tolerance"] for a in inside) + sp["tolerance"] + 1.0
        elif row["ref"] == "sum":
            cited = [float(f["value"]) for f in _cited_components(contract, cites, row["period"])]
            holds = bool(cited) and abs(sum(cited) - sp["value"]) <= sp["tolerance"] + 1.0
        else:
            continue                    # a total after 合计 with nothing written before it: the figure of the fact it is read as, no sum to prove
        if not holds:
            if row["ref"] == "sum":
                return False, (f"{sp['written']} is read as a sum, but it is neither the total of the figures the sentence lists as its parts nor "
                               f"of the cited lines of {row['period'] or 'its period'}"), none
            return False, (f"{sp['written']} is written as the sum of {', '.join(x['sp']['written'] for x in items)} (合计), which add up to "
                           f"{_fmt(abs(sum(_signed(text, x['sp']) for x in items)))} yuan: it is read as that sum, whatever fact it equals"), none
        proven.add(f"sum@a{sp['start']}")
    rests = [row for row in rows if row["op"] == "rest"]
    for row in rests:
        sp, period = row["sp"], row["period"]
        base = contract.total(period, BASIS_RAW) if (period and _has(text, _BEFORE_ADJUSTMENT)) else None
        if base is None and period:
            base = contract.total(period)
        opener = next((m for m in re.finditer(r"其中|主要为|主要包括|主要由|包括", text[row["clause"]:row["lo"]])
                       if not any(b0 <= row["clause"] + m.start() < b1 for b0, b1 in shut)), None)
        items = [x for x in listed(row, row["clause"] + opener.end() if opener else row["clause"], True) if x["op"] != "sum"
                 and (base is None or abs(x["sp"]["value"] - abs(base)) > x["sp"]["tolerance"] + 1.0)]
        if not items or base is None:
            return False, f"{sp['written']} is read as the rest, but the sentence names no lines of {period or 'its period'} it is the rest of", none
        made = sum(_signed(text, x["sp"]) for x in items)
        slack = sum(x["sp"]["tolerance"] for x in items) + sp["tolerance"] + max(1.0, 0.0005 * abs(base))
        if abs(_signed(text, sp) - (base - made)) > slack:
            return False, f"the rest is {_fmt(sp['value'])} yuan, but the total {_fmt(base)} less the parts {_fmt(made)} is {_fmt(base - made)}", none
        proven.add(f"rest@a{sp['start']}")
        if row["item"] is not None:
            proven.add(f"rest@r{row['ref']}")
    changes = [row for row in rows if row["op"] == "change"]
    latest = contract.periods[-1] if contract.periods else None
    for row in changes:
        if row["ref"] != "movement":
            # a computed change it cites: its value, and its end at the period written at its place, were held above
            if row["item"] is not None and row["item"].get("kind") == KIND_MOVEMENT and row["at"]:
                proven.add(f"movement@r{row['ref']}")
            continue
        sp, end = row["sp"], row["period"]       # the period written at the change: its end (2025年末余额…增加) or its start (较2024年末增加)
        before_words = text[max(0, sp["start"] - 24):sp["start"]]
        up, down = _has(before_words, _UP), _has(before_words, _DOWN)
        # the two ends are periods the sentence names (2026年6月末…较2025年末增加: not the change from 2024 to 2025, though 2025年末 is one of its ends)
        stop = max(text.rfind(x, 0, sp["start"]) for x in "。；;") + 1
        ahead = min([i for i in (text.find(x, sp["end"]) for x in "。；;") if i >= 0] or [len(text)])
        named = {p for p in contract.periods for m in mentions if stop <= m["start"] < ahead and mention_matches(m, p)}
        pairs = [(a, b) for a in contract.facts for b in contract.facts
                 if a.get("ref") in cites and b.get("ref") in cites and a is not b and a.get("period") and b.get("period")
                 and str(a.get("period")) < str(b.get("period")) and end in (a.get("period"), b.get("period"))
                 and (len(named) < 2 or {a.get("period"), b.get("period")} <= named)
                 and a.get("line") == b.get("line") and a.get("role") == b.get("role")
                 and a.get("value") is not None and b.get("value") is not None
                 and abs(abs(float(b["value"]) - float(a["value"])) - sp["value"]) <= sp["tolerance"] + 1.0]
        pairs = [(a, b) for a, b in pairs if not (up and float(b["value"]) < float(a["value"])) and not (down and float(b["value"]) > float(a["value"]))]
        base = _change_base(text, sp["start"], mentions)
        if base is not None:
            # 较2024年末增加: the two figures start in the period the sentence measures it from (T4, as for a cited movement above)
            from_base = [(a, b) for a, b in pairs if mention_matches(base, a.get("period"))]
            if pairs and not from_base:
                a, b = pairs[0]
                return False, (f"{sp['written']} is written as the change from {base['text']}, and no two cited figures of one line start there and differ by it "
                               f"({a.get('period')} to {b.get('period')} is the nearest)"), none
            pairs = from_base
        if not pairs:
            return False, (f"{sp['written']} is read as a change, but no two cited figures of one line, one of them {end or 'its period'}'s, "
                           "differ by it in the direction the sentence says"), none
        # the change ends in a period its clause names, or in the latest one, which is what a reader takes a change with no end written for (second
        # review of 2026-12-18: 较2023年12月31日减少13.8万元, the change from 2023 to 2024 of three periods, read under 2023年12月31日 cleared the refusal
        # that 2024 is written nowhere)
        ends = [(a, b) for a, b in pairs if b.get("period") in named or b.get("period") == latest]
        if not ends:
            a, b = pairs[0]
            return False, (f"{sp['written']} is the change from {a.get('period')} to {b.get('period')}, and the sentence does not write "
                           f"{b.get('period')}: a change with no end written is read as the change to the latest balance ({latest})"), none
        proven |= {f"movement@r{d.get('ref')}" for a, b in ends if b.get("period") in named for d in contract.derived
                   if d.get("kind") == KIND_MOVEMENT and d.get("ref") in cites and list(d.get("periods") or []) == [a.get("period"), b.get("period")]}
    # a sentence that names one of the account's periods and cites nothing of it has a period no reading can prove (the third review of 2026-12-20, P0-1:
    # "2024年末…（到期日为2025年12月31日）为130.0万元" cites the 2025 balance alone, and 2024年末 is the period it writes the figure under)
    unbacked = unbacked_periods(text, cites, contracts, account)
    for row in rows if not unbacked else []:
        if row["at"] or len(declared) == 1:
            proven.add(f"period@a{row['sp']['start']}")
            if row["item"] is not None:
                proven.add(f"period@r{row['ref']}")
        proven |= {f"period@m{m['start']}" for m in row["mentions"]}
    if flow and all(row["at"] for row in rows) and not text_percents(text):
        proven.add("flow")
    # a figure that is no line of the account (a total, a rest, a sum) read under a line's name: the sentence puts it on that line. A figure read with no
    # line words proves its line only where the rules attach no line to it either (a figure written after 乙公司 and read with no line says nothing of it)
    labels = [lab for lab in sorted({_bare(f["line"]) for f in contract.facts if f["role"] == ROLE_COMPONENT and f["line"]}, key=len, reverse=True)
              if lab != account and lab not in account and account not in lab]
    masked = mask_mentions(text, mentions)
    for row in rows:
        words = str(row["r"].get("under_line") or "").strip()
        own = row["item"] is not None and row["item"].get("role") == ROLE_COMPONENT and row["item"].get("basis") != BASIS_DERIVED
        if (own or _other_line_named(contract, (row["item"] or {}).get("line") or "", words, 2) is None) if words else \
                attached_label(masked, row["sp"]["start"], labels) is None:
            proven.add(f"line@a{row['sp']['start']}")
    # a line of the account the sentence names is the line of a figure read as it (or holds one, or is held by one): a reading that leaves the line
    # words empty says nothing about a name the sentence writes without citing it (LINE_NOT_CITED)
    read_lines = [_squash(row["item"].get("line")) for row in rows
                  if row["item"] is not None and row["item"].get("role") == ROLE_COMPONENT and row["item"].get("line")]
    written_names = {_squash(f.get("line")) for f in contract.facts if f.get("role") == ROLE_COMPONENT and _bare(f.get("line"))
                     and not _GENERIC_LINE.match(_bare(f.get("line"))) and _bare(f.get("line")) in text and _bare(f.get("line")) not in account}
    proven |= {f"named@l{n}" for n in written_names if any(n == m or n.startswith(m) or m.startswith(n) for m in read_lines)}
    # the lines a make-up names, per period: the written ones not read as part of another figure, and the cited ones not written
    lines_of = [row for row in rows if row["item"] is not None and row["item"].get("role") == ROLE_COMPONENT
                and row["item"].get("basis") != BASIS_DERIVED and not row["bracketed"] and row["sp"]["start"] not in nested]
    written = {row["ref"] for row in rows}
    for period in sorted({str(row["period"]) for row in lines_of}):
        mine = list({row["ref"]: row["item"] for row in lines_of if str(row["period"]) == period}.values())
        more = [f for f in _cited_components(contract, cites, period) if f.get("ref") not in written and not f.get("nested_in")]
        kids = _prefix_children(mine + more)
        made = sum(float(f["value"]) for f in mine + more if (f.get("id") or f.get("ref")) not in kids)
        base = contract.total(period, BASIS_RAW) if _has(text, _BEFORE_ADJUSTMENT) else None
        base = contract.total(period) if base is None else base
        adjusted = contract.total(period, BASIS_ADJUSTED)
        if base is not None and made <= base + max(0.10 * abs(base), 10000.0):
            proven.add(f"parts@p{period}")
        if adjusted is not None and abs(adjusted - made) <= max(1.0, 0.0005 * abs(adjusted)):
            proven.add(f"basis@p{period}")
    return True, "", frozenset(proven)


def check_reading(claim: Dict[str, Any], reading: List[Dict[str, Any]], contracts: Dict[str, EvidenceContract]) -> Tuple[bool, str]:
    """The agent read a sentence the verifier refused for how it read the prose: for each figure, which cited fact it is, the period
    words and the line the sentence writes it under, and what it is (balance, part, subpart, rest, total, change). Python holds that
    reading to the evidence: every figure is the value of a cited fact (or the rest / a change / a total Python computes again), the period
    the sentence writes AT THAT FIGURE'S PLACE is that fact's, the line written at its place is that fact's, and the arithmetic of the roles
    holds (parts no more than the balance, subparts no more than their part, the rest what is left, a total the sum of its parts). (True, '')
    when it holds and proves the checker wrong about every refusal about reading the sentence has (reading_proofs, PROOF_OF); the figures'
    own refusals (an amount no fact has, a unit, a sign, a percentage) are never cleared here.

    2026-12-18 (docs/agentic-fdd/checks/review_cases.py, all reproduced before the change): the reading was a dict keyed by the written figure,
    so one entry covered a figure written twice; the period words were only required to be somewhere in the sentence, so a reader that copied
    the facts' dates cleared a sentence with its two years swapped; a figure read as 'sum', 'movement' or 'rest' was taken on trust. Now every
    figure is read once per place it is written, the period and line words must be the ones written at that place, and a sum, a change and a
    rest are computed again from the cited facts. Later the same day (AUDIT.md P0) a reading that held still cleared refusals it proved nothing
    about: see reading_proofs. After the second review a proof is of the one thing a refusal is about, so the refusals left are the ones verify_claim
    still raises with this reading held (verify_claim(reading=))."""
    ok, why, _proven = reading_proofs(claim, reading, contracts)
    if not ok:
        return False, why
    held = verify_claim({k: v for k, v in claim.items() if k != "judged"}, contracts, default_account=str(claim.get("account") or ""), reading=reading)
    left = sorted({f["code"] for f in held["findings"] if f["severity"] in ("failed", "review") and f["code"] in JUDGEABLE})
    if left:
        return False, "the reading holds but does not show the checker wrong about " + "; ".join(
            f"{code} (that needs {_PROOF_NEEDS[PROOF_OF[code]]})" for code in left) + (
            "; a reading of the amounts proves nothing of a percentage written beside them: a refusal of a percentage stands until the sentence "
            "is changed" if text_percents(str(claim.get("text") or "")) else "")
    return True, ""


def _states_basis(text: str, stage: str) -> bool:
    """The sentence names a basis: one of the basis words, or a way of writing the figure's own stage."""
    from ..workbook.inspector import CANONICAL_STAGE_LABELS
    from .evidence_contract import BASIS_WORDS
    low = str(text or "").lower()
    variants = [v for name, vs in CANONICAL_STAGE_LABELS if name == stage for v in vs]
    return any(w.lower() in low for w in tuple(BASIS_WORDS) + tuple(variants))


#: what R_PERIOD and R_LINE are (the third review of 2026-12-20, stage 0): "info", recorded beside the verdict in verdict["structural"] and changing nothing, or
#: "review", a finding that holds the sentence for a person (unverified). The switch is kept here, not in config.yml, until the measurement of the review's
#: stage E decides it: flipped, a writer is sent back for every sentence the rules notice, the right ones they notice too.
STRUCTURAL_SEVERITY = "info"


def verify_claim(raw_claim: Dict[str, Any], contracts: Dict[str, EvidenceContract], *, default_account: str = "",
                 index: int = 0, reading: Optional[List[Dict[str, Any]]] = None) -> Dict[str, Any]:
    """`reading`: check_reading's own call, the sentence verified with that reading held (nothing else passes one; a verdict comes in claim["judged"]).

    A sentence the rules verify that writes two different amounts is verified again with each two of them exchanged (the third review of 2026-12-20, A.5:
    40% of the unit tests' verified sentences with two amounts still passed with two exchanged). An exchange that passes too, with neither structural rule
    noticing it, is recorded in verdict["structural"] as SWAP_SURVIVES: the rules cannot tell this sentence from the other, information for a person and the
    measurement, never a refusal (the right sentence of such a pair is noticed with the wrong one). check_reading's own call is not exchanged."""
    out = _verify_claim(raw_claim, contracts, default_account=default_account, index=index, reading=reading)
    if reading is None and out["verdict"] == "verified":
        swaps = _exchanges_that_pass(raw_claim, contracts, default_account, index)
        if swaps:
            out["structural"] = list(out.get("structural") or []) + swaps
    return out


def _exchanges_that_pass(raw_claim: Dict[str, Any], contracts: Dict[str, EvidenceContract], default_account: str, index: int) -> List[Dict[str, Any]]:
    """verify_claim's exchange check: each two amounts of different value exchanged, the sentence verified again (_verify_claim, so nothing is exchanged twice
    and a test's spy on verify_claim does not see them)."""
    text = str(raw_claim.get("text") or "")
    spans = sorted(text_amounts(text), key=lambda s: s["start"])
    out: List[Dict[str, Any]] = []
    for i, x in enumerate(spans):
        for y in spans[i + 1:]:
            if x["end"] > y["start"] or abs(abs(x["value"]) - abs(y["value"])) <= max(x["tolerance"], y["tolerance"]) + 1.0:
                continue
            swapped = text[:x["start"]] + text[y["start"]:y["end"]] + text[x["end"]:y["start"]] + text[x["start"]:x["end"]] + text[y["end"]:]
            other = {k: v for k, v in raw_claim.items() if k != "judged"}
            other["text"] = swapped
            v = _verify_claim(other, contracts, default_account=default_account, index=index)
            if v["verdict"] == "verified" and not any(s.get("code") in ("R_PERIOD", "R_LINE") for s in v.get("structural") or []):
                out.append({"code": "SWAP_SURVIVES", "at": f"a{x['start']}",
                            "message": f"{x['written']} and {y['written']} exchanged, the sentence still passes: {swapped[:160]}"})
    return out


def _verify_claim(raw_claim: Dict[str, Any], contracts: Dict[str, EvidenceContract], *, default_account: str = "",
                  index: int = 0, reading: Optional[List[Dict[str, Any]]] = None) -> Dict[str, Any]:
    """verify_claim without the exchange check."""
    claim = normalize_claim(raw_claim, default_account, index)
    account, text = claim["account"], claim["text"]
    contract = contracts.get(account)
    findings: List[ClaimFinding] = []
    checked: set = set()
    # An agent's reading clears the reading refusals only while it holds: the figures it read are held to this sentence, its periods and its
    # citations again each time (check_reading). A "faithful" with no reading behind it, one a model wrote into its own claim, or one carried
    # to a sentence whose words or citations have since changed, clears nothing (2026-12-18, docs/agentic-fdd/PLAN.md B). A session saved
    # before readings were kept has none: its sentence is back to the refusal, orange, for a person to check.
    # Later the same day (docs/agentic-fdd/review/AUDIT.md P0): a reading bound to another sentence (its `of`) still cleared this one, and a reading
    # that held cleared every refusal of the sentence. Now it must be bound to this sentence (judgement_key) and, when Python kept what the cited facts
    # said when it was held, to the same facts (reading_basis); each refusal is cleared only by a proof of its own kind (reading_proofs, PROOF_OF).
    # The second review the same day: a verdict with no record of what the facts said (no `evidence`) still cleared, and a proof cleared every refusal
    # of its kind in the sentence. Now the record is required, and a proof clears only the refusal about the same figure, period, fact, line or make-up
    # (fail(..., at=)); a refusal of a percentage is never cleared.
    held = False
    proven: frozenset = frozenset()
    judged_now = claim.get("judged") or {}
    if reading is not None:
        held, _why, proven = reading_proofs(claim, reading, contracts)
    elif (judged_now.get("verdict") == "faithful" and isinstance(judged_now.get("figures"), list) and judged_now["figures"]
            and judged_now.get("of") == judgement_key(claim)
            and judged_now.get("evidence") and judged_now.get("evidence") == reading_basis(claim, contracts)):
        held, _why, proven = reading_proofs(claim, judged_now["figures"], contracts)

    def read_wrong(code: str, at: Optional[str]) -> bool:
        """The agent's reading proves the rule misread this refusal: a proof of its kind about what it is about (`at`), or about the sentence when
        it is about no one thing. `at` starting '%' is a percentage, which no reading proves anything about."""
        if not held or code not in JUDGEABLE or (at or "").startswith("%"):
            return False
        return (PROOF_OF.get(code, "") if at is None else f"{PROOF_OF.get(code, '')}@{at}") in proven

    def fail(code: str, dim: str, message: str, contradicts: Optional[bool] = None, *, at: Optional[str] = None) -> None:
        if read_wrong(code, at):
            findings.append(ClaimFinding("BINDING_JUDGED", dim, "info", f"{code}: {message[:200]} (read by the agent, checked by Python)"))
            return
        # a site that knows better than its code says so (AMOUNT_UNMATCHED against a note's own figure contradicts; against nothing it does not)
        grade = "contradicts" if (code in GRADE_CONTRADICTS if contradicts is None else contradicts) else "unsupported"
        findings.append(ClaimFinding(code, dim, "failed", message, grade))

    def info(code: str, dim: str, message: str) -> None:
        findings.append(ClaimFinding(code, dim, "info", message))

    def review(code: str, dim: str, message: str, *, at: Optional[str] = None) -> None:
        """Could not be tested. The claim is not failed and not verified: it waits for a person."""
        if read_wrong(code, at):
            findings.append(ClaimFinding("BINDING_JUDGED", dim, "info", f"{code}: {message[:200]} (read by the agent, checked by Python)"))
            return
        findings.append(ClaimFinding(code, dim, "review", message))

    if contract is None:
        fail("NO_CONTRACT", "citations", f"no evidence contract for account '{account}'")
        return _verdict(claim, findings, {"citations"})
    checked.add("citations")

    # -- citations ---------------------------------------------------------------
    if claim.get("source_version") and claim["source_version"] != contract.source_version:
        fail("STALE_SOURCE", "citations",
             f"the claim was written against source version {claim['source_version']}; the workbook now reads {contract.source_version}")
    cited: List[Dict[str, Any]] = []
    cited_notes: List[Dict[str, Any]] = []
    for ref in claim["cites"]:
        item, owner = _lookup(ref, contracts, account)
        if item is None and contract.note(ref) is not None:
            cited_notes.append(contract.note(ref))           # a note's own figures may be stated when it is cited
            continue
        if item is None:
            fail("UNKNOWN_REF", "citations", f"cited fact '{ref}' does not exist (or is on a hidden sheet)")
            continue
        if item["account"] != account:
            if not claim["cross_account"]:
                fail("WRONG_ACCOUNT", "citations", f"'{ref}' belongs to '{item['account']}', the claim is about '{account}'")
                continue
            # Declaring the claim cross-account lets the fact be cited; it cannot say which account the sentence
            # means by the figure, so a person decides.
            if not any(f.code == "CROSS_ACCOUNT_UNBOUND" for f in findings):
                review("CROSS_ACCOUNT_UNBOUND", "citations",
                       f"'{ref}' belongs to '{item['account']}', the claim is about '{account}'; "
                       "which account the figure describes is not decided here")
        cited.append(item)
    cited_facts = [c for c in cited if c.get("basis") != BASIS_DERIVED]
    cited_derived = [c for c in cited if c.get("basis") == BASIS_DERIVED]
    # -- a figure from a range the agent bound that does not tie to the adjusted balance (agent/explore.py): it is on another basis ---------
    differing = [f for f in cited_facts if f.get("tie") == "differs"]
    if differing:
        checked.add("binding")
        refs = ", ".join(f["ref"] for f in differing[:4])
        stage = differing[0].get("stage") or "another basis"
        if claim["kind"] == "composition":
            review("BASIS_DIFFERS_AS_COMPOSITION", "binding",
                   f"{refs} come from {differing[0].get('where') or 'a bound range'} ({stage}), which does not tie to the adjusted balance: "
                   "it may be cited with its basis, not written as the balance's make-up")
        elif not _states_basis(text, stage):
            review("BASIS_NOT_STATED", "binding",
                   f"{refs} come from {differing[0].get('where') or 'a bound range'} ({stage}), which does not tie to the adjusted balance: "
                   "the sentence must say its basis (管理层口径下, per the management accounts, 审定数...)")
    # A same-tab workpaper may be quoted on its own terms; its presence is not
    # a tie to the authoritative adjusted balance. Check words as well as kind.
    unchecked = [f for f in cited_facts if f.get("adjusted_check") in ("differs", "not_comparable")]
    if unchecked and _has(text, ("构成", "组成", "其中", "主要为", "主要由", "consist", "made up of", "comprise", "of which")) and not _has(text, _BEFORE_ADJUSTMENT):
        f = unchecked[0]
        review("SUPPORT_NOT_TIED", "binding", f"{f['ref']} ({f.get('sheet')}!{f.get('where')}): {f['adjusted_check']} against the adjusted balance. "
               "State what the separate table shows on its own basis, or provide a dated reconciliation before describing the adjusted make-up.")
    claim_periods = set(claim["periods"])
    latest_declared = max(claim_periods) if claim_periods else None
    # An income-statement line is a flow: it covers a period (2026年1-3月, 2025年度), it has no balance date. "目标公司2026年3月31日营业收入为918.6万元"
    # passed every other rule (the figure was the quarter's) and read as a balance sheet line (2026-12-09, a review of the last deck). Only a date written
    # straight against the account's name or a flow word, and not as a period's end ("截至2026年3月31日止三个月"), is refused.
    if str(contract.statement_type or "").upper().startswith("IS") and _FLOW_AT_DATE.search(text.replace(contract.account, "营业收入")):
        fail("FLOW_AS_BALANCE_DATE", "binding", f"{contract.account} is a flow: write the period it covers (2026年1-3月, 2025年度, "
             "the three months ended 31 March 2026), not a balance date")

    amounts, percents = text_amounts(text), text_percents(text)
    if amounts:
        checked.add("amounts")
    if amounts or percents:
        checked.add("coverage")
    if (amounts or percents) and not cited and not cited_notes and not claim["cause_cites"]:
        fail("AMOUNT_UNCITED", "coverage", "the sentence states figures and cites no fact")
    if _INTERNAL_TERMS.search(text):
        fail("INTERNAL_TERMS_IN_TEXT", "format", f"'{_INTERNAL_TERMS.search(text).group(0)}' is a reference or an internal name; "
             "the report states facts, not their refs or bases")
    source_notes = cited_notes + [n for n in (contract.note(r) for r in claim["cause_cites"]) if n is not None]
    note_facts = {n["ref"]: note_figures(n, contract.periods) for n in source_notes}

    # -- the values the citations allow -------------------------------------------------
    allowed: List[Tuple[float, Dict[str, Any], str]] = []        # (abs value, source item, how)
    for f in cited_facts:
        allowed.append((abs(f["value"]), f, "cited"))
    for d in cited_derived:
        if d.get("value") is not None:
            allowed.append((abs(d["value"]), d, "derived"))
    # "按财务口径为-240.4万元，与底稿差异240.4万元" citing the difference: the two totals it is the difference of are its inputs, and the
    # formula shows them; a sentence that quotes them is not made to cite them as well (2026-11-17, refused three rounds)
    by_id = {f.get("id"): f for f in contract.facts}
    for d in cited_derived:
        if d.get("kind") in (KIND_MOVEMENT, KIND_DIFFERENCE, KIND_ANNUALIZED):
            for iid in d.get("inputs") or []:
                f = by_id.get(iid)
                if f is not None and f.get("value") is not None and f.get("role") == ROLE_TOTAL:
                    allowed.append((abs(f["value"]), f, "input_of_cited"))
    by_period: Dict[str, List[Dict[str, Any]]] = {}
    for f in cited_facts:
        if f["role"] == ROLE_COMPONENT:
            by_period.setdefault(f["period"], []).append(f)
        elif f["role"] == ROLE_SUPPORT and not f.get("subtotal"):
            by_period.setdefault(f"{f['period']}|{f.get('table')}", []).append(f)     # one table's lines, never mixed with another's
    for group, parts in by_period.items():
        period = group.split("|")[0]
        # every cited line of a period, and any two or three of them: "土地使用权净值约1.21亿元（一期6105.03万元、二期5999.69万元）"
        # cites the houses of the same table too, and the whole sum was the only one offered (a needless red mark, 2026-11-09)
        subsets = [parts] if len(parts) >= 2 else []
        if 3 <= len(parts) <= 12:
            subsets += [list(c) for k in (2, 3) for c in itertools.combinations(parts, k) if len(c) < len(parts)]
        for chosen in subsets:
            allowed.append((abs(sum(p["value"] for p in chosen)), {"id": "sum(" + ",".join(p["ref"] for p in chosen) + ")",
                                                                  "period": period, "account": account, "line": "", "basis": BASIS_RAW,
                                                                  "role": "sum", "ref": "sum", "value": sum(p["value"] for p in chosen)},
                            "sum_of_cited"))
    for ref_n, figs in note_facts.items():
        for a in figs["amounts"]:
            allowed.append((abs(a["value"]), {"id": f"note:{ref_n}", "ref": ref_n, "account": account, "role": "note", "basis": "note",
                                              "line": "", "period": a.get("period"), "currency": a["currency"], "value": a["value"],
                                              "annualised": bool(a.get("annualised"))}, "note"))
    # "其余8项合计X": Python computes the rest, as it computes the change between two cited lines, so the writer need not cite a figure
    # that no fact carries (two right sentences of a trial were refused AMOUNT_UNMATCHED for writing the remainder the verifier asked for)
    _tw = re.search(r"合计|共计|总计|合共", text)
    _rw = _REST_BEFORE_TOTAL_RE.search(text[:_tw.start()]) if _tw else None
    if _tw and _rw:
        _ra = _rest_analysis(text, amounts, _tw, _rw, contract, claim_periods, set())
        if _ra is not None:
            allowed.append((abs(_ra["expected"]), {"id": "rest", "ref": "rest", "role": "rest", "account": account, "period": _ra["period"],
                                                  "line": "", "basis": BASIS_DERIVED, "value": _ra["expected"], "slack": _ra["slack"]},
                            "implicit_rest"))
    pairs = _consecutive_pairs(cited_facts)
    for a, b in pairs:
        allowed.append((abs(b["value"] - a["value"]), {
            "id": f"movement({a['ref']},{b['ref']})", "period": b["period"], "account": account, "basis": BASIS_DERIVED,
            "role": "movement", "ref": "movement", "periods": [a["period"], b["period"]], "value": b["value"] - a["value"]},
            "implicit_movement"))

    # -- amounts ------------------------------------------------------------------------
    matched_sources: List[Tuple[Dict[str, Any], Dict[str, Any], str]] = []   # (span, source, how)
    others = list(contract.facts) + list(contract.derived)
    # line names as a sentence writes them: a counterparty row is often starred in the tab ("*甲公司"), never in prose; with the
    # star kept, no starred line could be recognised, so a figure put under the wrong counterparty passed (2026-11-08)
    component_labels = sorted({_bare(f["line"]) for f in contract.facts if f["role"] == ROLE_COMPONENT and f["line"]}, key=len, reverse=True)
    for span in amounts:
        target = abs(span["value"])
        currency = _currency_at(text, span["start"], span["end"])
        # the rest of lines written rounded is the total less their rounded figures, off by what the rounding takes (214.4万 written 21.4万
        # after 1.9万 and 1,628元 named, the lines being 1.93万 and 1,628元)
        hits = [(v, s, how) for v, s, how in allowed
                if abs(v - target) <= max(span["tolerance"], s.get("slack", 0.0) if how == "implicit_rest" else 0.0)
                and (s.get("currency") or "CNY") == currency]
        hit = None
        if hits:
            # Two lines can carry the same figure (a loan listed by type and by bank).
            # Prefer the one the sentence attaches the amount to. Then a change for a figure the sentence writes as a change
            # ("较上年减少100万元") and a balance for one it does not, under the period it is written under: a fall to nil is
            # the size of the prior balance, and reading it as that balance put under the later period was a false WRONG_PERIOD.
            mentions_here = period_mentions(text)
            named = attached_label(mask_mentions(text, mentions_here), span["start"], component_labels)
            mention = attached_period(text, span["start"], span["end"], mentions_here)
            as_change = _has(text[max(0, span["start"] - 8):span["start"]], _UP + _DOWN + _CHANGE_CUES)

            def fit(h: Tuple[float, Dict[str, Any], str]) -> Tuple[bool, bool, bool, bool]:
                src = h[1]
                periods = set(src.get("periods") or ([src["period"]] if src.get("period") else []))
                is_change = src.get("role") == "movement" or src.get("kind") == KIND_MOVEMENT
                return (bool(named) and _bare(src.get("line")) == named, as_change == is_change,
                        mention is not None and any(mention_matches(mention, p) for p in periods),
                        not span.get("sign") or ((span["sign"] == "-") == ((src.get("value") or 0) < 0)))
            hit = max(hits, key=fit)                     # max keeps the first of equals, so ties fall back to the order above
        if hit:
            matched_sources.append((span, hit[1], hit[2]))
            if hit[1].get("role") == "note":
                info("NOTE_SOURCED_AMOUNT", "amounts", f"'{span['written']}' is taken from {hit[1].get('ref')}'s text (free text, not a cell): "
                     "a person should read it against the note")
            # Amounts are matched as magnitudes, because prose writes a fall as "减少30万元". A sign the sentence DOES write is
            # held to account: "-130万元" for a balance of +130万 matched before.
            value = hit[1].get("value")
            if span.get("sign") and value is not None and abs(value) > span["tolerance"] and (span["sign"] == "-") != (value < 0):
                say = (f"'{span['written']}' is written as {'negative' if span['sign'] == '-' else 'positive'}, but the cited "
                       f"{hit[1].get('ref')} is {_fmt(value)} yuan")
                if hit[1].get("role") in _LINE_ROLES:     # a deduction line can be shown either way round
                    review("SIGN_UNCLEAR", "amounts", say + "; if the line is a deduction, say so")
                else:
                    fail("SIGN_ERROR", "amounts", say)
            continue
        # a figure within 1% of an allowed one is a miss by a hand-rounded step, not a scale slip: a subset of cited lines that happened to
        # sum to ten times the figure called a 28.0万 for 27.94万 a unit error three rounds running (2026-11-17)
        near_allowed = any(0 < abs(v - target) <= 0.01 * target for v, _s, _h in allowed)
        scaled = None if near_allowed else next(((v, s) for v, s, how in allowed if v and how != "sum_of_cited" and any(
            abs(target - v * 10 ** k) <= max(span["tolerance"], abs(target) * 0.01) for k in (-4, -3, -2, -1, 1, 2, 3, 4))), None)
        if scaled:
            factor = 10 ** round(math.log10(max(target, 1e-9) / max(scaled[0], 1e-9)))
            fail("UNIT_ERROR", "amounts",
                 f"'{span['written']}' is {factor:g}x the cited {scaled[1].get('ref')} "
                 f"({_fmt(scaled[0])} yuan): a unit or scale slip")
            continue
        equal = [o for o in others if o.get("value") is not None and abs(abs(o["value"]) - target) <= span["tolerance"]]
        here = attached_period(text, span["start"], span["end"], period_mentions(text))
        # the same figure sits in other periods too: point at the one in the period the sentence writes it under, else a declared one
        equal.sort(key=lambda o: (not (here is not None and o.get("period") and mention_matches(here, o["period"])),
                                  o.get("period") not in claim_periods))
        elsewhere = equal[0] if equal else None
        stated_in = next((n for n in contract.notes if any(abs(abs(a["value"]) - target) <= span["tolerance"]
                                                          and (a.get("currency") or "CNY") == currency
                                                          for a in note_figures(n, contract.periods)["amounts"])), None)
        # the cited note's own figure one unit of the last digit away ("调减0.3万元" citing a note of -0.4万元): that is the figure to name,
        # not a line that happens to equal the one written (pointing at 办公家具 sent the writer to a line its sentence is not about, a book
        # in the app, 2026-12-07)
        off = next(((ref_n, a) for ref_n, figs in note_facts.items() for a in figs["amounts"] if (a.get("currency") or "CNY") == currency
                    and 0 < abs(abs(a["value"]) - target) <= max(2 * span["tolerance"], 1.0)), None)
        # The same figure, in yuan, is in the databook and the sentence writes it in another currency ("累计借款205.88百万美元" over a note that says
        # 205.88million, "198.87百万美元" over a table of CNY'000). One of the two labels is wrong and the book's is the one a fact stands behind (the
        # deck of 2026-12-11 carried it as an orange sentence, then a reader cleared it). Only where the figure has three digits that say something.
        # What makes it a clash is a figure of the TABLE (a cell the databook gives in yuan, of the period the sentence writes it under), or a note that
        # says in so many words that it is yuan (元, 人民币, CNY, RMB). A note whose figure carries no currency word is yuan only because nothing says
        # otherwise: it cannot lock a sentence red (a review of 1f496ac: a note in "$" and one with 美元 written once for two amounts did).
        twin = None
        if currency != "CNY" and stated_in is None and target >= 100_000 and _significant_digits(span["written"]) >= 3:
            twin = next((o for o in others if o.get("value") is not None and (o.get("currency") or "CNY") == "CNY"
                         and abs(abs(o["value"]) - target) <= span["tolerance"]
                         and (here is None or not o.get("period") or mention_matches(here, o["period"]))), None)
            if twin is None:
                def _marked_yuan(n: Dict[str, Any], a: Dict[str, Any]) -> bool:
                    note_text = str(n.get("text") or "")
                    at = note_text.find(str(a.get("written") or "\0"))
                    return at >= 0 and bool(re.search(r"元|人民币|人民幣|RMB|CNY", note_text[max(0, at - 4):at + len(a["written"]) + 3], re.I))
                twin = next((n for n in contract.notes if any((a.get("currency") or "CNY") == "CNY" and abs(abs(a["value"]) - target) <= span["tolerance"]
                                                              and _marked_yuan(n, a) for a in note_figures(n, contract.periods)["amounts"])), None)
        if twin is not None:
            what = (f"{twin.get('ref')} ({twin.get('account') or ''} {twin.get('period') or ''} {twin.get('line') or twin.get('kind') or 'total'})".replace("  ", " ")
                    if twin.get("value") is not None else f"note {twin.get('ref')}")
            fail("CURRENCY_MISMATCH", "amounts",
                 f"'{span['written']}' is written in {currency}, but the databook has this figure in yuan ({what}): the same number cannot be both. "
                 f"Write it in yuan, or leave the currency as the databook gives it", contradicts=True)
        elif off is not None:
            fail("AMOUNT_UNMATCHED", "amounts",
                 f"'{span['written']}' ({_fmt(target)} yuan) is not what the cited note {off[0]} gives ({off[1]['written']}): write the note's figure",
                 contradicts=True)
        elif elsewhere is not None or stated_in is not None:
            where = (f"it equals {elsewhere.get('ref')} ({elsewhere.get('account')} {elsewhere.get('period')} {elsewhere.get('basis')} "
                     f"{elsewhere.get('line') or elsewhere.get('kind') or 'total'}), which is not cited") if elsewhere is not None else ""
            note = (f"note {stated_in.get('ref')} states it ({str(stated_in.get('text') or '')[:70]!r}), and is not cited either"
                    if stated_in is not None else "")
            fail("AMOUNT_ELSEWHERE", "amounts",
                 f"'{span['written']}' is not what the cited facts say; " + "; ".join(x for x in (where, note) if x)
                 + ("; cite the one the sentence means" if where and note else ""))
        else:
            # A figure the writer made by hand from a rounded one (176.0万 doubled: 352.0万, where Python's annualised figure is 351.9万)
            # was refused the same way three times running; the message did not say that the figure it wanted was in the evidence.
            near = min((o for o in others if o.get("value") and 0 < abs(abs(o["value"]) - target) <= 0.05 * target),
                       key=lambda o: abs(abs(o["value"]) - target), default=None)
            hint = ""
            if near is not None:
                hint = (f"; the nearest figure in EVIDENCE is {near.get('ref')} ({_fmt(abs(near['value']))} yuan, "
                        f"{near.get('line') or near.get('kind') or 'total'}, {near.get('period') or '/'.join(near.get('periods') or [])}): "
                        "write that figure as it is given, and cite it, instead of a figure made by hand")
            else:
                made = min(((v, s) for v, s, how in allowed if how in ("implicit_movement", "implicit_rest") and 0 < abs(v - target) <= 0.01 * target),
                           key=lambda x: abs(x[0] - target), default=None)
                if made is not None:
                    what = "the change between the two cited figures" if made[1].get("role") == "movement" else "what is left of the total"
                    hint = (f"; {what} is {_fmt(made[0])} yuan ({made[0] / 1e4:,.2f}万元): write that figure, not one made by hand "
                            "from rounded ones")
            fail("AMOUNT_UNMATCHED", "amounts",
                 f"'{span['written']}' ({_fmt(target)} yuan) is not accounted for by any cited fact" + hint)

    # -- a note's figure where the tab has the exact one -----------------------------------
    # "2023年在建工程余额1.87亿元" from a note whose author rounded 187,654,321 down: the tab's figure is 1.88亿元 (four sentences
    # across the arms of one trial, 2026-11-09). Held to the tab only for the period the sentence writes it under.
    for span, src, how in matched_sources:
        if how != "note" or (src.get("currency") or "CNY") != "CNY":
            continue
        mention = attached_period(text, span["start"], span["end"], period_mentions(text))
        if mention is None:
            continue
        # the tab's figure of the same thing: a fact the sentence cites, a line the sentence or the note names, or the account's balance
        # where one of them names the account. Any fact of the period one unit away was taken before: "资产管理费截止性调整调减0.4万元"
        # from the cited note was sent to 办公家具 (3,1xx元), the writer wrote 0.3万 as told and was refused for a figure of a line it did
        # not cite; the same in 2025 with 管道 (1.97万), and the account ended marked twice (a book in the app, 2026-12-07)
        said = text + " " + str((contract.note(src.get("ref")) or {}).get("text") or "")
        exact = next((f for f in contract.facts if f.get("value") and mention_matches(mention, f["period"])
                      and abs(abs(f["value"]) - span["value"]) <= max(2 * span["tolerance"], 1.0)      # one unit of the last digit written
                      and abs(abs(f["value"]) - span["value"]) > span["tolerance"]
                      and (any(f is g for g in cited_facts) or (f.get("line") and _bare(f["line"]) and _bare(f["line"]) in said)
                           or (f.get("role") == ROLE_TOTAL and contract.account in said))), None)
        if exact is not None and not any(abs(abs(f["value"]) - span["value"]) <= span["tolerance"] for f in contract.facts
                                         if f.get("value") and mention_matches(mention, f["period"])):
            fail("NOTE_FIGURE_ROUNDED", "amounts",
                 f"'{span['written']}' is the note's rounding; the tab gives {_fmt(exact['value'])} yuan ({exact['ref']}, "
                 f"{exact['period']}): write the tab's figure")

    # -- gain or loss -----------------------------------------------------------------------
    # In an expense account a 损益 line is a loss when positive: "汇兑损益收益530.0万元" for +5,300,000 in 财务费用 was a loss
    # called a gain, and "收益-310.0万元" for a net gain the reverse (2026-11-09 review). A written minus turns the word.
    expense = bool(re.search(r"成本|费用|支出|损失", account)) and not re.search(r"收入|收益|待摊|预提|应付|预付", account)
    for span, src, how in matched_sources:
        if not expense or "损益" not in str(src.get("line") or "") or not src.get("value"):
            continue
        before = text[max(0, span["start"] - 14):span["start"]]
        before = before[max(before.rfind("，"), before.rfind("、"), before.rfind("；")) + 1:]
        says = "gain" if "收益" in before and "损失" not in before else ("loss" if "损失" in before and "收益" not in before else "")
        if not says:
            continue
        if span.get("sign") == "-":
            says = "loss" if says == "gain" else "gain"
        truth = "loss" if src["value"] > 0 else "gain"
        if says != truth:
            fail("GAIN_LOSS_REVERSED", "amounts",
                 f"'{span['written']}' is called a {'gain' if says == 'gain' else 'loss'}, but in this expense account "
                 f"{src.get('ref')} ({_fmt(src['value'])} yuan) is a net {truth}")

    # -- the rest ----------------------------------------------------------------------------
    # "主要包括A、B、C，其余6项合计0.13万元": the rest a D ref sums is what the evidence view did not show. With shown lines
    # left unnamed, the named lines and that rest fall short of the total and "其余" is false (three to four sentences a
    # trial on the client file, 2026-11-09).
    if re.search(r"其余|剩余|余下|其他\s*\d+\s*项|其他各项", text):
        for d in cited_derived:
            if d.get("kind") != KIND_SUM or d.get("value") is None or not d.get("inputs"):
                continue
            inputs = set(d["inputs"])
            named = [f for f in cited_facts if f["role"] == ROLE_COMPONENT and f["period"] == d.get("period")
                     and not f.get("nested_in") and f["id"] not in inputs]
            total = _total_fact(contract, d.get("period"), BASIS_RAW) or _total_fact(contract, d.get("period"))
            if not named or total is None:
                continue
            gap = total["value"] - sum(f["value"] for f in named) - d["value"]
            if abs(gap) > max(0.005 * abs(total["value"]), 1000.0):
                # the lines shown and not named are what the gap is made of (a credit balance among debits, a small line): name them
                cited_ids = {f["id"] for f in cited_facts}
                unnamed = sorted((f for f in contract.facts if f["role"] == ROLE_COMPONENT and f["period"] == d.get("period")
                                  and not f.get("nested_in") and f["id"] not in inputs and f["id"] not in cited_ids
                                  and abs(f.get("value") or 0) >= 100), key=lambda f: -abs(f["value"]))
                listed = "; ".join(f"{f['ref']} {_bare(f['line'])[:24]} {_fmt(f['value'])}" for f in unnamed[:4])
                fail("REST_INCOMPLETE", "arithmetic",
                     f"{d['ref']} sums only the lines the evidence did not show; with the {len(named)} lines named it leaves "
                     f"{_fmt(gap)} yuan of {d.get('period')}'s total unaccounted for: name the other lines or call the rest by "
                     "what it is" + (f". Lines shown and not named: {listed}" if listed else ""), at=f"r{d['ref']}")

    # -- percentages ----------------------------------------------------------------------
    # Bound like an amount: to the period the sentence writes it under, the line it names, and the
    # kind of ratio the words say (a share of the total, or a change between periods). Matching a
    # value anywhere in the cited set let two shares swapped between periods, or a share called a
    # growth rate, pass.
    pct_mentions = period_mentions(text)
    masked_text = mask_mentions(text, pct_mentions)
    line_names = [lab for lab in component_labels if lab != account and lab not in account and account not in lab]
    pct_candidates: List[Dict[str, Any]] = []
    for d in cited_derived:
        if d.get("pct") is not None:
            signed = d["pct"] * 100
            pct_candidates.append({"pct": abs(signed), "signed": signed,
                                   "kind": "share" if d.get("kind") == KIND_SHARE else ("ratio" if d.get("kind") == KIND_RATIO else "change"),
                                   "periods": list(d.get("periods") or [d.get("period")]), "line": d.get("line", ""), "ref": d.get("ref"), "item": d,
                                   "base": d.get("base"), "end": d.get("end")})
    for a_fact, b_fact in pairs:
        if abs(a_fact["value"]) > 0:
            signed = (b_fact["value"] - a_fact["value"]) / abs(a_fact["value"]) * 100
            pct_candidates.append({"pct": abs(signed), "signed": signed, "kind": "change",
                                   "periods": [a_fact["period"], b_fact["period"]],
                                   "line": a_fact["line"] if a_fact["role"] in _LINE_ROLES else "",
                                   "ref": f"movement({a_fact['ref']},{b_fact['ref']})", "item": None,
                                   "base": a_fact["value"], "end": b_fact["value"]})
    # "占应付账款余额的80.0%": a cited line over a cited total of the same period is arithmetic on the citations (five right
    # shares were refused in one paragraph, 2026-11-09)
    totals_by_period = {f["period"]: f for f in cited_facts if f["role"] == ROLE_TOTAL and f.get("value")}
    for f in cited_facts:
        t = totals_by_period.get(f["period"])
        if f["role"] in _LINE_ROLES and t is not None and f is not t:
            share = f["value"] / t["value"] * 100
            pct_candidates.append({"pct": abs(share), "signed": share, "kind": "share", "periods": [f["period"]],
                                   "line": f["line"], "ref": f"share({f['ref']},{t['ref']})", "item": None, "base": None, "end": None})
    share_truths = share_movements(cited_derived)
    for t in share_truths:                    # "占比下降6.2个百分点": the difference of two shares, in points
        pct_candidates.append({"pct": abs(t["value"]) * 100, "signed": t["value"] * 100, "kind": "points", "periods": t["periods"],
                               "line": t["line"], "ref": t["ref"], "item": None})
    sentence_direction = _has(text, _UP) or _has(text, _DOWN)
    sentence_neutral = _has(text, _NEUTRAL_CHANGE)
    previous_end, previous_bound = -1, {}
    percent_kinds: List[Tuple[int, str]] = []          # (where the figure starts, the ratio it was bound to)
    note_pcts = [x for figs in note_facts.values() for x in figs["percents"]]
    for span in percents:
        if not span["points"] and any(abs(abs(span["value"]) - x) <= span["tolerance"] for x in note_pcts):
            continue                                   # a percentage the cited note itself states ("5%工程尾款")
        if any(d.get("zero_denominator") for d in cited_derived):
            fail("PERCENT_ZERO_DENOMINATOR", "arithmetic", f"'{span['written']}' is a change over a zero base; no percentage exists")
            continue
        hits = [c for c in pct_candidates if abs(abs(span["value"]) - c["pct"]) <= span["tolerance"]]
        if not hits:
            shown = ", ".join(f"{c['pct']:.1f}%" for c in pct_candidates)
            fail("PERCENT_UNMATCHED", "arithmetic",
                 f"'{span['written']}' does not match any ratio Python derived from the cited facts"
                 + (f" (they give {shown})" if shown else " (no ratio is cited)")
                 + "; a ratio of two other figures is not one Python derived: cite the derived ratio, or write the two amounts and leave "
                   "the percentage out", contradicts=bool(pct_candidates))
            continue
        mention = attached_period(text, span["start"], span["end"], pct_mentions)
        named = attached_label(masked_text, span["start"], line_names)
        cue = percent_cue(text, span["start"])
        # "占比由2024年末的60.0%降至53.8%": after 至/达 the figure is the next level of the same ratio
        step = bool(previous_bound) and previous_end >= 0 and re.search(r"[至达]", text[previous_end:span["start"]])
        if step:
            named, cue = named or previous_bound.get("line"), cue or previous_bound.get("cue")
        reach_latest = bool(step or (mention and re.search(r"[至达]", text[mention["end"]:span["start"]])))

        def fits(c: Dict[str, Any]) -> Tuple[bool, bool, bool]:
            period_ok = (mention is None or any(mention_matches(mention, p) for p in c["periods"])
                         or (reach_latest and latest_declared is not None and c["periods"][-1] == latest_declared))
            # a ratio the table states is bound by its period and its ref, not by a line the sentence names (its label is no line of the account)
            line_ok = named is None or c["kind"] in ("change", "ratio") or _bare(c["line"]) == named
            # percentage points are the difference of two shares; a percent is a ratio. Neither stands in for the other. A stated ratio may be written as a share of
            # something ("EBITDA占收入的10.2%") and as itself, and is not a change.
            kind_ok = span["points"] == (c["kind"] == "points") and (span["points"] or cue is None or cue == c["kind"] or (c["kind"] == "ratio" and cue == "share"))
            return (period_ok, line_ok, kind_ok)
        best = max(hits, key=fits)
        percent_kinds.append((span["start"], best["kind"]))
        period_ok, line_ok, kind_ok = fits(best)
        if not period_ok:
            other = next((c for c in pct_candidates if c is not best and c["kind"] == best["kind"] and c["line"] == best["line"]
                          and any(mention_matches(mention, p) for p in c["periods"])), None)
            fail("WRONG_PERIOD", "binding",
                 f"'{span['written']}' is written under {mention['text']}, but that ratio is the {', '.join(best['periods'])} one"
                 + (f" ({other['pct']:.1f}% is the figure for {mention['text']}): the periods look swapped" if other is not None else ""),
                 at=f"%{span['start']}")
        if not line_ok:
            fail("WRONG_LINE", "binding", f"the sentence attaches '{span['written']}' to '{named}', but that ratio is {best['line'] or 'the total'}'s",
                 at=f"%{span['start']}")
        if not kind_ok:
            names = {"share": "share of the total", "change": "change between periods", "points": "difference of two shares in percentage points",
                     "ratio": "ratio the table states"}
            written_as = "percentage points" if span["points"] else ("a percentage" if cue is None else f"a {names[cue]}")
            fail("WRONG_OPERATION", "arithmetic",
                 f"'{span['written']}' is written as {written_as}, but the cited ratio is the {names[best['kind']]}")
        base, end = best.get("base"), best.get("end")
        if best["kind"] == "change" and base is not None and (base < 0 or (end is not None and base * end < 0)):
            fail("PERCENT_OVER_SIGN_CHANGE", "arithmetic",
                 f"'{span['written']}' is a change over a negative base or across a change of sign ({_fmt(base)} to {_fmt(end)} yuan): "
                 "such a percentage means nothing; state the two amounts")
            previous_end, previous_bound = span["end"], {"line": named, "cue": cue}
            continue
        if period_ok and line_ok and kind_ok:
            signed, slack = best["signed"], span["tolerance"]
            if span["sign"] == "-" and signed > slack:
                fail("SIGN_ERROR", "arithmetic",
                     f"'{span['written']}' is written as negative, but the cited {names_of(best)} is +{signed:.1f}%"
                     + (" (a share of the total is not negative; a fall is written as 下降 or 降至)" if best["kind"] == "share" else ""))
            elif span["sign"] == "+" and signed < -slack:
                fail("SIGN_ERROR", "arithmetic", f"'{span['written']}' is written as positive, but the cited {names_of(best)} is {signed:.1f}%")
            # An unsigned share of a deduction line (a provision against the receivable) is its magnitude:
            # "坏账准备占比27.3%" is how it is written, and "-27.3%" is also right. Only an explicit sign is held to account.
            elif (not span["sign"] and best["kind"] in ("change", "points", "ratio") and signed < -slack
                  and not sentence_direction and not sentence_neutral):
                review("PERCENT_SIGN_UNSTATED", "arithmetic",
                       f"'{span['written']}' " + ("is negative" if best["kind"] == "ratio" else "fell") + f" ({signed:.1f}%) but the sentence states neither a minus sign nor a direction")
            if best["kind"] == "share" and named is None:
                review("LINE_UNBOUND", "binding", f"'{span['written']}' is a share but the sentence does not say of which line")
            if best["kind"] in ("share", "ratio") and mention is None and not step and len(claim_periods) > 1:
                review("PERIOD_UNBOUND", "binding",
                       f"'{span['written']}' is not written under any period and the claim declares {len(claim_periods)}", at=f"%{span['start']}")
        previous_end, previous_bound = span["end"], {"line": named, "cue": cue}
    for d in cited_derived:
        if d.get("kind") == KIND_MOVEMENT and not d.get("valid", True) and any(c["item"] is d for c in pct_candidates):
            fail("MOVEMENT_NOT_PERMITTED", "binding", f"{d['ref']}: {d.get('invalid_reason')}{_movement_remedy(contract, d)}")

    # -- binding: periods -------------------------------------------------------------------
    note_dates = [d for figs in note_facts.values() for d in figs["dates"]]
    for mention in period_mentions(text):
        if any((d["year"], d.get("month"), d.get("day")) == (mention["year"], mention.get("month"), mention.get("day")) for d in note_dates):
            continue                                   # a date the cited note itself states (an event, not a reporting period)
        if mention["kind"] == "year" and any(mention["year"] in figs["years"] for figs in note_facts.values()):
            continue                                   # a year the note names ("2025审计费"), not a period the claim reports
        if claim_periods and not any(mention_matches(mention, p) for p in claim_periods):
            have = next((p for p in contract.periods if mention_matches(mention, p)), None)
            total = _total_fact(contract, have) if have else None
            way = (f": the account has a {have} figure ({total['ref']}, {total['value'] / 1e4:,.2f}万元), so add {have} to the claim's "
                   f"periods and cite {total['ref']}, or take the period out of the sentence" if total is not None
                   else ": the evidence has no figure for it, take it out of the sentence" if have is None else "")
            fail("WRONG_PERIOD", "binding",
                 f"the text names '{mention['text']}', which is not among the periods this claim declares ({', '.join(sorted(claim_periods))}){way}",
                 at=f"m{mention['start']}")
        elif not claim_periods:
            fail("PERIODS_UNDECLARED", "binding", "the sentence names a period but the claim declares none")
            break
    # A movement into an earlier period, written without that period, reads as the change to the latest balance: "较2024年12月
    # 31日减少120.00万元" after the March 2026 balance quoted the 2025-on-2024 change (client file, 2026-11-09).
    mentioned = period_mentions(text)
    latest_period = contract.periods[-1] if contract.periods else None
    for d in cited_derived:
        end = (d.get("periods") or [None])[-1]
        if (d.get("kind") == KIND_MOVEMENT and end and latest_period and end != latest_period
                and _has(text, _UP + _DOWN + _CHANGE_CUES) and not any(mention_matches(m, end) for m in mentioned)
                and not _inside_named_range(text, mentioned, end)):
            begin = (d.get("periods") or [None])[0]
            example = f" (e.g. {_cn_period(end)}较{_cn_period(begin)}…)" if begin else ""
            fail("MOVEMENT_END_UNSTATED", "binding",
                 f"{d['ref']} is the change into {end}, but the sentence does not name {end}: a reader takes it as the change to the "
                 f"latest balance; name the period it ends in{example}", at=f"r{d['ref']}")
    for item in cited:
        periods = set(item.get("periods") or ([item["period"]] if item.get("period") else []))
        if claim_periods and periods and not periods <= claim_periods:
            fail("WRONG_PERIOD", "binding",
                 f"'{item.get('ref')}' is from {', '.join(sorted(periods))}; the claim declares {', '.join(sorted(claim_periods))}", at=f"r{item.get('ref')}")
    # Each amount belongs to the period the SENTENCE puts it under. Checking only that the amount is
    # somewhere in the cited set and the period somewhere in the declared set lets "2024年末130万元,
    # 2025年末100万元" pass when the two figures are the other way round.
    mentions = period_mentions(text)
    if mentions or matched_sources or cited:
        checked.add("binding")
    for span, source, _how in matched_sources:
        src_periods = set(source.get("periods") or ([source["period"]] if source.get("period") else []))
        if not src_periods:
            continue
        # a change is the movement that starts where 较 puts its base (the third feedback on 126e613, 2026-12-21, T4). Both ends of a movement were taken for the period the
        # amount is written under, so 较2025年末增加30.0万元 held for the change from 2024 to 2025. A period a change is measured from (较…) is no period it is written under
        # (_single_period), and it is the movement's start.
        # NOT DONE, T5, tried and measured the same day: that a change is written under the period it ENDS in, unless another amount stands between the period and it (the
        # feedback's trial `end`). It refuses 应收账款2024年末增加30.0万元, which is wrong, and also what is right: 自2024年末以来/起增加30.0万元, 2025年末余额130.0万元，与2024年末相比增加
        # 30.0万元, and the sentence Python writes itself in English, "This was an increase of CNY0.3 million from 31 December 2024." (the period is after the amount, and
        # `from` is not a word _BASE_CUE holds), which _seed_claims then dropped from the paragraph without a word (test_agent_workflow, the gate). What lets those through is
        # a list of the words that start a change (自/从/由, 以来/起, 与…相比, from/since/compared with), which the feedback asked not to add here: the decision is the owner's,
        # and the rows of both kinds are in test_verifier_corpus (a_change_written_under_the_period_it_starts_in is the one that waits).
        move = _movement_ends(source)
        if move is not None:
            base = _change_base(text, span["start"], mentions)
            # a base the claim does not declare is refused where the periods are checked (the text names a period the claim does not declare): one finding of the one error
            if base is not None and not mention_matches(base, move[0]) and (not claim_periods or any(mention_matches(base, p) for p in claim_periods)):
                fail("WRONG_PERIOD", "binding", f"'{span['written']}' is written as the change from {base['text']}, but the change it matches is from {move[0]} to {move[1]}",
                     at=f"a{span['start']}")
                continue
        mention = attached_period(text, span["start"], span["end"], mentions)
        two = _two_periods(text, span["start"], mention, mentions, contract.periods) if mention is not None else None
        if two:
            review("PERIOD_UNBOUND", "binding", f"'{span['written']}' is written after {two[0]['text']} and after {two[1]['text']} in a bracket: two periods for one amount; "
                   "write the one it is of next to it", at=f"a{span['start']}")
            continue
        if mention is None:
            # "较2025年末减少187.6万元，主要系当期净利润-187.6万元": 当期 and the change from an earlier period's end are the latest period
            latest_said = (re.search(r"(?:当期|本期|本年度?|报告期|期内)[^，,。；;]{0,8}$", text[:span["start"]])
                           or any(m["end"] <= span["start"] and re.search(r"(?:较|比|相比|相较|对比)\s*$", text[max(0, m["start"] - 3):m["start"]])
                                  and _has(text[m["end"]:span["start"]], _UP + _DOWN) and "。" not in text[m["end"]:span["start"]]
                                  for m in mentions))
            if latest_said and source.get("period") == latest_declared:
                continue
            if len(claim_periods) > 1 and source.get("role") in (ROLE_TOTAL, ROLE_COMPONENT, ROLE_SUPPORT, "sum"):
                review("PERIOD_UNBOUND", "binding",
                       f"'{span['written']}' is not written under any period and the claim declares {len(claim_periods)}; "
                       f"put the period next to each amount, or write one claim per period ({source.get('ref')} is the {', '.join(sorted(src_periods))} figure)",
                       at=f"a{span['start']}")
            continue
        if any(mention_matches(mention, p) for p in src_periods):
            continue
        if re.search(r"(?:上年|去年)(?:同期|末|度)?(?:余额|金额)?(?:为|是|约为|达到?)?\s*[负-]?\s*$", text[max(0, span["start"] - 14):span["start"]]):
            # "较上年增加264.3万元（上年为负30.9万元）": 上年 is the period before the one the sentence is about, so the amount written after it is that
            # period's. It was read as the sentence's own period and refused WRONG_PERIOD (a right sentence blocked a client deck, 2026-12-10).
            before = [contract.periods[i - 1] for i, p in enumerate(contract.periods) if i and mention_matches(mention, p)]
            if any(q in src_periods for q in before):
                continue
        between = text[mention["end"]:span["start"]]
        if (source.get("annualised") or source.get("kind") == KIND_ANNUALIZED) and _has(between, _ANNUAL_WORD) and (
                re.search(r"[，,；;]", between) or any(mention["end"] <= sp2["start"] < span["start"] for sp2 in text_amounts(text))):
            # "高于2025年度4,003.5万元，可能主要因折旧摊销年化3,499.5万元": 年化 after the year's own amount labels this one the part-year's annualised
            # figure, which is what it matched (a right sentence refused WRONG_PERIOD, a book in the app, 2026-12-07). "2025年度年化…" with
            # nothing between still puts it under 2025.
            continue
        if re.search(r"[至达]", between) and source.get("period") == latest_declared and any(mention["end"] <= sp2["start"] < span["start"] for sp2 in text_amounts(text)):
            # "由2024年末的100万元增至130万元": the amount after 至 is the later period, when another amount stands between the period and it, which the period then belongs to.
            # Until the third feedback on 126e613 (2026-12-21, T6) the word alone was enough, and 2024年末应收账款余额达130.0万元 (the 2025 balance written under 2024年末) passed with 达.
            # Known cost, measured the same day and left as it is (the feedback's rule): the period after its own amount (从100.0万元（2024年末）增至130.0万元) or with no amount
            # near it (自2024年末起增至130.0万元) has no amount between, and these two right sentences are refused; they are the tests that wait in test_verifier_corpus.
            continue
        if re.search(r"[由从]\s*(?:的)?\s*$", text[max(0, span["start"] - 4):span["start"]]) and \
                re.match(r"\s*(?:增加|减少|上升|下降|回升|回落|下滑|增|降|减|升)[至到]", text[span["end"]:span["end"] + 6]) and \
                any(mention_matches(mention, p) and p > str(source.get("period") or "") for p in contract.periods):
            continue                                    # "2024年由2.50亿元增至4.80亿元": the amount after 由 is where the year began
        other = next((f for f in cited_facts if f is not source and mention_matches(mention, f["period"])), None)
        if other is not None and abs(abs(other["value"]) - abs(span["value"])) > span["tolerance"]:
            fail("WRONG_PERIOD", "binding",
                 f"'{span['written']}' is written under {mention['text']}, but the cited {other['period']} figure is "
                 f"{abs(other['value']) / 1e4:,.2f}万元 and this amount is the {source['period']} one: the periods look swapped", at=f"a{span['start']}")
        else:
            fail("WRONG_PERIOD", "binding",
                 f"'{span['written']}' is written under {mention['text']}, but the fact it matches is from {', '.join(sorted(src_periods))}",
                 at=f"a{span['start']}")

    # -- composition on the tab's basis --------------------------------------------------------
    # "由A和B构成" over every detail line of a period says they make up the balance. When the deck's balance is adjusted and the
    # lines are the tab's own, they add up to the tab's total, not to it; within the detail check's tolerance that passed before
    # (the ten-case review, 2026-11-08: retained earnings, 9.2万 of adjustments).
    # "其中A-60.0万元，B-9.0万元" naming every line is the same statement (every trial on the client file stated retained
    # earnings this way after the adjusted balance, 2026-11-09/10); a sentence that says the lines are before the adjustments
    # ("（未经调整）") states it rightly and was refused before
    if _has(text, ("构成", "组成", "其中", "consist", "made up of", "comprise", "of which")) and \
            not _has(text, _BEFORE_ADJUSTMENT):
        by_p: Dict[str, List[Dict[str, Any]]] = {}
        for f in cited_facts:
            if f["role"] == ROLE_COMPONENT:
                by_p.setdefault(f["period"], []).append(f)
        for period, parts in by_p.items():
            every = [f for f in contract.facts if f["period"] == period and f["role"] == ROLE_COMPONENT]
            adjusted = contract.total(period, BASIS_ADJUSTED)
            if adjusted is None or len(parts) < len(every):
                continue
            if (contract.permissions.get(period) or {}).get("detail_basis") == "ambiguous":
                continue            # the lines miss the total because some contain others, not because of an adjustment: nothing to say about the basis
            gap = adjusted - sum(f["value"] for f in parts)
            if abs(gap) > max(1.0, 0.0005 * abs(adjusted)):
                fail("COMPOSITION_BASIS", "binding",
                     f"{period}: the lines named are the tab's own and add up to {_fmt(adjusted - gap)} yuan, not to the balance of "
                     f"{_fmt(adjusted)} (a difference of {_fmt(gap)}, the adjustments): say they are before the adjustments, or do not "
                     "call them its make-up", at=f"p{period}")

    # A make-up cannot be larger than what it makes up. "余额主要为仓库建造成本及土地成本，另有预提成本" over a balance of 4.86万 named lines of
    # 24,866万 and 5,850万: the lines were the tab's, before an adjustment that took most of the account away (a trial on four books,
    # 2026-11-17, found two such sentences unmarked). Lines nested in another are parts of it and are not counted; credit balances and
    # accumulated depreciation count with their sign, so naming them as well makes the sum right.
    if _has(text, ("主要为", "主要由", "主要构成", "构成", "组成", "其中", "包括")) and not re.search(r"其余|剩余|余下", text):
        named_lines: Dict[str, List[Dict[str, Any]]] = {}
        # the lines the sentence writes a figure for, and the lines it cites: "余额主要为仓库建造成本及土地相关成本，另有预提成本4.9万元"
        # writes one figure and cites three lines of 24,866万, 5,850万 and 4.86万 over a balance of 4.86万
        every = [(None, f, "cited") for f in cited_facts] + list(matched_sources)
        kids = _prefix_children([src for _s, src, _h in every if src.get("role") == ROLE_COMPONENT])
        in_bracket = {(src.get("id") or src.get("ref")) for span, src, _h in matched_sources
                      if span is not None and any(b0 <= span["start"] < b1 for b0, b1 in _bracket_spans(text))}
        in_bracket |= _lines_put_under_another(text, matched_sources, cited_facts)
        for _span, src, _how in every:
            ident = src.get("id") or src.get("ref")
            if (src.get("role") == ROLE_COMPONENT and src.get("basis") != BASIS_DERIVED and not src.get("nested_in")
                    and ident not in kids and ident not in in_bracket and src.get("period")):
                bucket = named_lines.setdefault(src["period"], [])
                if all(ident != (x.get("id") or x.get("ref")) for x in bucket):
                    bucket.append(src)
        for period, parts in sorted(named_lines.items()):
            inside = _exact_parts(parts, [f for f in contract.facts if f["period"] == period and f["role"] == ROLE_COMPONENT])
            parts = [f for f in parts if (f.get("id") or f.get("ref")) not in inside]
            if len(parts) < 2:
                continue
            base = (_total_fact(contract, period, BASIS_RAW) or {}).get("value") if _has(text, _BEFORE_ADJUSTMENT) else None
            if base is None:
                base = contract.total(period)
            if base is None or base <= 0:
                continue
            made = sum(f["value"] for f in parts)
            if made > base + max(0.10 * base, 10000.0):
                tab = contract.total(period, BASIS_RAW)
                own = (f" (the tab's own total for {period}, before the adjustments, is {tab / 1e4:,.2f}万元: lines like these are from it)"
                       if tab is not None and abs(tab - base) > max(1.0, 0.0005 * abs(base)) else "")
                fail("COMPOSITION_EXCEEDS_BALANCE", "binding",
                     f"{period}: the {len(parts)} lines named add up to {made / 1e4:,.2f}万元, more than the balance of {base / 1e4:,.2f}万元{own}, "
                     "so they cannot be what it is made of. Lines that offset them are not named (credit balances, accumulated depreciation, "
                     "an adjustment), or they are the tab's own before an adjustment: name the offsetting lines too, say they are the tab's "
                     "own (工作簿明细（未经调整）), or name fewer lines and do not call them its make-up", at=f"p{period}")

    # -- binding: basis, line, permissions ----------------------------------------------------
    # A sentence may quote a total the deck did not adopt only when it is describing the gap itself: it states the
    # difference Python computed. Calling the claim a "difference" does not do that.
    quotes_gap = any(src.get("basis") == BASIS_DERIVED and src.get("kind") == KIND_DIFFERENCE for _s, src, _h in matched_sources)
    for span, source, how in matched_sources:
        if (source.get("role") == ROLE_TOTAL and source.get("basis") != BASIS_RAW and not quotes_gap
                and not (contract.permissions.get(source["period"]) or {}).get("describe_total", True)):
            fail("TOTAL_NOT_DESCRIBABLE", "binding",
                 f"{source['period']}: the tab and Financials disagree and no rule chose between them; state the difference, not either figure as the balance")
        if source.get("basis") == BASIS_RAW and source.get("role") == ROLE_TOTAL and not quotes_gap:
            perm = contract.permissions.get(source["period"]) or {}
            overridden = any(c.get("overridden") for c in contract.checks if c["period"] == source["period"])
            if overridden or not perm.get("describe_total", True):
                fail("WRONG_BASIS", "binding",
                     f"'{span['written']}' is the tab's own total for {source['period']}, which the deck replaced with Financials; quote the statement figure")
        if source.get("role") == ROLE_COMPONENT:
            perm = contract.permissions.get(source["period"]) or {}
            basis = perm.get("detail_basis", "tied")
            tab_total = _tab_detail_total(contract, source["period"]) if basis == "untied" else None
            if basis == "untied" and tab_total is not None and _has(text, _BEFORE_ADJUSTMENT):
                # The deck's total replaced the tab's and the lines were not updated: they add up to the tab's own total, and the
                # sentence says that is what they are. (The composition rule asks for exactly this wording; refusing it here too
                # left a trial's sentence unfixable, 2026-11-17.)
                if not any(f.code == "DETAIL_BEFORE_ADJUSTMENT" and source["period"] in f.message for f in findings):
                    info("DETAIL_BEFORE_ADJUSTMENT", "binding",
                         f"{source['period']}: the lines are the tab's own and add up to its own total ({_fmt(tab_total)} yuan), which the "
                         "deck replaced; the sentence says they are before the adjustments")
            elif basis in ("untied", "none"):
                message = (f"the tab's detail for {source['period']} does not add up to the account total; it may not be used to explain it")
                if tab_total is not None:
                    message += (f". The lines are the tab's own and add up to its total of {_fmt(tab_total)} yuan: they may be quoted "
                                "as the workbook's detail before the adjustments (write it, e.g. 工作簿明细（未经调整）), not as what makes "
                                "up the account's balance")
                else:
                    message += (". The lines add up to no total of the tab's either: do not list them; write the account's balance, the difference "
                                "from the tab where there is one, and say the detail is not provided (明细未提供)")
                if not any(f.code == "DETAIL_NOT_PERMITTED" and f.message == message for f in findings):
                    fail("DETAIL_NOT_PERMITTED", "binding", message)
            elif basis == "ambiguous" and not any(f.code == "DETAIL_NESTING_UNKNOWN" for f in findings):
                info("DETAIL_NESTING_UNKNOWN", "binding",
                     f"{source['period']}: the lines do not sum to the total as a flat list and their nesting is not known; "
                     "the figures are the tab's, the sentence may not claim they add up to the account total")
    for span, source, how in matched_sources:
        if how == "implicit_movement":
            later = (source.get("periods") or [source.get("period")])[-1]
            if not (contract.permissions.get(later) or {}).get("compute_movement"):
                fail("MOVEMENT_NOT_PERMITTED", "binding",
                     f"{later}: a movement is not computed for this period "
                     + "; ".join((contract.permissions.get(later) or {}).get("reasons") or []))
    # a detail row carrying the account's own name is the account, not a component of it
    labels = [lab for lab in component_labels if lab != account and lab not in account and account not in lab]
    for span, source, _how in matched_sources:
        named = attached_label(mask_mentions(text, period_mentions(text)), span["start"], labels)
        own = str(source.get("line") or "").lstrip("*＊ ").strip()
        written_own = own and (own in text[max(0, span["start"] - 60):span["start"]]
                               or any(own[-k:] in text[max(0, span["start"] - 24):span["start"]] for k in range(4, min(len(own), 12) + 1))
                               or _short_name_before(own, text, span["start"], named or ""))
        if named and source.get("role") == ROLE_COMPONENT and source.get("line") and _bare(source["line"]) != named and not written_own:
            own_line = next((f for f in contract.facts if f["role"] == ROLE_COMPONENT and f["period"] == source.get("period")
                             and _bare(f.get("line")) == named and f["basis"] == source.get("basis")), None)
            fail("WRONG_LINE", "binding",
                 f"the sentence attaches '{span['written']}' to '{named}' but cites the '{source['line']}' figure"
                 + (f"; '{named}' is {own_line['ref']} ({_fmt(own_line['value'])} yuan): cite that for it, and cite the lines under it separately"
                    if own_line is not None else ""), at=f"a{span['start']}")
    # A line the sentence names must have a figure behind it. Two lines that
    # happen to add up to the cited total are not thereby cited.
    masked, cited_lines = text, {_bare(f["line"]) for f in cited_facts if f["role"] in _LINE_ROLES} | {
        _bare(d.get("line")) for d in cited_derived if d.get("line")}
    figure_starts = [x["start"] for x in amounts + percents]
    # The sentence makes a line-level statement when it cites a line's figure or share, or says so ("其中", "占比").
    # Otherwise a name is a counterparty mentioned in passing, and so is any name on the cause side of a clause
    # ("due to 甲公司's late rent"): the rule bites where a figure sits right after the name.
    line_level = bool(cited_lines) or _has(text, _COMPOSITION_CUES)
    for label in labels:
        if _GENERIC_LINE.match(label):
            continue        # 原值, 直线法: words a sentence uses for what they mean, not a line it must cite (2026-11-09)
        position = masked.find(label)
        if position >= 0:
            masked = masked.replace(label, " " * len(label))
            if label in _VERB_LINE and _used_as_verb(text, label):
                continue
            attached = any(0 <= start - (position + len(label)) <= 14 for start in figure_starts)
            as_cause = _name_on_cause_side(text, position, position + len(label))
            about_note = any(label in str(n.get("text") or "") for n in source_notes)
            has_figure = label in cited_lines or any(l.endswith("-" + label) or l.endswith("－" + label) for l in cited_lines)
            if not has_figure:           # "主要为银行存款-人民币户，其中A账户…，B账户…": the group is named and its accounts are cited
                group = {f.get("ref") for f in contract.facts if f["role"] == ROLE_COMPONENT and _bare(f.get("line")) == label}
                has_figure = any(f.get("nested_in") in group for f in cited_facts)
            if not has_figure and not about_note and (attached or (line_level and not as_cause)):
                fail("LINE_NOT_CITED", "binding", f"the sentence names '{label}' but cites none of its figures" + _line_remedy(contract, label, claim_periods),
                     at=f"l{_squash(label)}")
    if _has(text, _NIL):
        # the period a nil word is about is the one written before it: "2024年12月31日应付账款余额为0元，2025年12月31日增至281.1万元" calls
        # 2024 nil, and refusing it for 2025 (a Financials period) was a refusal of a right sentence
        about = set()
        all_mentions = period_mentions(text)
        for word in _NIL:
            for at in (m.start() for m in re.finditer(re.escape(word), text, re.I)):
                near = [m for m in all_mentions if m["end"] <= at and "。" not in text[m["end"]:at]]
                if near:
                    last = max(near, key=lambda m: m["end"])
                    about |= {p for p in (claim_periods or contract.periods) if mention_matches(last, p)}
                else:
                    about |= set(claim_periods or contract.periods)
        for p in sorted(about):
            if p in contract.permissions and not contract.permissions[p].get("state_nil_or_first_arose", True):
                total = contract.total(p)
                tf = _total_fact(contract, p)
                diff = next((x for x in contract.derived if x.get("kind") == KIND_DIFFERENCE and p in (x.get("periods") or [x.get("period")])), None)
                # "财务报表口径应付账款余额为0元，底稿明细合计为6.0万元，差异6.0万元": the deck's own balance is nil, the sentence cites it and
                # states the difference from the tab. That is the way out this refusal names; it refused that sentence three runs in a row on two
                # books (2026-11-17) because 0元 is a nil word.
                cited_refs = {str(c.get("ref")) for c in cited}
                if (total is not None and abs(total) <= 1.0 and tf is not None and tf["ref"] in cited_refs and diff is not None
                        and diff["ref"] in cited_refs and diff.get("value") is not None
                        and any(abs(abs(a["value"]) - abs(diff["value"])) <= a["tolerance"] for a in amounts)):
                    info("NIL_AS_DECK_BALANCE", "binding", f"{p}: the deck's balance is nil and the sentence states the difference from the tab")
                    continue
                way = (f": the deck's balance for {p} is {total / 1e4:,.2f}万元" + (f" ({tf['ref']})" if tf else "")
                       + "; state that balance" + (f" and the difference from the tab ({diff['ref']})" if diff else "")
                       + ", and do not say the account was nil or first arose" if total is not None else "")
                fail("NIL_NOT_PERMITTED", "binding",
                     f"{p}: the deck's total for this period comes from Financials; the account may not be called nil / first arisen from the tab{way}")
                break

    # -- direction ---------------------------------------------------------------------------
    # Each direction word describes ONE quantity: the amount (a movement Python computed from cited
    # facts) or the line's share of the total (two cited shares). The word is checked against that
    # quantity's own sign, never the other's: an amount can rise while its share falls. A word on the
    # cause side of a clause ("主要系回款增加所致") describes the cause, which the cause check owns.
    up, down = _has(text, _UP), _has(text, _DOWN)
    if percents or up or down or cited_derived or _has(text, _ANNUAL_ANY):
        checked.add("arithmetic")
    amount_truths = [{"line": "", "value": d["value"], "ref": d["ref"], "periods": list(d.get("periods") or []),
                      "magnitude": _size_change(d.get("base"), d.get("end"), d["value"])}
                     for d in cited_derived if d.get("kind") == KIND_MOVEMENT and d.get("value") is not None]
    amount_truths += [{"line": a["line"] if a["role"] in _LINE_ROLES else "", "value": b["value"] - a["value"],
                       "ref": f"movement({a['ref']},{b['ref']})", "periods": [a["period"], b["period"]],
                       "magnitude": _size_change(a["value"], b["value"], b["value"] - a["value"])} for a, b in pairs]
    if True:
        # the sentence decides how a deduction line's share is read: a minus sign on any percentage means signed,
        # none means its size (as an unsigned share is accepted as the size above)
        written_signed = any(x["sign"] == "-" for x in percents)
        direction_shares = [t if written_signed else {**t, "value": t["magnitude"]} for t in share_truths]
        note_signs = {sg for figs in note_facts.values() for sg in figs["signs"]}
        if str(contract.statement_type or "") in ("IS_BRIDGE", "BS_BRIDGE"):
            # A QoE/NAV table states the direction of an adjustment by its sign (-411.8 is a 调减, 43.2 a 调增), and the page's brief asks the writer to say the direction. With
            # no note and no movement to back "均为调减项" it was refused DIRECTION_UNSUPPORTED, in two real runs (2026-12-14, 2026-12-15). The adjustment lines the sentence
            # cites back it when they all point the same way; lines of both signs back neither word (the sentence is checked as before: a person says which is which).
            lines_cited = {_sign(f["value"]) for f in cited_facts if f.get("role") == ROLE_COMPONENT and f.get("value") is not None and _sign(f["value"])}
            if len(lines_cited) == 1:
                note_signs = note_signs | lines_cited
            # a sentence of both signs ("调增税金…43.2万元，调减计提…411.8万元", or "溢价…，调减固定资产账面价值-116元") is backed word by word: each 调增/调减 on the line it names,
            # whose own figure has that sign. Five runs of cfd4a05 (2026-12-15): the page's considerations sentence refused in four, the QoE adjustments in one, all right.
            note_signs = note_signs | _adjustment_words_bound(text, [(sp, src) for sp, src, _h in matched_sources])
        counter ={a for n in contract.notes for m in re.finditer(r"对方科目[：:]([^）)；;]+)", str(n.get("text") or ""))
                   for a in re.split(r"[、,，]", m.group(1)) if a.strip()}
        counter |= {str(f.get("from_account")) for f in contract.facts if f.get("from_account")}
        counter = sorted((a.strip() for a in counter if a.strip() and a.strip() != account), key=len, reverse=True)
        direction_text = text
        if str(contract.statement_type or "") in ("IS_BRIDGE", "BS_BRIDGE"):
            direction_text = _mask_adjustment_names(text, [f.get("line") for f in contract.facts])
        for finding in verify_directions(direction_text, line_names, amount_truths, direction_shares, percent_kinds, note_signs, counter):
            {"failed": fail, "review": review}[finding[0]](*finding[1:])
    for d in cited_derived:
        if d.get("kind") == KIND_MOVEMENT and not d.get("valid", True) and not any(f.code == "MOVEMENT_NOT_PERMITTED" for f in findings):
            fail("MOVEMENT_NOT_PERMITTED", "binding", f"{d['ref']}: {d.get('invalid_reason')}{_movement_remedy(contract, d)}")
        if d.get("kind") in (KIND_SHARE, KIND_SUM, KIND_DIFFERENCE, KIND_ANNUALIZED, KIND_RATIO) and not d.get("valid", True):
            fail("DERIVED_NOT_VALID", "binding", f"{d['ref']}: {d.get('invalid_reason')}")

    # -- annualisation ---------------------------------------------------------------------------
    if _has(text, _ANNUAL_ANY):
        annual = [d for d in cited_derived if d.get("kind") == KIND_ANNUALIZED] + [
            src for _span, src, _how in matched_sources if src.get("annualised")]       # a remark's own annualised value
        if not annual:
            fail("ANNUALIZATION_UNSUPPORTED", "arithmetic", "the sentence speaks of an annual figure and cites no annualised fact")
        else:
            if not _has(text, _ANNUAL_WORD):
                fail("ANNUALIZATION_UNLABELLED", "arithmetic", "an annualised figure must be called annualised (年化), not a full-year figure")
            if _has(text, _FORECAST_WORD) and not claim["inference"]:
                fail("ANNUALIZED_AS_FORECAST", "arithmetic", f"a linear annualisation is not a forecast ({LINEAR_ANNUALIZATION_NOTE})")

    # -- names ----------------------------------------------------------------------------------------
    for name in names_not_in_evidence(text, contract):
        review("NAME_NOT_IN_EVIDENCE", "names", f"'{name}' is not a name the evidence carries: write the name as the tab or a note "
               "gives it, or leave it out")

    # -- subject -------------------------------------------------------------------------------------
    # "全部由甲公司持有，该公司注册资本为5000万美元": 该公司 read as the shareholder gave it the target's capital (every
    # trial on the client file, 2026-11-09/10). The writer names the subject instead.
    if re.search(r"该公司|该企业|该主体", text):
        review("AMBIGUOUS_SUBJECT", "names", "'该公司' can be read as the target or as the company named before it: write 目标公司 or "
               "that company's name")

    # -- terms a note states -------------------------------------------------------------------------
    # "二期是20BP" in the note became "LPR减20BP" in the sentence: the sign and the benchmark were the writer's (2026-11-09/10)
    note_pool = " ".join(str(n.get("text") or "") for n in source_notes) or " ".join(str(n.get("text") or "") for n in contract.notes)
    for m in re.finditer(r"(加|减|上浮|下浮|\+|-|＋|－)\s*(\d+(?:\.\d+)?)\s*(?:BP|bp|bps|个基点|基点)", text):
        sign = "+" if m.group(1) in ("加", "上浮", "+", "＋") else "-"
        words = ("加", "上浮", "\\+", "＋") if sign == "+" else ("减", "下浮", "-", "－")
        if not re.search(r"(?:" + "|".join(words) + r")\s*" + re.escape(m.group(2)) + r"\s*(?:BP|bp|bps|个基点|基点)", note_pool):
            fail("TERM_NOT_IN_NOTE", "citations", f"'{m.group(0)}': the notes give {m.group(2)}BP without "
                 f"{'加' if sign == '+' else '减'}; write the spread as the note does")

    # Five unmarked major errors in one frozen draft of the client file (Phase A, 2026-11-10), each confirmed against the team's
    # finished report. Each check is written for the kind of error, not the sentence; the draft the writer produced is the
    # test that it fires, and other books are the test that it does not fire where nothing is wrong.
    # (1) ageing and maturity: "账龄超1年的保证金" where the note says 到期时间为1年以上 (and 账龄小于1年 of the other part).
    every_note = " ".join(str(n.get("text") or "") for n in contract.notes)
    noted_terms = _term_spans(every_note + " " + " ".join(str(f.get("line") or "") for f in contract.facts))
    for term, sign, years in sorted(_term_spans(text) - noted_terms):
        if any(t != term and s_ == sign and y == years for t, s_, y in noted_terms):
            said, noted = ("账龄", "到期") if term == "age" else ("到期", "账龄")
            fail("TERM_NOT_IN_NOTE", "citations", f"'{said}{'超过' if sign == '>' else '小于'}{years}年': the notes put {years}年 "
                 f"on {noted}, not on {said}; write the term the note uses")

    # (2) cost lines as the make-up of a net balance: "其中，房屋-原值-一期账面余额为5.00亿元" after the net book value.
    marker = re.search(r"其中|构成|组成|consist|made up of|comprise|of which", text, re.IGNORECASE)
    gross = [f for f in cited_facts if f["role"] == ROLE_COMPONENT and re.search(r"原值|cost", str(f.get("line") or ""), re.IGNORECASE)]
    if marker and gross and not re.search(r"原值|cost", text[:marker.start()], re.IGNORECASE) and \
            not _has(text, ("累计折旧", "累计摊销", "减值准备", "accumulated depreciation", "accumulated amortisation")):
        fail("GROSS_AS_MAKE_UP", "binding",
             f"{', '.join(str(f['line']) for f in gross[:3])} {'is' if len(gross) == 1 else 'are'} at cost (原值); the balance is net "
             "of depreciation and amortisation, so cost lines are not its make-up: give the net amounts, or say these are cost "
             "and give the accumulated depreciation")

    # (3) no adjustment where the databook records one: "示意性调整后营业收入与账面一致" with an ADJ of +3.0万元 in the period.
    denied = _ADJUSTMENT_DENIED_RE.search(text)
    if denied:
        periods_said = claim_periods or set(contract.periods)
        recorded = [n for n in contract.notes if n.get("kind") == "adjustment" and (not n.get("period") or n["period"] in periods_said)
                    and any(abs(v) > 0 for v in (_plain_number(x) for x in re.findall(r"[+\-−－]?\s*\d[\d,]*(?:\.\d+)?(?=\s*(?:万元|亿元|元))",
                                                                                       str(n.get("text") or ""))) if v is not None)]
        moved = [p for p in sorted(periods_said) if contract.total(p, BASIS_RAW) is not None and contract.total(p, BASIS_ADJUSTED) is not None
                 and abs(contract.total(p, BASIS_RAW) - contract.total(p, BASIS_ADJUSTED)) > 1.0]
        if recorded or moved:
            where = f"{recorded[0]['ref']} records {str(recorded[0].get('text') or '')[:60]}" if recorded else \
                f"the tab's total and the adjusted total differ at {moved[0]}"
            fail("ADJUSTMENT_DENIED", "binding", f"'{denied.group(0)}', but {where}: state the adjustment, or leave the comparison out")

    # (4) an item put in one period range when the account's notes list it in another: "为应收2025年10-12月的水电费" while a
    # note says 应收2024年3月的水电费.
    for m in _ITEM_PERIOD_RE.finditer(text):
        year, first, last, item = int(m.group(1)), int(m.group(2)), int(m.group(3) or m.group(2)), m.group(4)
        for n in contract.notes:
            other = next(((int(y), int(mo)) for y, mo in re.findall(r"(\d{4})年\s*(\d{1,2})\s*月(?:份)?\s*的?\s*" + re.escape(item[:2]),
                                                                  str(n.get("text") or ""))
                          if not (int(y) == year and first <= int(mo) <= last)), None)
            if other is not None:
                review("NOTE_SCOPE", "binding", f"'{m.group(0).lstrip('为系均全部属于 ')}': {n['ref']} lists {item[:2]} for {other[0]}年{other[1]}月; "
                       "say which part is which period, or do not put all of it in one")
                break

    # The cross-book trial (three portfolio books, 2026-11-10): kinds that recurred unmarked across books and both writers.
    # (5) the databook described instead of the company: "原表为隐藏工作表", "工作底稿未更新" (five sentences, both writers).
    meta = _WORKBOOK_META_RE.search(text)
    if meta:
        fail("WORKBOOK_META", "format", f"'{meta.group(0)}' describes the databook, not the company: say what the reader lacks "
             "(e.g. 明细未提供), not how the workbook is kept")

    # (6) a stated total that the parts listed before it do not make: "房屋建筑物为500.0万元，机械设备为100.0万元，合计700.0万元"
    total_word = re.search(r"合计|共计|总计|合共", text)
    rest_word = _REST_BEFORE_TOTAL_RE.search(text[:total_word.start()]) if total_word else None
    if total_word and rest_word:
        # "…，其余8项小额项目合计14.6万元" gives the total of the rest, not of the lines before it (a trial on four books refused three
        # right sentences of that kind as SUM_STATED, 2026-11-17, and a wrong one, whose rest was a line the total already includes, was
        # only refused for that reason): it is checked as the remainder of the period's total
        kids = _prefix_children([src for _s, src, _h in matched_sources])
        nested_starts = {span["start"] for span, src, _h in matched_sources if src.get("nested_in") or (src.get("id") or src.get("ref")) in kids}
        problem = _stated_rest_problem(text, amounts, total_word, rest_word, contract, claim_periods, nested_starts)
        if problem:                                     # about the rest it gives: the first amount after 合计 (_rest_analysis's `stated`)
            fail("REST_NOT_REMAINDER", "arithmetic", problem,
                 at=f"a{min(a['start'] for a in amounts if a['start'] >= total_word.end())}")
    elif total_word and not _has(text, ("等", "主要")):
        spans = sorted(amounts, key=lambda a: a["start"])
        after = [a for a in spans if a["start"] >= total_word.end()]
        parts = [a for a in spans if a["end"] <= total_word.start()]
        # "…，成本费用截止性调整合计44.0万元": 合计 is part of the name of a row of the table the amount after it is the figure of ("成本费用截止性调整合计"), written
        # glued to it, so it names that row and gives no sum of the amounts before it. Read as their total it was refused SUM_STATED, and the page's right
        # sentence about the adjustments was left out (QoE page, a book on the company machine, 2026-12-15). A bare "，合计44.0万元" still is the sum of what is before it.
        own_row = bool(after) and any(
            sp["start"] == after[0]["start"] and _bare(src.get("line")).endswith(total_word.group(0)) and text[:total_word.end()].rstrip().endswith(_bare(src.get("line")))
            for sp, src, _h in matched_sources)
        if after and len(parts) >= 2 and not own_row:
            signed = [-a["value"] if text[max(0, a["start"] - 1):a["start"]] in ("-", "−", "－") or text[max(0, a["start"] - 1):a["start"]] == "负"
                      else a["value"] for a in parts]
            stated, slack = after[0]["value"], sum(a["tolerance"] for a in parts) + after[0]["tolerance"]
            # "累计折旧合计6991.5万元（房屋建筑物5786.0万元、机械设备587.9万元、室外工程617.6万元）": the total of what the bracket after it lists
            shut = next((b for b in _bracket_spans(text) if 0 <= b[0] - after[0]["end"] <= 2), None)
            inside = [a for a in spans if shut and shut[0] <= a["start"] < shut[1]]
            if len(inside) >= 2 and abs(sum(a["value"] for a in inside) - stated) <= sum(a["tolerance"] for a in inside) + after[0]["tolerance"]:
                pass
            elif min(abs(abs(sum(signed)) - stated), abs(sum(abs(v) for v in signed) - stated)) > slack:
                fail("SUM_STATED", "arithmetic", f"'{after[0]['written']}' is given as the total of "
                     f"{', '.join(a['written'] for a in parts)}, which add up to {abs(sum(signed)) / 1e4:,.1f}万元: name every part, "
                     "or do not call it their total", at=f"a{after[0]['start']}")

    # (7) a period's change put down to an adjustment larger than the change: "较上年末增加100.0万元，主要系管理层调整调增
    # 600.0万元所致". The adjustment is a period-end level; what it adds to the change is the difference from the one before.
    for m in _ADJUSTMENT_CAUSE_RE.finditer(text):
        adj = next((a for a in sorted(amounts, key=lambda a: a["start"]) if m.end() <= a["start"] <= m.end() + 3), None)
        if adj is None:
            continue
        moved = [a for a in amounts if a["end"] <= m.start() and _MOVE_WORD_RE.search(text[max(0, a["start"] - 8):a["start"]])]
        if not moved and m.group("why") == "系":
            continue                        # "其中80.0万元系管理层调整调增" names a part; with no change in the sentence it is no reason
        change = moved[-1]["value"] if moved else None
        if change is None:
            ordered = sorted(contract.periods)
            last = max(claim_periods) if claim_periods else (ordered[-1] if ordered else None)
            before = [p for p in ordered if last and p < last]
            if last and before and contract.total(last) is not None and contract.total(before[-1]) is not None:
                change = abs(contract.total(last) - contract.total(before[-1]))
        if change is not None and adj["value"] > change + adj["tolerance"] + max(1.0, 0.02 * change):
            review("ADJUSTMENT_AS_MOVEMENT", "causal", f"'{adj['written']}' is the adjustment at the period end, larger than the "
                   f"change it is given as the reason for ({change / 1e4:,.1f}万元); what it adds to the change is the difference "
                   "from the adjustment the period before: state that, or do not give it as the reason")
            break

    # (9) "货币资金余额为790.1万元，均为银行存款": the line named is 457.0万元 of it, and the rest is another line. 均为/全部为 says the balance is that line and nothing
    # else; the lines it names must make up the balance (a client deck, 2026-12-11: stated in black, and in the executive summary band)
    for m in _ALL_ONE_RE.finditer(text):
        object_text = m.group("what")
        if re.search(r"\d", object_text):
            continue                                            # "各期均为9,653.7万元": a figure and not a line
        clause_start = max([text.rfind(x, 0, m.start()) for x in "。；;，,"] + [-1]) + 1
        if re.search(r"其中|其余|剩余|部分|上年|上期|去年|年初|期初|各期|各年|分别", text[clause_start:m.start()]):
            continue                                            # the subject is a part of the balance, or another year's: "其余333.1万元均为其他货币资金"
        by_line: Dict[str, Dict[str, List[float]]] = {}
        for f in contract.facts:
            if f.get("role") == ROLE_COMPONENT and f.get("line") and f.get("value") is not None and f.get("period"):
                by_line.setdefault(_bare(f["line"]), {}).setdefault(f["period"], []).append(f["value"])
        # Red only when the object IS the lines it names, and nothing but them and the words that join them ("均为银行存款", "均为银行存款、其他货币资金及库存现金"):
        # "均为银行存款对应的协定存款且存款利率低于2%" says something else about them, and a rule that read it as the line was wrong (a review of 1f496ac)
        said_as = lambda lab: _line_names(lab) | set(_in_chinese(lab))                                  # noqa: E731
        rest = object_text
        for name in sorted({n for lab in by_line for n in said_as(lab) if len(n) >= 2}, key=len, reverse=True):
            rest = rest.replace(name, "")
        if re.sub(r"[、及和与或等\s]|以及", "", rest):
            continue
        named = [lab for lab in by_line if lab != account and any(len(n) >= 2 and n in object_text for n in said_as(lab))]
        named = [lab for lab in named if not any(o != lab and lab in o for o in named)]
        if not named:
            continue
        # The balance it is the whole of: the amount written before it in the sentence says which period's total that is. An amount that is no total
        # (a part of one, or another year's) leaves nothing to compare, and the sentence is left to the other rules.
        before_amounts = [a for a in amounts if a["end"] <= m.start() and "。" not in text[a["end"]:m.start()]]
        if before_amounts:
            # The nearest amount that is some period's total, and not the nearest amount: "余额为790.1万元，较上年末增加90.1万元，均为银行存款" has a change
            # between the balance and 均为, and a rule that stopped at the change never compared anything (a review of e41892f).
            periods = []
            for subject in sorted(before_amounts, key=lambda a: a["end"], reverse=True):
                periods = [p for p in contract.periods if contract.total(p) is not None and abs(abs(contract.total(p)) - subject["value"]) <= max(subject["tolerance"], 1.0)]
                if periods:
                    break
        else:
            mention = attached_period(text, m.start(), m.end(), period_mentions(text))
            periods = [p for p in contract.periods if mention is not None and mention_matches(mention, p)] or ([max(claim_periods)] if claim_periods else [])
        for period in periods:
            total = contract.total(period)
            if total is None or abs(total) < 1.0:
                continue
            made = sum(max(by_line[lab].get(period) or [0.0], key=abs) for lab in named)
            if abs(total) - abs(made) > max(0.02 * abs(total), 10000.0):
                fail("ALL_IS_ONE_LINE", "binding", f"{period}: the sentence says the balance of {_fmt(total)} yuan is {'、'.join(named)}, which is "
                     f"{_fmt(made)} yuan of it: the rest is another line. Name every line it is made of, or do not say 均为")
                break

    # (8) the adjustment line given as the balance after it: "对中行的借款1.99亿元，管理层调整后余额为负876.1万元", the 876.1万元 being the line 管理层调整
    # and the balance after it 1.90亿元 (a client deck, 2026-12-11). The line cited and the sentence say two different things, and the figure matched.
    def _is_adjustment(line: Any) -> bool:
        name = _bare(line)
        return (("调整" in name and "调整后" not in name)
                or (bool(re.search(r"adjust|reclass", name, re.I)) and not re.search(r"adjusted|after\s+adjust", name, re.I)))
    adjustment_lines = [f for f in contract.facts if f.get("role") == ROLE_COMPONENT and f.get("value") is not None and _is_adjustment(f.get("line"))]
    for a in sorted(amounts, key=lambda a: a["start"]):
        if not adjustment_lines or not _ADJUSTED_BALANCE_RE.search(text[max(0, a["start"] - 70):a["start"]]):
            continue
        same = lambda f: abs(abs(f["value"]) - a["value"]) <= a["tolerance"]                       # noqa: E731
        # Only the adjustment of the period the sentence writes the figure under, and only when the figure is no other line of the book: a sub-line
        # whose adjusted balance happens to equal another period's adjustment is a right sentence (a review of 59763de).
        said = attached_period(text, a["start"], a["end"], period_mentions(text))
        here = [f for f in adjustment_lines if said is None or not f.get("period") or mention_matches(said, f["period"])]
        if any(same(f) for f in here) and not any(same(f) for f in contract.facts
                                                    if f.get("value") is not None and f not in adjustment_lines
                                                    and (said is None or not f.get("period") or mention_matches(said, f["period"]))):
            line = next(f for f in here if same(f))
            review("ADJUSTMENT_AS_BALANCE", "amounts", f"'{a['written']}' is the line '{_bare(line.get('line'))}' ({line.get('period')}), the adjustment itself, "
                   "and the sentence gives it as the balance after the adjustment: say it is the adjustment, or give the adjusted balance")
            break

    # -- cause --------------------------------------------------------------------------------------
    if claim["cause_cites"] or _CAUSE_RE.search(text) or _FORWARD_RE.search(text) or _MOVEMENT_CAUSE_RE.search(text):
        checked.add("causal")
        notes = []
        for ref in claim["cause_cites"]:
            note = contract.note(ref)
            if note is None:
                fail("UNKNOWN_REF", "citations", f"cited note '{ref}' does not exist")
            else:
                notes.append(note)
        if not claim["cause_cites"] and not _CAUSE_RE.search(text) and not _FORWARD_RE.search(text):
            # only the bare 系 made it a cause: "审计调整减少50.0万元，系应收借款利息重分类" gives the cited note's own
            # account of the adjustment, and the notes it cites are what it rests on
            notes = list(cited_notes)
        related = [n for n in notes if len(_bigrams(text) & _bigrams(n["text"])) >= 2]
        conflicts = [(n, c) for n in related for c in cause_conflicts(text, n["text"], contract)]
        if len(related) > 1:
            # a sentence listing several lines cites a note per line; each note naming its own line is no contradiction
            conflicts = [(n, c) for n, c in conflicts if not c.startswith("a different line")]
        if _negations_said_by(text, notes + cited_notes):
            # "核对不平，因管理层未提供长短期押金调整依据；审计调整将…重分类至长期应付款": the 未 is the cited note's own ("管理层未提供这两年
            # 长短期押金调整的取数依据"); the adjustment notes it also cites share 调整 with that clause and negate nothing, which is no
            # reversal of them (a right sentence refused, a book in the app, 2026-12-04)
            conflicts = [(n, c) for n, c in conflicts if not c.startswith("one of them negates")]
        for n, why in conflicts:
            fail("CAUSE_CONTRADICTS_NOTE", "causal", f"{n['ref']} says something the sentence reverses or changes: {why}")
        if related and not conflicts:
            # Sharing words with a note shows the note is ABOUT this. It does not show the note says this. Entailment cannot be
            # read here, so the cause stays marked (orange) unless the sentence is mostly the note's own words: at least
            # NOTE_FAITHFUL of its content bigrams are in the notes it cites. Marking every note-based cause put 21 to 52
            # orange sentences in each arm's deck on the client file, and a sentence-level review found almost all of them right
            # (2026-11-09); of 90 such sentences 77 reached 60%, and the rest were advice and causes the writer added.
            words = _bigrams(text) - _bigrams(contract.account)
            pool = set().union(*(_bigrams(n["text"]) for n in related + cited_notes))
            cover = len(words & pool) / len(words) if words else 0.0
            if cover >= NOTE_FAITHFUL:
                info("CAUSE_FROM_NOTE", "causal", f"{cover:.0%} of the sentence's wording is in "
                     + ", ".join(n["ref"] for n in related) + "; no contradiction was found")
            else:
                info("CAUSE_NOTE_RELATED_UNCHECKED", "causal",
                     "cites " + ", ".join(n["ref"] for n in related) + f", which is about the same thing, but only {cover:.0%} of its "
                     "wording is there and no contradiction was found; a person reads the note against it")
        elif notes and not related:
            fail("CAUSE_NOTE_UNRELATED", "causal", "the cited note(s) do not say what the sentence gives as the cause")
        elif not notes and _line_driver_only(text, contract, account, claim_periods):
            info("CAUSE_IS_LINE_MOVEMENT", "causal", "the reason given is the movement of one of the account's own lines "
                 f"({_line_driver_only(text, contract, account, claim_periods)}), which the databook shows; no note is needed for it")
        elif not notes and claim["inference"]:
            info("CAUSE_INFERENCE", "causal", "stated as an inference: no note supports it; the deck marks it")
        elif not notes:
            fail("CAUSE_UNSUPPORTED", "causal", "a cause is stated as fact with no note behind it; cite one or mark it as inference")

    # -- the third review of 2026-12-20 (stage 0): two structural rules, recorded beside the verdict until STRUCTURAL_SEVERITY makes them findings ------
    structural: List[Dict[str, Any]] = []
    if reading is None:
        for m in unbacked_periods(text, claim["cites"], contracts, account):
            message = f"the sentence names {m['text']}, and no fact or figure it cites is of that period"
            if STRUCTURAL_SEVERITY == "review":
                review("R_PERIOD", "binding", message, at=f"m{m['start']}")
            else:
                structural.append({"code": "R_PERIOD", "at": f"m{m['start']}", "message": message})
        for span, name, lines in lines_under_another(text, claim["cites"], contract, account):
            message = f"'{span['written']}' is the figure of {' / '.join(lines)}, and the sentence writes it under {name}"
            if STRUCTURAL_SEVERITY == "review":
                review("R_LINE", "binding", message, at=f"a{span['start']}")
            else:
                structural.append({"code": "R_LINE", "at": f"a{span['start']}", "message": message})
    # A refusal a second model's reading cleared (BINDING_JUDGED) leaves the sentence for a person: Python held the reading, it did not read the sentence
    # (the third review of 2026-12-20, decision B: a sentence cleared by the second model stays orange, verified is not exempt from a person). Information, so
    # the candidate is still accepted and the writer is not sent back; to_legacy_result makes it orange and the delivery a human check.
    cleared = sorted({f.message.split(":", 1)[0] for f in findings if f.code == "BINDING_JUDGED"})
    if cleared:
        info("READ_BY_SECOND_MODEL", "binding", f"a second model's reading cleared {', '.join(cleared)}, each checked by Python against the cited facts; "
             "a person reads the sentence before it is relied on")
    out = _verdict(claim, findings, checked)
    if structural:
        out["structural"] = structural
    return out


_STRIP_BEFORE_CUES = ("未分配", "未来", "未到期", "未开票", "未实现", "未确认融资")
_CUES = {
    "neg": ("未能", "尚未", "没有", "并非", "不是", "无法", "未", "没", "not ", " no ", "without"),
    "done": ("已经", "已", "完成", "结清", "completed", "received", "settled"),
    "expect": ("预计", "预期", "拟", "计划", "将于", "将在", "尚待", "expected", "will ", "plan to"),
    "all": ("全部", "全额", "所有", "完全", "全数", "entire", "all ", "in full"),
    "part": ("部分", "仅", "少量", "partial", "only", "part of"),
    "delay": ("延迟", "推迟", "拖延", "滞后", "逾期", "delayed", "late"),
    "early": ("提前", "加快", "及时", "early", "earlier"),
    "up": ("增加", "上升", "增长", "上涨", "increase", "rose"),
    "down": ("减少", "下降", "降低", "下滑", "decrease", "fell"),
}


def _window_text(text: str, grams: set, radius: int = 10) -> str:
    spans = []
    for g in grams:
        for m in re.finditer(re.escape(g), text):
            spans.append((max(0, m.start() - radius), min(len(text), m.end() + radius)))
    spans.sort()
    merged: List[List[int]] = []
    for start, end in spans:
        if merged and start <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], end)
        else:
            merged.append([start, end])
    return " ".join(text[a:b] for a, b in merged)


def _cue_classes(text: str) -> set:
    work = text.lower()
    for word in _STRIP_BEFORE_CUES:
        work = work.replace(word, "")
    return {name for name, words in _CUES.items() if any(w in work for w in words)}


_SOFT_NEGATION = ("无", "不存在", "不")
_NOT_NEGATION = ("无形", "无锡", "无论", "无息")


def _soft_negation(text: str) -> bool:
    work = text
    for word in _NOT_NEGATION:
        work = work.replace(word, "")
    return any(w in work for w in _SOFT_NEGATION)


def _negations_said_by(text: str, notes: List[Dict[str, Any]]) -> bool:
    """Every negation the sentence makes is one a cited note makes about the same words: the note negates too, and two characters'
    pairs of the eight after the sentence's negation word are in it ("未提供长短期押金" against "未提供这两年长短期押金调整的取数依据")."""
    work = text.lower()
    for word in _STRIP_BEFORE_CUES:
        work = work.replace(word, "＿" * len(word))
    hits = list(re.finditer("|".join(re.escape(w) for w in sorted(_CUES["neg"], key=len, reverse=True)), work))
    negating = [n for n in notes if "neg" in _cue_classes(str(n.get("text") or ""))]
    return bool(hits) and all(any(len(_bigrams(text[h.end():h.end() + 8]) & _bigrams(n["text"])) >= 2 for n in negating) for h in hits)


def cause_conflicts(claim_text: str, note_text: str, contract: Optional[EvidenceContract] = None) -> List[str]:
    """Ways a sentence reverses or changes what a related note says, found WITHIN the stretches around
    the words they share (so a negation elsewhere in a long note is not charged to the claim):
    polarity, done against expected, all against part, an opposite direction, a different named line.
    Screening for contradiction only; a sentence that passes is related to the note, not entailed by it."""
    shared = _bigrams(claim_text) & _bigrams(note_text)
    c, n = _cue_classes(_window_text(claim_text, shared)), _cue_classes(_window_text(note_text, shared))
    found: List[str] = []
    # "经检查入账凭证无异常" against "未发现异常": both negate. 无/不存在 do not start a conflict on their own (a note's "无重大异常"
    # just past a shared phrase is no contradiction of a sentence that leaves it out) but answer one (client file, 2026-11-09)
    c_soft, n_soft = _soft_negation(_window_text(claim_text, shared)), _soft_negation(_window_text(note_text, shared))
    if ("neg" in c and "neg" not in n and not n_soft) or ("neg" in n and "neg" not in c and not c_soft):
        found.append("one of them negates what the other affirms")
    if ("done" in c and "expect" in n and "done" not in n) or ("expect" in c and "done" in n and "expect" not in n):
        found.append("completed in one, only expected in the other")
    if ("all" in c and "part" in n and "all" not in n) or ("part" in c and "all" in n and "part" not in n):
        found.append("all in one, part in the other")
    for a, b in (("delay", "early"), ("early", "delay"), ("up", "down"), ("down", "up")):
        if a in c and b in n and a not in n:
            found.append(f"opposite direction ({a} / {b})")
            break
    if contract is not None:
        # bare labels: a counterparty row is starred in the tab ("*甲公司") and never in prose, so with the star kept a sentence
        # naming the note's own counterparty was charged with "a different line" (2026-11-09 review)
        labels = {_bare(f["line"]) for f in contract.facts if f["role"] == ROLE_COMPONENT and f["line"] and f["line"] != contract.account}
        in_claim, in_note = {l for l in labels if l in claim_text}, {l for l in labels if l in note_text}
        if in_claim and in_note and not (in_claim & in_note):
            found.append(f"a different line ({', '.join(sorted(in_claim))} against {', '.join(sorted(in_note))})")
    return found


def _verdict(claim: Dict[str, Any], findings: List[ClaimFinding], checked: set) -> Dict[str, Any]:
    dimensions = {}
    for dim in ("citations", "amounts", "binding", "arithmetic", "causal", "coverage", "names"):
        mine = [f for f in findings if f.dimension == dim]
        if any(f.severity == "failed" for f in mine):
            dimensions[dim] = "failed"
        elif any(f.severity == "review" for f in mine):
            dimensions[dim] = "unverified"
        elif any(f.code == "CAUSE_NOTE_RELATED_UNCHECKED" for f in mine):
            dimensions[dim] = "related_unchecked"
        elif any(f.code == "CAUSE_FROM_NOTE" for f in mine):
            dimensions[dim] = "from_note"
        elif any(f.code == "CAUSE_INFERENCE" for f in mine):
            dimensions[dim] = "inference"
        else:
            dimensions[dim] = "ok" if dim in checked else "n/a"
    failed = any(f.severity == "failed" for f in findings)
    unverified = any(f.severity == "review" for f in findings)
    # A cause that cites a note on the same subject, with no contradiction found, is not marked whatever its wording overlap:
    # a sentence-level review of four arms (2026-11-09) found 36 of 60 needless marks were these, at overlaps from 21% to 59%,
    # and the one wrong sentence among them sat at 47%, so no threshold separates them. It stays on the record
    # (note_wording_unchecked). A cause with no note at all is still marked.
    marked = any(f.code == "CAUSE_INFERENCE" for f in findings)
    caveats = [f.code for f in findings if f.code == "DETAIL_NESTING_UNKNOWN"]
    return {
        "claim_id": claim["id"], "account": claim["account"], "kind": claim["kind"], "text": claim["text"],
        "dimensions": dimensions,
        "verdict": "failed" if failed else ("unverified" if unverified else ("verified_inference" if marked else "verified")),
        # verified, but on a basis that could not be fully tested: kept apart so it is counted, not hidden
        "caveats": caveats,
        "findings": [f.to_dict() for f in findings],
    }


def verify_candidate(claims: List[Dict[str, Any]], contracts: Dict[str, EvidenceContract], *,
                     default_account: str = "") -> Dict[str, Any]:
    """Verdicts for a whole paragraph of claims, and the count a gate reads."""
    verdicts = [verify_claim(c, contracts, default_account=default_account, index=i) for i, c in enumerate(claims)]
    return {
        "verdicts": verdicts,
        "verified": sum(v["verdict"] == "verified" for v in verdicts),
        "inference": sum(v["verdict"] == "verified_inference" for v in verdicts),
        "caveated": sum(bool(v.get("caveats")) for v in verdicts),
        "failed": sum(v["verdict"] == "failed" for v in verdicts),
        "unverified": sum(v["verdict"] == "unverified" for v in verdicts),
        # a claim that could not be tested is not a passed claim: the candidate waits for a person
        "ok": bool(verdicts) and all(v["verdict"] in ("verified", "verified_inference") for v in verdicts),
        "by_code": _count(f["code"] for v in verdicts for f in v["findings"] if f["severity"] in ("failed", "review")),
    }


def _count(items: Iterable[str]) -> Dict[str, int]:
    out: Dict[str, int] = {}
    for item in items:
        out[item] = out.get(item, 0) + 1
    return out


# ---------------------------------------------------------------------------
# From claims to the shapes the rest of the product reads
# ---------------------------------------------------------------------------

def render_claims(claims: List[Dict[str, Any]]) -> str:
    """The paragraph a reader sees: the claims' own sentences, in order."""
    parts = []
    for claim in claims:
        sentence = str(claim.get("text") or "").strip()
        if sentence and sentence[-1] not in "。；;.!！":
            sentence += "。"
        parts.append(sentence)
    return "".join(parts)


#: verifier dimensions where a failure means a figure the databook contradicts (wrong amount, period, line, basis, sum, or a
#: ref that does not exist): red in the deck. A failure elsewhere (a cause with nothing behind it, wording) is orange.
_RED_DIMENSIONS = ("amounts", "arithmetic", "binding", "citations")
#: refusals that rest on how the verifier READ the prose (which period, which line, which part of which): a rule can misread a list, a
#: bracket, a range, a make-up. They go to the agent, which reads the sentence figure by figure, and Python checks that reading against
#: the evidence (check_reading). A sentence refused for these alone is orange until the agent has confirmed it is wrong (red) or
#: read it right (cleared). Refusals about the figures themselves (a figure no cited fact has, a unit, a sign, a percentage, the
#: deck's basis) are never the agent's to clear.
JUDGEABLE = frozenset({"WRONG_PERIOD", "PERIOD_UNBOUND", "MOVEMENT_END_UNSTATED", "WRONG_LINE", "LINE_NOT_CITED", "COMPOSITION_BASIS", "FLOW_AS_BALANCE_DATE",
                       "COMPOSITION_EXCEEDS_BALANCE", "SUM_STATED", "REST_NOT_REMAINDER", "REST_INCOMPLETE"})
#: agent.harness "grade" (2026-12-10, the owner: a sentence the workbook does not support is orange; only one a FACT of the workbook contradicts is red,
#: and red is rare because the agent first looks in the databook for what backs it and a second agent reads it). The codes that fail a sentence, by what
#: they say about it. CONTRADICTS: a fact in the evidence says otherwise (a sign, a unit, a period or line the figure is not, a sum that does not add up,
#: a cause the cited note reverses). Everything else fails a sentence for want of support or form (a figure no cited fact carries, a ref that does not
#: exist, a cause with no note, an internal name in the prose). A site can say otherwise for one finding (fail(..., contradicts=...)).
GRADE_CONTRADICTS = frozenset({
    "SIGN_ERROR", "GAIN_LOSS_REVERSED", "UNIT_ERROR", "CURRENCY_MISMATCH", "NOTE_FIGURE_ROUNDED", "WRONG_PERIOD", "WRONG_LINE", "WRONG_OPERATION", "WRONG_BASIS",
    "WRONG_ACCOUNT", "SUM_STATED", "REST_NOT_REMAINDER", "REST_INCOMPLETE", "COMPOSITION_EXCEEDS_BALANCE", "ALL_IS_ONE_LINE", "COMPOSITION_BASIS", "GROSS_AS_MAKE_UP",
    "ADJUSTMENT_DENIED", "CAUSE_CONTRADICTS_NOTE", "PERCENT_OVER_SIGN_CHANGE", "TERM_NOT_IN_NOTE", "DIRECTION_UNSUPPORTED", "ANNUALIZED_AS_FORECAST"})
GRADE_UNSUPPORTED = frozenset({
    "AMOUNT_UNCITED", "AMOUNT_UNMATCHED", "AMOUNT_ELSEWHERE", "PERCENT_UNMATCHED", "PERCENT_ZERO_DENOMINATOR", "LINE_NOT_CITED", "UNKNOWN_REF",
    "NO_CONTRACT", "STALE_SOURCE", "INTERNAL_TERMS_IN_TEXT", "WORKBOOK_META", "PERIODS_UNDECLARED", "MOVEMENT_END_UNSTATED", "MOVEMENT_NOT_PERMITTED",
    "DETAIL_NOT_PERMITTED", "NIL_NOT_PERMITTED", "TOTAL_NOT_DESCRIBABLE", "DERIVED_NOT_VALID", "ANNUALIZATION_UNSUPPORTED", "ANNUALIZATION_UNLABELLED",
    "CAUSE_UNSUPPORTED", "CAUSE_NOTE_UNRELATED", "FLOW_AS_BALANCE_DATE", "PERIOD_UNBOUND"})
#: contradictions the second agent's reading cannot clear to orange: Python found the same figure in the databook under another currency
UNCLEARABLE = frozenset({"CURRENCY_MISMATCH"})
#: what the second agent's reading of a refused sentence leaves in claim["judged"]["verdict"] under "grade" (check_reading's "faithful" and "wrong" stay as they were)
JUDGED_CONTRADICTS, JUDGED_NOT_CONTRADICTED = "contradicts", "not_contradicted"


def judgement_key(claim: Dict[str, Any], account: str = "") -> str:
    """What an agent's verdict on a sentence is bound to: its account, words, periods and citations (2026-12-18; the account since AUDIT.md P0 the same
    day). `account` stands in for a claim that does not name its own (the verifier gives it the account it checks). A verdict whose `of` is not this key
    is about another sentence, and one with no `of` was not written by Python (a model's own claim JSON, or a session saved before the key existed):
    neither lowers what the codes say. Verdicts that only raise it (wrong, contradicts) need no key."""
    import hashlib
    import json
    body = {"account": str(claim.get("account") or account), "text": re.sub(r"\s+", "", str(claim.get("text") or "")),
            "periods": sorted(str(p) for p in claim.get("periods") or []),
            "cites": sorted(str(c) for c in claim.get("cites") or []), "cause_cites": sorted(str(c) for c in claim.get("cause_cites") or [])}
    return hashlib.sha256(json.dumps(body, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()[:16]


def _canon(value: Any) -> Any:
    """A field as reading_basis compares it: a number to six places (numpy's or Python's alike), a set in order, anything else that is not JSON as text."""
    import json
    if isinstance(value, dict):
        return {str(k): _canon(v) for k, v in sorted(value.items(), key=lambda kv: str(kv[0]))}
    if isinstance(value, (list, tuple)):
        return [_canon(v) for v in value]
    if isinstance(value, (set, frozenset)):
        return sorted((_canon(v) for v in value), key=lambda v: json.dumps(v, ensure_ascii=False, sort_keys=True, default=str))
    if value is None or isinstance(value, (bool, str)):
        return value
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    return "nan" if number != number else round(number, 6) + 0.0


def reading_basis(claim: Dict[str, Any], contracts: Dict[str, EvidenceContract], account: str = "") -> str:
    """What the facts a sentence cites say: Python keeps it with a reading it held (judged["evidence"]), and the reading clears nothing once they say
    something else, whatever their refs (2026-12-18, AUDIT.md P0: a session reopened on a workbook read again, or evidence that changed under the same
    sentence). The second review the same day: it kept ten named fields, so a share whose total had moved (the same 70万元 over 150万元, not 130万元)
    kept its reading, and so did a change of unit or stage. Now every field of each cited item is kept, and a derived figure's inputs are the facts
    it is computed from, each in full."""
    import hashlib
    import json
    contract = contracts.get(str(claim.get("account") or account))
    items = {i.get("id"): i for i in (list(contract.facts) + list(contract.derived) if contract is not None else []) if i.get("id")}

    def body(item: Dict[str, Any], depth: int = 0) -> Dict[str, Any]:
        out = {k: _canon(v) for k, v in item.items() if k != "inputs"}
        if "inputs" in item:
            out["inputs"] = [body(items[i], depth + 1) if isinstance(i, str) and i in items and depth < 4 else _canon(i) for i in item.get("inputs") or []]
        return out
    rows = []
    for ref in sorted({str(c) for c in claim.get("cites") or []}):
        item = (contract.fact(ref) or next((d for d in contract.derived if d.get("ref") == ref), None)) if contract is not None else None
        rows.append([ref, body(item) if item is not None else "(none)"])
    return hashlib.sha256(json.dumps(rows, ensure_ascii=False, sort_keys=True, default=str).encode("utf-8")).hexdigest()[:16]


def finding_grade(finding: Dict[str, Any]) -> str:
    """"contradicts" or "unsupported" for a failed finding as a dict (a session saved before the grade existed has none: the code's own)."""
    return str(finding.get("grade") or ("contradicts" if finding.get("code") in GRADE_CONTRADICTS else "unsupported"))


#: flags on a verified sentence that a person should read: orange in the deck. note_amount, note_wording_unchecked and
#: detail_caveat were here until 2026-11-09: a sentence-level review of the client file found them on 33 to 55 right
#: sentences per arm against 9 to 22 real problems, so the orange told a person nothing. They stay on the candidate and in
#: the review file; a note-based cause the verifier cannot read as the note's own words is still orange through its verdict.
HIGHLIGHT_FLAGS = ("cause_not_proven", "lead_left_to_person", "review_objection")


def to_legacy_result(account: str, claims: List[Dict[str, Any]], outcome: Dict[str, Any],
                     flags: Optional[List[Dict[str, Any]]] = None, grade: bool = False, kept: Optional[Iterable[int]] = None) -> Dict[str, Any]:
    """A pipeline-shaped result for one account, so the payload builder, the deck's highlighting and delivery.decide_delivery
    read an agent-written paragraph the way they read a pipeline one, with the pipeline's meaning of the colours: red
    (`hallucination`, which gates delivery) for a figure the databook contradicts, orange (`reasoning`) for an inference, a
    cause nothing proves, and a verified sentence a flag says a person should read; the rest `data-backed`. Until 2026-11-09
    an unproven cause and an unchecked sentence were red too, and a flagged sentence was not marked at all.

    `kept` is the numbers of the sentences a person chose to keep against the verifier ("Keep anyway"): they stay marked, orange, and the
    delivery says who kept them, but they no longer block the deck as a figure the databook contradicts (2026-12-10: a kept sentence went on
    holding the deck as DRAFT-BLOCKED)."""
    # A sentence the writer wrote twice, word for word, is in the deck once (an account's paragraph ended with the same sentence twice, a client
    # deck, 2026-12-10). The first one stands with its verdict; flags and verdicts keep the numbers the draft gave them. A repeat the verifier
    # judged differently from the first stays: a refusal is never dropped as a repeat.
    seen_text, keep = set(), []
    for n in range(min(len(claims), len(outcome["verdicts"]))):
        said = (re.sub(r"\s+", "", str(claims[n].get("text") or "")), outcome["verdicts"][n].get("verdict"))
        if said[0] and said in seen_text:
            continue
        seen_text.add(said)
        keep.append(n)
    text = render_claims([claims[n] for n in keep])
    marked = {}
    for f in flags or []:
        if f.get("kind") in HIGHLIGHT_FLAGS and isinstance(f.get("claim"), int):
            marked.setdefault(f["claim"], f)
    reviews = []
    inference_ids = set()
    kept_by_person = {int(n) for n in (kept or [])}
    for n, claim, verdict in ((n, claims[n], outcome["verdicts"][n]) for n in keep):
        if verdict["verdict"] in ("failed", "unverified") and n in kept_by_person:
            first = next((f for f in verdict["findings"] if f["severity"] in ("failed", "review")), {})
            category, supported, reason, code = "reasoning", False, "kept by the person against: " + str(first.get("message", "")), first.get("code")
        elif verdict["verdict"] in ("failed", "unverified"):
            failed = [f for f in verdict["findings"] if f["severity"] == "failed"]
            judged = (claim.get("judged") or {}).get("verdict")
            if judged == JUDGED_NOT_CONTRADICTED and (claim.get("judged") or {}).get("of") != judgement_key(claim, account):
                judged = None                       # not bound to this sentence by Python: it lowers nothing (judgement_key)
            confirmed = judged in ("wrong", JUDGED_CONTRADICTS)
            red = next((f for f in failed if f.get("dimension") in _RED_DIMENSIONS and (f.get("code") not in JUDGEABLE or confirmed)), None)
            # a second agent can say a sentence is not contradicted, but it cannot make a figure the book holds in yuan a figure in dollars: the
            # currency clash stays red whatever the reading says (the reader cleared 198.87百万美元 over a book of yuan, 2026-12-11)
            held = next((f for f in failed if f.get("code") in UNCLEARABLE and f.get("dimension") in _RED_DIMENSIONS), None)
            if grade and held is not None:
                red = held
            elif grade and red is not None:
                # red is a fact the workbook contradicts; a sentence it merely does not support is orange. The second agent can confirm a
                # contradiction the codes did not see (judged contradicts, checked by Python) or find there is none (not_contradicted).
                red = None if judged == JUDGED_NOT_CONTRADICTED else (red if (judged == JUDGED_CONTRADICTS or finding_grade(red) == "contradicts") else next(
                    (f for f in failed if f.get("dimension") in _RED_DIMENSIONS and finding_grade(f) == "contradicts"
                     and (f.get("code") not in JUDGEABLE or confirmed)), None))
            first = red or next((f for f in verdict["findings"] if f["severity"] in ("failed", "review")), {})
            category = "hallucination" if red else "reasoning"
            supported, reason, code = False, first.get("message", ""), first.get("code")
        elif verdict["verdict"] == "verified_inference":
            marker = next((f for f in verdict["findings"] if f["code"] == "CAUSE_INFERENCE"), {})
            category, supported, reason, code = "reasoning", False, marker.get("message", "stated as an inference"), marker.get("code", "CAUSE_INFERENCE")
            inference_ids.add(verdict["claim_id"])
        elif any(f.get("code") == "READ_BY_SECOND_MODEL" for f in verdict["findings"]):
            # verified only because a second model's reading cleared its refusals: orange, for a person (the third review of 2026-12-20, decision B)
            marker = next(f for f in verdict["findings"] if f.get("code") == "READ_BY_SECOND_MODEL")
            category, supported, reason, code = "reasoning", False, marker.get("message", ""), "READ_BY_SECOND_MODEL"
        elif n in marked:
            category, supported = "reasoning", False
            reason, code = f"{marked[n]['kind']}: {str(marked[n].get('why') or marked[n].get('text') or '')[:160]}", marked[n]["kind"].upper()
        else:
            category, supported, reason, code = "data-backed", True, "", None
        reviews.append({"clause": str(claim.get("text") or ""), "supported": supported, "category": category,
                        "reason": reason, "code": code, "claim_id": verdict["claim_id"],
                        # 2026-12-09: orange in the deck meant three things (a refused sentence, a sentence a flag says to read, a verified
                        # inference), so a reader could not tell a sentence that needs a person from one that is only stated as an inference.
                        # The category stays "reasoning" (delivery and the page read it); the deck colours `tone` apart.
                        **({"tone": "inference"} if verdict["claim_id"] in inference_ids else {})})
    return {"subagent_1": text, "subagent_2": text, "subagent_4": text, "final": text, "agent": True,
            "agent_4_validation": {"final_content": text, "clause_reviews": reviews}}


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
