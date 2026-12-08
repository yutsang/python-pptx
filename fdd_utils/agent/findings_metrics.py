"""Deterministic findings working papers; missing or incomparable evidence is a gap.

No provider calls. Source cells are read through the existing visible-sheet reader;
no values, periods or units supplied by a model become evidence.
"""
from __future__ import annotations

import math
import re
from typing import Any, Dict, List, Optional

LOAN_WORDS = re.compile(r"borrow|loan|借款|贷款|借贷", re.I)
RESTRICTED_WORDS = re.compile(r"restricted|pledged|保证金|保函|受限|冻结|质押", re.I)
TERM_WORDS = re.compile(r"facility|contract|matur|interest|rate|secured|unsecured|collateral|covenant|refinanc|repay|贷款|借款|利率|利息|抵押|质押|担保|到期|偿还|结清|合同", re.I)
UNUSUAL_WORDS = re.compile(r"restricted|overdue|impair|dispute|related.party|reclass|refinanc|保证金|保函|受限|逾期|减值|争议|关联|重分类|提前结清|负数", re.I)
MONEY_UNITS = {"CNY": 1.0, "元": 1.0, "yuan": 1.0, "CNY'000": 1000.0, "千元": 1000.0, "万元": 10000.0}


def _number(value: Any) -> Optional[float]:
    if value is None or isinstance(value, bool):
        return None
    try:
        v = float(value)
        return v if math.isfinite(v) else None
    except (ValueError, TypeError):
        return None


def gap(why: str, sources: Optional[List[str]] = None) -> Dict[str, Any]:
    return {"status": "gap", "why": why, "sources": sources or [], "figures": []}


def price_volume_bridge(observations: List[Dict[str, Any]]) -> Dict[str, Any]:
    """Two comparable periods, one non-overlapping item per period, prices in CNY/unit.

    Every observation carries period, item, quantity, quantity_unit, price,
    price_unit (CNY/<quantity_unit>), revenue_yuan, months, basis, scope and refs.
    The exact bridge is ΔQ*P0 + Q0*ΔP + ΔQ*ΔP + residual. Item mix remains
    inside the item-volume effect; aggregate ASP changes are not pure price.
    Part-year data is refused rather than annualised into an actual sales bridge.
    """
    if not observations:
        return gap("Need period-matched sold quantities and realised prices by product/customer, units, scope and revenue tie-out; revenue alone is not volume.")
    required = ("period", "item", "quantity_unit", "price_unit", "basis", "scope")
    rows: Dict[str, Dict[str, Dict[str, Any]]] = {}
    sources: List[str] = []
    for x in observations:
        x = dict(x)
        for key in required:
            value = x.get(key)
            x[key] = str(value).strip() if value is not None else ""
        refs = x.get("refs") or {}
        if any(x[k] in ("", "nan", "None", "<NA>") for k in required) or any(not refs.get(k) for k in ("quantity", "price", "revenue")):
            return gap("Missing period/unit/basis/scope or quantity, price and revenue source references.", sources)
        sources.extend(str(v) for v in refs.values())
        q, p, r, m = (_number(x.get(k)) for k in ("quantity", "price", "revenue_yuan", "months"))
        if any(v is None for v in (q, p, r, m)) or q < 0 or p < 0 or m <= 0:
            return gap("Quantity, price, revenue and period length must be finite, with non-negative quantity/price and positive months.", sources)
        if x["price_unit"] != "CNY/" + str(x["quantity_unit"]):
            return gap("Price and quantity units do not multiply to CNY; supply a documented conversion, not an assumed one.", sources)
        period, item = str(x["period"]), str(x["item"])
        if re.search(r"^(total|subtotal|合计|总计|小计)$", item, re.I):
            return gap("Exclude totals/subtotals: the bridge needs non-overlapping product/customer observations.", sources)
        if item in rows.setdefault(period, {}):
            return gap("Duplicate item/period: exclude overlapping totals and customer/product subtotals before bridging.", sources)
        rows[period][item] = dict(x, quantity=q, price=p, revenue_yuan=r, months=m)
    periods = sorted(rows)
    if len(periods) != 2:
        return gap("Select exactly two comparable periods for the price-volume bridge.", sources)
    a, b = periods
    if set(rows[a]) != set(rows[b]):
        return gap("Product/customer scope changed: quantify new/lost items separately; do not silently bridge only the intersection.", sources)
    metadata = {(x["basis"], x["scope"], x["months"]) for by in rows.values() for x in by.values()}
    if len(metadata) != 1:
        return gap("Periods differ in length, accounting basis or scope: obtain like-for-like periods, not a straight-line annualisation.", sources)
    units = {x["quantity_unit"] for by in rows.values() for x in by.values()}
    # Quantities of different physical units cannot form a single volume or ASP.
    if len(units) != 1:
        return gap("Mixed physical units: bridge each unit cohort separately, never add unlike volumes.", sources)
    effects = {"volume": 0.0, "price": 0.0, "interaction": 0.0, "residual": 0.0}
    details = []
    figures = []
    for item in sorted(rows[a]):
        x, y = rows[a][item], rows[b][item]
        q0, q1, p0, p1 = x["quantity"], y["quantity"], x["price"], y["price"]
        r0, r1 = x["revenue_yuan"], y["revenue_yuan"]
        if not all(math.isfinite(v) for v in (q0*p0, q1*p1, (q1-q0)*p0, q0*(p1-p0), (q1-q0)*(p1-p0))):
            return gap("Price×quantity arithmetic is not finite; verify source units and amounts.", sources)
        terms = {"volume": ((q1-q0)*p0, f"({q1!r}-{q0!r})*{p0!r}"),
                 "price": (q0*(p1-p0), f"{q0!r}*({p1!r}-{p0!r})"),
                 "interaction": ((q1-q0)*(p1-p0), f"({q1!r}-{q0!r})*({p1!r}-{p0!r})"),
                 "residual": ((r1-q1*p1)-(r0-q0*p0), f"({r1!r}-{q1!r}*{p1!r})-({r0!r}-{q0!r}*{p0!r})")}
        for key, (v, expr) in terms.items():
            effects[key] += v
            figures.append({"label": f"{item}: {key}", "value": v/10000, "expr": f"({expr})/10000", "unit": "万元", "sources": list(x["refs"].values()) + list(y["refs"].values())})
        details.append({"item": item, "periods": periods, "quantity": [q0, q1], "price": [p0, p1],
                        "revenue_yuan": [r0, r1], "pq_gap_yuan": [r0-q0*p0, r1-q1*p1]})
    delta = sum(x["revenue_yuan"] for x in rows[b].values()) - sum(x["revenue_yuan"] for x in rows[a].values())
    if not all(math.isfinite(v) for v in [delta, *effects.values()]):
        return gap("Aggregated bridge arithmetic is not finite; verify source units and amounts.", sources)
    reconciled = all(abs(v) <= max(1.0, abs(r)*0.005) for d in details for v, r in zip(d["pq_gap_yuan"], d["revenue_yuan"]))
    return {"status": "ok" if reconciled else "unreconciled", "periods": periods,
            "basis": next(iter(metadata))[0], "scope": next(iter(metadata))[1], "months": next(iter(metadata))[2],
            "unit": "万元", "quantity_unit": next(iter(units)), "effects": {k: v/10000 for k, v in effects.items()},
            "revenue_change": delta/10000, "bridge_gap": (delta-sum(effects.values()))/10000,
            "mix": "Within-item price; item-volume includes mix. Interaction shown separately. Aggregate ASP is price/mix, not pure price.",
            "why": "P×Q ties to reported revenue." if reconciled else "P×Q does not tie to revenue: residual is unexplained, not a price/volume cause.",
            "sources": list(dict.fromkeys(sources)), "details": details, "figures": figures}


# Only explicit column headers are understood; prose ADR/occupancy claims are leads,
# not a source-backed quantity schedule or a contractual rental price.
_HEADERS = {
    "period": ("period", "期间"), "item": ("item", "product", "customer", "产品", "客户"),
    "quantity": ("quantity", "volume", "销量", "数量"), "quantity_unit": ("quantity unit", "quantity_unit", "数量单位"),
    "price": ("unit price", "unit_price", "单价"), "price_unit": ("price unit", "price_unit", "单价单位"),
    "revenue_yuan": ("revenue", "收入"), "revenue_unit": ("revenue unit", "revenue_unit", "收入单位"),
    "months": ("months", "期间月数"), "basis": ("basis", "口径"), "scope": ("scope", "范围"),
}


def price_volume_from_range(source: Any, sheet: str, cells: str) -> Dict[str, Any]:
    """Read an explicit operational table, with its header; caller supplies no numbers."""
    from . import explore as X
    region = X.parse_a1(cells)
    if region is None:
        return gap("Select an A1 range including the period, item, quantity, price, units, revenue, months, basis and scope headers.")
    r0, r1, c0, c1 = region
    if (r1-r0+1)*(c1-c0+1) > 6000:
        return gap("Range too large; select one non-overlapping product/customer cohort, at most 6000 cells.", [f"{sheet}!{cells}"])
    try:
        frame = X._sheet_or_fail(source, sheet)
    except Exception as exc:
        return gap(str(exc), [f"{sheet}!{cells}"])
    if r1 >= frame.shape[0] or c1 >= frame.shape[1]:
        return gap("Range extends beyond the source sheet.", [f"{sheet}!{cells}"])
    cols = {}
    for c in range(c0, c1+1):
        head = str(frame.iat[r0, c]).strip().casefold()
        for key, aliases in _HEADERS.items():
            if head in aliases:
                if key in cols:
                    return gap("Duplicate semantic headers: select one accounting basis and period table.", [f"{sheet}!{cells}"])
                cols[key] = c
    if set(cols) != set(_HEADERS):
        return gap("No comparable P×Q table: missing explicit headers " + ", ".join(sorted(set(_HEADERS)-set(cols))) + ". Obtain realised rent per area-day, occupied area-days and comparable revenue; ADR/closing occupancy prose alone is insufficient.", [f"{sheet}!{cells}"])
    observations = []
    for r in range(r0+1, r1+1):
        x = {k: frame.iat[r, c] for k, c in cols.items()}
        if all(_number(v) is None and str(v).strip() in ("", "nan", "None", "<NA>") for v in x.values()):
            continue
        multiplier = MONEY_UNITS.get(str(x.pop("revenue_unit")))
        amount = _number(x.get("revenue_yuan"))
        if multiplier is None or amount is None:
            return gap("Revenue amount/unit missing or unsupported; do not infer a monetary scale.", [f"{sheet}!{X.a1(r, cols['revenue_yuan'])}"])
        x["revenue_yuan"] = amount * multiplier
        x["refs"] = {("revenue" if k == "revenue_yuan" else k): f"{sheet}!{X.a1(r, c)}" for k, c in cols.items()}
        observations.append(x)
    result = price_volume_bridge(observations)
    result["range"] = f"{sheet}!{cells}"
    return result


def contract_for_line(source: Any, name: str) -> Any:
    """Resolve only exact tab/key or declared mapping aliases, never substring debt."""
    contracts = getattr(source, "contracts", None) or {}
    for key, c in contracts.items():
        if name.casefold() == str(key).casefold():
            return c
        aliases = ((getattr(source, "mappings", None) or {}).get(key) or {}).get("aliases") or []
        if isinstance(aliases, str):
            aliases = [aliases]
        if name.casefold() in {str(a).casefold() for a in aliases}:
            return c
    # The source frame's headline sometimes has a fuller name than its account key.
    for key, df in (getattr(source, "dfs", None) or {}).items():
        attrs = getattr(df, "attrs", None) or {}
        if name.casefold() in {str(attrs.get(k) or "").casefold() for k in ("account_name", "financials_name")}:
            return contracts.get(key)
    return None


def support_cells(source: Any, contract: Any, pattern: Any = None, limit: int = 12) -> List[Dict[str, Any]]:
    """Text on an account's own visible tab with exact addresses; imported notes aren't terms."""
    from . import explore as X
    financials = X.financial_sheets(source)
    sheets = list(dict.fromkeys(str(f["sheet"]) for f in getattr(contract, "facts", []) if f.get("sheet") and f.get("visible", True)
                                and f.get("role") != "related" and f.get("sheet") not in financials))
    found = []
    for sheet in sheets:
        try:
            frame = X._sheet_or_fail(source, sheet)
        except Exception:
            continue
        for r in range(frame.shape[0]):
            for c in range(frame.shape[1]):
                v = frame.iat[r, c]
                if isinstance(v, str) and (pattern is None or pattern.search(v)):
                    found.append({"source": f"{sheet}!{X.a1(r, c)}", "text": v[:600], "row": r, "sheet": sheet})
                    if len(found) >= limit:
                        return found
    if not found:
        for n in getattr(contract, "notes", [])[:limit]:
            text = str(n.get("text") or "")
            if n.get("sheet") not in set((getattr(source, "digest", None) or {}).get("hidden_sheets") or []) and not text.startswith("[") and (pattern is None or pattern.search(text)):
                found.append({"source": f"{getattr(contract, 'account', '')}:{n.get('ref', 'note')} (cell not located)", "text": text})
    return found


def current_portion_is_loan(source: Any, name: str) -> bool:
    """A generic current NCL line is debt only when all nonzero components tie and are loans."""
    c = contract_for_line(source, name)
    if c is None:
        return bool(LOAN_WORDS.search(name))
    parts = [f for f in c.facts if f.get("role") == "component" and _number(f.get("value")) not in (None, 0)]
    permissions = getattr(c, "permissions", {})
    return bool(parts) and all(LOAN_WORDS.search(str(f.get("line") or "")) for f in parts) and all(
        (permissions.get(f["period"]) or {}).get("explain_with_detail") for f in parts)


def debt_working_paper(source: Any, rows: List[Any], periods: List[str], patterns: Dict[str, str]) -> Dict[str, Any]:
    parts, uncertain = [], []
    for name, values in rows:
        keys = [k for k in ("stb", "ltb", "bonds", "lease", "cpl") if re.search(patterns[k], name, re.I)]
        if not keys and re.fullmatch(r"(?:bank )?(?:loans?|borrowings?)", name, re.I):
            keys = ["loan"]
        if not keys:
            continue
        if "cpl" in keys and not current_portion_is_loan(source, name):
            uncertain.append(name)
        else:
            parts.append((name, values))
    cash = next(((n, v) for n, v in rows if re.search(patterns["cash"], n, re.I)), ("", {}))
    by_period = []
    for p in periods:
        missing = [n for n, v in parts if p not in v]
        debt = sum(v[p] for _, v in parts) if parts and not missing else None
        cv = cash[1].get(p)
        net = debt-cv if debt is not None and cv is not None and not uncertain else None
        by_period.append({"period": p, "identified_debt": debt, "book_cash": cv, "net_debt": net,
                          "missing": missing + uncertain + (["cash"] if cv is None else [])})
    terms = []
    for name, _ in parts:
        c = contract_for_line(source, name)
        # Bonds/leases may be in net debt, but are not bank loan facilities.
        is_loan = bool(LOAN_WORDS.search(name)) or bool(re.search(patterns["cpl"], name, re.I) and current_portion_is_loan(source, name))
        if c is not None and is_loan:
            terms.extend(dict(x, account=getattr(c, "account", name)) for x in support_cells(source, c, TERM_WORDS))
    restrictions = []
    c = contract_for_line(source, cash[0]) if cash[0] else None
    if c is not None:
        restrictions = support_cells(source, c, RESTRICTED_WORDS)
    restricted_rows = {(x.get("sheet"), x.get("row")) for x in restrictions if x.get("row") is not None}
    for x in by_period:
        p = x["period"]
        candidates = [f for f in getattr(c, "facts", []) if f.get("role") == "component" and f.get("period") == p
                      and (f.get("sheet"), f.get("row")) in restricted_rows and not f.get("nested_in")]
        # A term without a tied component is a lead, never a made-up deduction.
        covered = {(f.get("sheet"), f.get("row")) for f in candidates}
        tied = bool(c) and (getattr(c, "permissions", {}).get(p) or {}).get("explain_with_detail")
        amount = sum(float(f["value"])/10000 for f in candidates) if restricted_rows and covered == restricted_rows and tied else None
        if amount is not None and (amount < 0 or x["book_cash"] is None or amount > x["book_cash"]):
            amount = None
        x["identified_restricted_cash"] = amount
        x["restriction_refs"] = [f"{f.get('sheet')} row {int(f['row'])+1} ({f.get('ref')})" for f in candidates] if amount is not None else []
        x["cash_after_identified_restrictions"] = x["book_cash"]-amount if amount is not None else None
        x["adjusted_indicative_net_debt"] = x["net_debt"]+amount if x["net_debt"] is not None and amount is not None else None
    interest = []
    for key, contract in (getattr(source, "contracts", None) or {}).items():
        if not re.search(patterns["fin"], str(key), re.I):
            continue
        for f in contract.facts:
            if f.get("role") == "component" and re.search(r"interest (expense|cost)|利息支出|借款利息", str(f.get("line") or ""), re.I):
                interest.append({"account": key, "period": f["period"], "value_wan": float(f["value"])/10000,
                                 "source": f"{f.get('sheet')} row {int(f['row'])+1} ({f.get('ref')})" if f.get("row") is not None else f"{key}:{f.get('ref')}",
                                 "basis": f.get("basis"), "line": f.get("line")})
    return {"basis": "Financials headline / indicative adjusted where supplied; indicative, not an agreed SPA net-debt definition",
            "parts": [n for n, _ in parts], "unclassified_current_portion": uncertain, "periods": by_period,
            "terms": list({x["source"]: x for x in terms}.values()), "cash_restrictions": restrictions,
            "interest_evidence": interest,
            "caveat": "Only identified borrowings, bonds and lease liabilities; never all liabilities. Book cash is before restrictions. No missing balance is zero. Confirm cash availability, debt-like items and completion-date refinancing."}


def render_debt(paper: Dict[str, Any]) -> List[str]:
    out = ["NET DEBT BASIS: " + paper["basis"], "Identified debt lines: " + (", ".join(paper["parts"]) or "none identified (not nil)")]
    for x in paper["periods"]:
        fmt = lambda v: "n/a" if v is None else f"{v:,.1f}"
        out.append(f"Indicative net debt {x['period']}: identified debt {fmt(x['identified_debt'])} - book cash {fmt(x['book_cash'])} = {fmt(x['net_debt'])} 万元"
                   + ("; unresolved: " + ", ".join(x["missing"]) if x["missing"] else ""))
        if x["identified_restricted_cash"] is not None:
            out.append(f"Indicative net debt after identified cash restrictions {x['period']}: {fmt(x['net_debt'])} + {fmt(x['identified_restricted_cash'])} = {fmt(x['adjusted_indicative_net_debt'])} 万元; "
                       + ", ".join(x["restriction_refs"]) + "; excludes only identified restricted cash, availability of the remainder is unconfirmed.")
    out.append(paper["caveat"])
    out.extend("CASH AVAILABILITY LEAD " + x["source"] + ": " + x["text"] for x in paper["cash_restrictions"][:4])
    out.extend("LOAN TERMS SUPPORT " + x["source"] + ": " + x["text"] for x in paper["terms"][:12])
    out.extend(f"INTEREST EXPENSE SUPPORT {x['source']}: {x['period']} {x['value_wan']:,.1f} 万元 ({x['basis']}); not a contractual rate or total finance cost"
               for x in paper["interest_evidence"][-4:])
    out.append("LOAN TERMS GAP: verify each lender/facility, drawn vs undrawn limit, rate/interest basis, secured status/collateral, contractual maturity and repayment, covenants/guarantees and subsequent refinancing. Absent terms are unknown, not unsecured or no interest; a refinancing/settlement note is not contractual maturity.")
    return out


def investigation_cues(source: Any, rows: List[Any], periods: List[str]) -> List[str]:
    """Flag unusual balances/movements as investigation leads linked to actual tabs."""
    out = []
    assets = next((v for n, v in rows if re.search(r"^(total assets$|资产总计|资产合计)", n, re.I)), {})
    for name, values in rows:
        nonzero = [(p, values[p]) for p in periods if p in values and values[p]]
        c = contract_for_line(source, name)
        if c is None:
            continue
        leads = support_cells(source, c, UNUSUAL_WORDS, limit=3)
        if leads and nonzero:
            out.append(f"TAB INVESTIGATION CUE {name}: " + " | ".join(x["source"] + ": " + x["text"] for x in leads))
        if any(v < 0 for _, v in nonzero):
            refs = [f"{f.get('sheet')} row {int(f['row'])+1} ({f.get('ref')})" for f in c.facts if f.get("row") is not None
                    and f.get("role") == "total" and f.get("basis") == "raw_schedule"][:1]
            out.append(f"UNUSUAL BALANCE {name}: negative BS balance; inspect " + (", ".join(refs) or getattr(c, "account", name)) + "; verify nature/sign, not an inferred cause.")
        for a, b in zip(periods, periods[1:]):
            if a not in values or b not in values or not assets.get(b):
                continue
            delta = values[b]-values[a]
            if abs(delta) >= 0.01*abs(assets[b]) and abs(delta) >= 0.30*max(abs(values[a]), 0.1):
                refs = [f"{f.get('sheet')} row {int(f['row'])+1} ({f.get('ref')})" for f in c.facts if f.get("row") is not None
                        and f.get("role") == "total" and f.get("period") == b and f.get("basis") == "raw_schedule"]
                out.append(f"MATERIAL MOVEMENT CUE {name} {a} -> {b}: {values[a]:,.1f} -> {values[b]:,.1f} ({delta:+,.1f}) 万元; inspect "
                           + (", ".join(refs) or getattr(c, "account", name)) + "; tie adjusted vs schedule basis and read the movement/notes before assigning a cause.")
    return out[:20]
