"""The QoE and NAV tables as evidence contracts (2026-12-14, agent.nav_qoe), so that what is written about them is held to their cells like any account.

The accounts are `__QoE__` and `__NAV__` (the double underscore is the repo's name for what is not a tab). A contract is built from a located bridge
(workbook/bridges.py) and from nothing else: pure and deterministic, same table, same contract. What it makes of the table:

  * every figure the READER SEES is a fact (the rows the sheet hides are not: a sentence cannot rest on a figure the page does not draw). A figure is
    in yuan (the table's own unit times its multiplier), with its sheet, row and column, so the verifier's wan/yuan reading applies as it does to a tab.
  * the line the table starts from and the adjustments down to the last total are COMPONENTS of that total (BASIS_RAW), and the last total is the
    account's TOTAL (BASIS_ADJUSTED): the detail check then says whether the visible lines add up to it. A table whose hidden rows hold figures does not
    add up as drawn, and the contract says so (detail_basis "untied") instead of letting a sentence call the lines its make-up.
  * a subtotal in the middle and the lines under the last total ("other considerations", which the table does not add, and a total of their own) are SUPPORT:
    citable, never part of the detail. The last total is the last one above the "other considerations" heading when the table has one.
  * the CHECK row that read 0 against the Financials is the total's tie (it is why the table was accepted at all).
  * a ratio the table itself states (a margin, a per cent row) is a derived figure of KIND_RATIO, per period, with the table's own figure: worked again from the two rows its
    formula divides when both are facts here (valid only if they give the cell's figure), otherwise the cell's own figure with no inputs.

Not here: any sentence, any word about why. A period is read from the column's header (a date, FY2024, 10M24, YTD Oct-24, 2024年1-10月...); where no header can
be read as a period, or two read as the same one, or the table has no unit, the contract is blocked with the reason, and nothing is written for the page.
"""
from __future__ import annotations

import calendar
import re
from typing import Any, Dict, List, Optional, Tuple

from .evidence_contract import (BASIS_ADJUSTED, BASIS_RAW, BASIS_SUPPORT, CHECK_DETAIL_VS_TOTAL, CHECK_TOTAL_VS_FINANCIALS, MISMATCH, NOTE_CHARS, PARSER_VERSION,
                                PASS, ROLE_COMPONENT, ROLE_SUPPORT, ROLE_TOTAL, TIE_ABSOLUTE, CheckResult, EvidenceContract, Permissions, SourceBinding,
                                _fact_id, tie_tolerance)

ACCOUNT_OF = {"QoE": "__QoE__", "NAV": "__NAV__"}
KIND_OF = {account: kind for kind, account in ACCOUNT_OF.items()}
#: the writer and the verifier read a statement type by its first two letters (a flow is IS, a balance is BS): a QoE is a flow, a NAV is a point in time
STATEMENT_TYPE = {"QoE": "IS_BRIDGE", "NAV": "BS_BRIDGE"}

_ISO = re.compile(r"^(\d{4})-(\d{2})-(\d{2})")
_YEAR = re.compile(r"^(?:FY\s*)?'?(\d{4}|\d{2})\s*(?:FY|A|E|年度|年)?$", re.I)
_N_MONTHS = re.compile(r"^(\d{1,2})\s*M\s*'?(\d{4}|\d{2})\s*[AE]?$", re.I)
_MONTH_YEAR = re.compile(r"(?:^|\b)(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[\s\-'.]*(\d{4}|\d{2})\b", re.I)
_CN_RANGE = re.compile(r"^(\d{4})\s*年\s*(\d{1,2})\s*[-–—~至到]\s*(\d{1,2})\s*月(?:份)?$")
_CN_MONTH = re.compile(r"^(\d{4})\s*年\s*(\d{1,2})\s*月(?:末|底|份)?$")
_CN_DATE = re.compile(r"^(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?$")
_YMD = re.compile(r"^(\d{4})[/.](\d{1,2})[/.](\d{1,2})$")
_DMY = re.compile(r"^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})$")
_YM = re.compile(r"^(\d{4})[/.\-](\d{1,2})$")
_MONTHS = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
_YTD = re.compile(r"\bYTD\b|累计|累計|年初至", re.I)
_LTM = re.compile(r"\bLTM\b|\bTTM\b|近十二个月|滚动12", re.I)


def _year(text: str) -> int:
    number = int(text)
    return number if number >= 100 else 2000 + number


def _month_end(year: int, month: int) -> str:
    return f"{year:04d}-{month:02d}-{calendar.monthrange(year, month)[1]:02d}"


def _day(year: int, month: int, day: int) -> Optional[str]:
    """The date in ISO form, or None for one that is on no calendar: 2023/6/31 is a slip of the sheet, and which day was meant is not Python's to say."""
    if 1 <= month <= 12 and 1 <= day <= calendar.monthrange(year, month)[1]:
        return f"{year:04d}-{month:02d}-{day:02d}"
    return None


def period_of(label: Any, fy_end_month: int = 12) -> Optional[Tuple[str, Optional[float]]]:
    """(the date the column ends, the months it covers or None when the header does not say) for a column header, or None when it is not readable as a period."""
    text = re.sub(r"\s+", " ", str(label or "")).strip()
    if not text:
        return None
    m = _ISO.match(text) or _CN_DATE.match(text) or _YMD.match(text)
    if m:
        iso = _day(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        return (iso, None) if iso else None
    m = _DMY.match(text)
    if m:
        # 31/12/2023 or 12/31/2023: the day is the number that cannot be a month; with both under 13 the writer's order is a guess, so the header is not read
        a, b = int(m.group(1)), int(m.group(2))
        day, mo = (a, b) if a > 12 >= b else ((b, a) if b > 12 >= a else (0, 0))
        iso = _day(int(m.group(3)), mo, day)
        return (iso, None) if iso else None
    m = _YM.match(text)
    if m and 1 <= int(m.group(2)) <= 12:
        return _month_end(int(m.group(1)), int(m.group(2))), None
    m = _CN_RANGE.match(text)
    if m:
        first, last = int(m.group(2)), int(m.group(3))
        if 1 <= last <= 12 and first <= last:
            return _month_end(int(m.group(1)), last), float(last - first + 1)
    m = _CN_MONTH.match(text)
    if m and 1 <= int(m.group(2)) <= 12:
        return _month_end(int(m.group(1)), int(m.group(2))), None
    m = _N_MONTHS.match(text)
    if m and 1 <= int(m.group(1)) <= 12:
        return _month_end(_year(m.group(2)), int(m.group(1))), float(m.group(1))
    m = _YEAR.match(text)
    if m:
        return _month_end(_year(m.group(1)), fy_end_month), 12.0
    m = _MONTH_YEAR.search(text)
    if m:
        month = _MONTHS[m.group(1)[:3].lower()]
        months: Optional[float] = None
        if _LTM.search(text):
            months = 12.0
        elif _YTD.search(text):
            months = float(month if fy_end_month == 12 else ((month - fy_end_month - 1) % 12) + 1)
        return _month_end(_year(m.group(2)), month), months
    return None


def unit_multiplier(unit: Any) -> Optional[float]:
    """How many yuan one unit of the table is, from the unit it is headed with (RMB'000, 千元, 万元, in millions); None when it says none."""
    text = str(unit or "").lower()
    if not text.strip():
        return None
    if re.search(r"百万|百萬|million|\bmn\b|'m\b|\brmb ?m\b", text):
        return 1_000_000.0
    if re.search(r"万元|萬元", text):
        return 10_000.0
    if re.search(r"'000|千元|thousand|\bk\b|\b000\b", text):
        return 1_000.0
    if re.search(r"cny|rmb|人民币|人民幣|元", text):
        return 1.0
    return None


def _figure(row: Any, col: str) -> Optional[float]:
    value = row.values.get(col)
    if value is None or "%" in (row.formats or {}).get(col, ""):
        return None
    return float(value)


def build_bridge_contract(bridge: Any, kind: str, *, binding: Optional[Dict[str, Any]] = None, fy_end_month: int = 12, remarks: str = "") -> EvidenceContract:
    """The contract of one located bridge (`kind` is "QoE" or "NAV"). `remarks` is what a person wrote for the page, a line each: facts the databook does not
    have (management's reason for an adjustment, a Tax DD result, a price). Each is a NOTE of kind person_remark, so a sentence may rest on it by citing it,
    as it may on a note of the databook, and the delivery can say which sentences rest on a person's word."""
    account = ACCOUNT_OF[kind]
    contract = EvidenceContract(account=account, statement_type=STATEMENT_TYPE[kind], binding=dict(binding or SourceBinding().to_dict()))
    rows = bridge.visible_rows()
    multiplier = unit_multiplier(getattr(bridge, "unit", ""))
    # -- the periods: each value column's header, read as the date it ends -------------------------------------------------
    columns: List[Tuple[str, str, Optional[float]]] = []           # (column letter, iso date, months)
    unreadable = []
    for col in bridge.value_cols:
        found = period_of(bridge.periods.get(col, ""), fy_end_month)
        if found is None:
            unreadable.append(f"{col}: '{bridge.periods.get(col, '')}'")
        else:
            columns.append((col, found[0], found[1]))
    isos = [iso for _col, iso, _m in columns]
    if unreadable or not columns:
        contract.issues.append({"code": "BRIDGE_PERIOD_UNREADABLE", "severity": "blocked",
                                "message": "the column header(s) of the table cannot be read as a period (" + ("; ".join(unreadable) or "none found") +
                                           "): nothing is written for the page, because a sentence could not say which period a figure is of"})
        return contract
    if len(set(isos)) != len(isos):
        contract.issues.append({"code": "BRIDGE_PERIOD_DUPLICATE", "severity": "blocked",
                                "message": "two columns of the table read as the same period (" + ", ".join(isos) + "): nothing is written for the page"})
        return contract
    if re.search(r"usd|us\$|hkd|eur|gbp|jpy|美元|港元|港币|港幣|欧元|歐元|英镑|日元", str(getattr(bridge, "unit", "") or ""), re.I):
        contract.issues.append({"code": "BRIDGE_CURRENCY_NOT_SUPPORTED", "severity": "blocked",
                                "message": f"the table is headed '{getattr(bridge, 'unit', '')}', which is not yuan: the writer states amounts in CNY, so nothing is written for the page"})
        return contract
    if multiplier is None:
        contract.issues.append({"code": "BRIDGE_UNIT_UNKNOWN", "severity": "blocked",
                                "message": f"the table does not say its unit ('{getattr(bridge, 'unit', '') or ''}'): a figure could be a thousand times what a sentence says, "
                                           "so nothing is written for the page"})
        return contract
    contract.periods = list(isos)
    # the writer names the latest period by the months it covers when the table says (2025年1-10月): it reads them from here, as for an income statement
    latest_months = columns[-1][2]
    contract.annualization = {"annualized": False, "months": latest_months, "factor": None, "raw_effective_date": None, "formula": ""}
    for _col, iso, months in columns:
        contract.period_meta[iso] = {"months": months, "full_period": months in (None, 12.0)}
    # -- which row is what ------------------------------------------------------------------------------------------------------
    subtotals = [i for i, r in enumerate(rows) if r.kind == "subtotal" and any(_figure(r, c) is not None for c, _i, _m in columns)]
    if not subtotals:
        contract.issues.append({"code": "BRIDGE_NO_TOTAL", "severity": "blocked",
                                "message": "the table has no total row (a row summed from the rows above it): nothing is written for the page"})
        return contract
    # the adjusted figure is the last total ABOVE the "other considerations" heading: what is listed under it has a total of its own (the tax exposure, a SUM) and the
    # table does not add it in. Taking the last total of the sheet made that exposure the account's total and every line above it a component (neon, 2026-12-14, on the
    # real example: detail_vs_total mismatch in every period). With no such heading, or no total above it, the last total of the table is the one, as before.
    heading_row = bridge.consideration_heading()
    heading = next((i for i, r in enumerate(rows) if r.row == heading_row), None) if heading_row is not None else None
    above = [i for i in subtotals if heading is None or i < heading] or subtotals
    # and of those, the last that names what the table is about (EBITDA, net assets): the real QoE works out a revenue from a formula of its own sheet too, "normalised
    # revenue", which is a subtotal to the reader and stood between the adjusted EBITDA and the heading (neon, 2026-12-14, on 42dae4e). No label names it: the last one.
    last_total = ([i for i in above if bridge.names_the_measure(rows[i].label)] or above)[-1]
    # the lines the total is worked out from, by its own formulas, when it has any: the real QoE has the revenue it is a margin of among the lines above its adjusted
    # EBITDA, and a normalisation line that is a formula of its own (=-F7), so neither "every line above" nor "every line that is no formula" is the make-up. Taken only when
    # those lines add up to the total in every period (the detail check is then true by what the sheet says AND by the figures); otherwise the position is what is left to go by.
    from_formula: Optional[set] = None
    leaves = bridge.rows_adding_up_to(rows[last_total].row)
    if leaves:
        picked = [r for r in rows if r.row in leaves and r.kind != "header" and any(_figure(r, c) is not None for c, _i, _m in columns)]

        def adds_up(col: str) -> bool:
            flat = sum(_figure(r, col) or 0.0 for r in picked) * multiplier
            total = (_figure(rows[last_total], col) or 0.0) * multiplier
            return abs(flat - total) <= tie_tolerance(flat, total)
        if picked and all(adds_up(c) for c, _i, _m in columns):
            from_formula = {r.row for r in picked}
    # the line the table starts from: the first of the lines that are components of the total
    first_component: Optional[int] = next((r.row for i, r in enumerate(rows) if i < last_total and (from_formula is None or r.row in from_formula) and r.kind != "header"
                                           and (from_formula is not None or r.kind == "line") and any(_figure(r, c) is not None for c, _i, _m in columns)), None)
    taken: set = set()
    section = ""

    def add(iso: str, basis: str, role: str, line: str, value: float, row: Any, col: str, **extra: Any) -> str:
        fid = _fact_id(account, iso, basis, line, taken)
        fact = {"id": fid, "account": account, "period": iso, "basis": basis, "role": role, "line": line, "value": float(value) * multiplier,
                "unit": "yuan", "sheet": bridge.sheet, "visible": True, "parser_version": PARSER_VERSION, "row": row.row, "column": col,
                "section": section, "address": f"{col}{row.row}", **extra}
        if role == ROLE_SUPPORT:
            # the writer's evidence lists a supporting fact under a table (claims._supporting_view): one for the subtotals in the middle, one for the lines
            # under the last total, headed by the section they sit in
            heading = "Subtotals of the table" if extra.get("stage") == "subtotal" else (section or "Lines the table does not add")
            fact.update(table="T1" if extra.get("stage") == "subtotal" else "T2", table_title=heading, where=f"{bridge.sheet}!{col}{row.row}",
                        column=bridge.periods.get(col, ""), subtotal=extra.get("stage") == "subtotal")
        contract.facts.append(fact)
        return fid

    for i, row in enumerate(rows):
        if row.kind == "header":
            section = row.label
            continue
        for col, iso, _months in columns:
            value = _figure(row, col)
            if value is None or not row.label:
                continue
            if i == last_total and row.kind == "subtotal":
                add(iso, BASIS_ADJUSTED, ROLE_TOTAL, "", value, row, col, stage="total", name=row.label)
            elif i < last_total and from_formula is not None and row.row in from_formula:
                add(iso, BASIS_RAW, ROLE_COMPONENT, row.label, value, row, col, stage="starting point" if row.row == first_component else "adjustment")
            elif row.kind == "subtotal" and i < last_total:
                add(iso, BASIS_SUPPORT, ROLE_SUPPORT, row.label, value, row, col, stage="subtotal")
            elif i < last_total and from_formula is None:
                add(iso, BASIS_RAW, ROLE_COMPONENT, row.label, value, row, col, stage="starting point" if row.row == first_component else "adjustment")
            else:
                add(iso, BASIS_SUPPORT, ROLE_SUPPORT, row.label, value, row, col, stage="not summed")
    # -- checks and permissions ---------------------------------------------------------------------------------------------------
    ok_check = bridge.check_ok is True
    previous: Optional[str] = None
    for _col, iso, months in columns:
        total = contract.total(iso, BASIS_ADJUSTED)
        total_fact = next((f for f in contract.facts if f["period"] == iso and f["role"] == ROLE_TOTAL), None)
        contract.checks.append(CheckResult(
            f"chk|{account}|{iso}|{CHECK_TOTAL_VS_FINANCIALS}", account, iso, CHECK_TOTAL_VS_FINANCIALS, PASS if ok_check and total is not None else "missing",
            inputs=[total_fact["id"]] if total_fact else [], left=total, right=total, diff=0.0,
            note="the table's CHECK row reads 0 against the Financials" if ok_check else "the table has no CHECK row that reads 0").to_dict())
        parts = [f for f in contract.facts if f["period"] == iso and f["role"] == ROLE_COMPONENT]
        if total is None:
            detail_status, flat, diff, note = "missing", None, None, "no total in this period"
        else:
            flat = sum(f["value"] for f in parts)
            diff = flat - total
            detail_status = PASS if abs(diff) <= tie_tolerance(flat, total) else MISMATCH
            note = "" if detail_status == PASS else "the lines drawn do not add up to the total (a row the sheet hides, or a total that is not the sum of the lines above it)"
        contract.checks.append(CheckResult(
            f"chk|{account}|{iso}|{CHECK_DETAIL_VS_TOTAL}", account, iso, CHECK_DETAIL_VS_TOTAL, detail_status,
            inputs=[f["id"] for f in parts] + ([total_fact["id"]] if total_fact else []), left=flat, right=total, diff=diff,
            tolerance=tie_tolerance(flat, total) if flat is not None and total is not None else None, note=note).to_dict())
        perm = Permissions()
        perm.describe_total = total is not None and ok_check
        perm.explain_with_detail = detail_status == PASS
        perm.detail_basis = "tied" if detail_status == PASS else ("untied" if detail_status == MISMATCH else "none")
        if detail_status != PASS:
            perm.reasons.append(f"detail check {detail_status}: the lines may not be written as the make-up of the total")
        elif flat is not None and total is not None and abs(diff) > max(TIE_ABSOLUTE, 0.5 * multiplier * max(1, len(parts))):
            # The tie above allows 0.5% of the total: 154.6万元 on the real NAV's 31,346.8万元, so a hidden row of 0.5万元 read "tied" and a page said "经A、B后得出" with the two
            # lines 0.5万元 short of the table's own figure (company-machine runs, 2026-12-15; QoE has three hidden rows with figures). The tie stays (tightening it refuses every
            # sentence that names the lines); what the lines miss by more than the table's own rounding (half a unit a line) is told to the writer, with no figure in it. It is not told how to write it: the first wording
            # ('write the main adjustments include', here and in the QoE brief) came back as 主要调整包括 in four of five QoE runs, a fourth item listed and the signs gone (1719557).
            perm.reasons.append("the lines drawn do not quite add up to the total in this period (a row the sheet hides, or a total that is not their sum): they are not the whole "
                                "make-up of the total; never write the total as 'after A and B', and never give their sum as all of the adjustments")
        perm.state_nil_or_first_arose = False
        perm.reasons.append("a figure the table shows as nil is nil in the table; it is not said to be nil in the company")
        if previous is not None and perm.describe_total and contract.permissions[previous]["describe_total"]:
            before, after = contract.period_meta[previous].get("months"), contract.period_meta[iso].get("months")
            if contract.statement_type.startswith("IS"):
                # a flow: two columns that both say how many months they cover must say the same number; two that say none are the same length only when they end in the
                # same month (Dec-23 and Dec-24: years; Dec-24 and Oct-25: the second may be ten months), and one that says it and one that does not is not known
                if before is not None and after is not None:
                    comparable = abs(before - after) < 0.5
                elif before is None and after is None:
                    comparable = previous[5:7] == iso[5:7]
                else:
                    comparable = False
            else:
                comparable = True                                       # a balance at two dates is a balance at two dates, whatever lies between them
            perm.compute_movement = comparable
            if not comparable:
                perm.movement_block = "the two columns cover periods of different length, or the table does not say how long they are"
                perm.reasons.append("the two columns cover periods of different length, or the table does not say how long they are; no movement is computed")
        contract.permissions[iso] = perm.to_dict()
        previous = iso
    from . import figures as CL
    CL.standard_derived(contract)
    # -- what the table states as a ratio itself (a margin, a per cent row): a derived figure with the table's own figure, registered after the movements so their D numbers do not
    #    move. When the sheet divides two rows of the table (=D19/D20) and both are facts here, they are divided again and the ratio is valid only if they give the cell's figure
    #    (CL.derive_stated_ratio); a ratio with no such formula is the cell's, said so in `where`. A sentence quotes it per period and cites its D (claims.KIND_RATIO).
    for row in rows:
        for col, iso, _m in columns:
            value = row.values.get(col)
            if value is None or not row.label or "%" not in (row.formats or {}).get(col, ""):
                continue
            operands = re.search(r"\$?[A-Z]{1,3}\$?(\d+)\s*/\s*\$?[A-Z]{1,3}\$?(\d+)", re.sub(r"(?:'[^']+'|[A-Za-z0-9_.一-鿿]+)!\$?[A-Z]{1,3}\$?\d+", "", (row.formulas or {}).get(col, "")))
            at = {f["row"]: f for f in contract.facts if f["period"] == iso}
            top, bottom = (at.get(int(operands.group(1))), at.get(int(operands.group(2)))) if operands else (None, None)
            CL.derive_stated_ratio(contract, row.label, iso, float(value), numerator=top, denominator=bottom, where=f"{bridge.sheet}!{col}{row.row}")
    # -- a subtotal in the middle that adds only adjustment lines is their total, not one more adjustment -----------------------------
    # The real QoE has a "合计" row (the cost cut-off adjustments) that is the sum of three lines above it, itself read by the adjusted EBITDA; the writer sees it as a row of
    # "Subtotals of the table" and the three lines as adjustments, and in three of five runs of 1719557 (2026-12-15) listed it as a fourth adjustment beside its own line:
    # 43.2万元 and 44.2万元 where the adjustments of the whole page move 44.2万元 (the same sentences with the lines alone were right in all ten runs before). The tie is read from
    # the sheet's own formula (rows_adding_up_to), as the total's make-up is. A subtotal that reads the line the table starts from is a running balance (reported EBITDA plus
    # the adjustments so far), not a total of adjustments, and is left as it is; a ratio row (a division, a per cent format) is no total of anything.
    by_row = {r.row: r for r in bridge.rows}
    for sub in [f for f in contract.facts if f["role"] == ROLE_SUPPORT and f.get("stage") == "subtotal" and f.get("row") is not None]:
        source = by_row.get(sub["row"])
        if source is None or any("%" in str(v) for v in (source.formats or {}).values()) or any("/" in str(v) for v in (source.formulas or {}).values()):
            continue
        leaves = bridge.rows_adding_up_to(sub["row"])
        if not leaves or first_component in leaves:
            continue
        kids = [k["id"] for k in contract.facts if k["period"] == sub["period"] and k["role"] == ROLE_COMPONENT and k.get("row") in leaves]
        if kids:
            sub["total_of"] = kids                                   # the lines' ids, replaced by their refs below
            if any(by_row[n].hidden and any(v not in (None, 0, 0.0) for v in by_row[n].values.values()) for n in leaves if n in by_row):
                sub["total_of_hidden_row"] = True                    # it also adds a row the sheet hides: the lines drawn add up to less than it
    # -- a listed item that is the exact sum of the items right under it (or above it) is their total ------------------------------
    # The tax exposure of the real NAV (17,505.9万元) and the four taxes under it (17,095.6 + 299.3 + 106.1 + 4.9) were five items to the writer, and a page said "税务风险敞口…，
    # 另有房产税…、增值税…、印花税…": a reader adding up the list counts the taxes twice (a company-machine run, 2026-12-15, two runs in a row). The tie is found as a statement
    # account's nesting is, by the figures and the sheet order (find_nesting), period by period, and a sub-item is told to the writer as one.
    from .evidence_contract import find_nesting
    for _col, iso, _m in columns:
        listed = [f for f in contract.facts if f["period"] == iso and f["role"] == ROLE_SUPPORT and f.get("stage") == "not summed"]
        under = {kid: parent for parent, kids in find_nesting(listed)["parents"].items() for kid in kids}
        for f in listed:
            if f["id"] in under:
                f["nested_in"] = under[f["id"]]                      # the parent's id, replaced by its ref below
    # The writer reads the items under "other considerations" as these notes, and as supporting rows only for the larger ones (1% of the total): the nesting has to be in the
    # note too. Run on 2026-12-15, five runs of the real NAV: the row marked nested_in was the one large part (所得税), written as "其中"; the three small taxes were notes only
    # and were listed beside the exposure in all five, once with "重复列示，但此处为单独项目".
    by_id = {f["id"]: f for f in contract.facts}
    part_of: Dict[str, str] = {}
    made_of: Dict[str, List[str]] = {}
    for f in contract.facts:
        parent = by_id.get(f.get("nested_in") or "")
        if parent is not None and f["line"] != parent["line"]:
            part_of[f["line"]] = parent["line"]
            if f["line"] not in made_of.setdefault(parent["line"], []):
                made_of[parent["line"]].append(f["line"])
    # -- the lines the table does not add: what a sentence may name as a consideration, with its figure ------------------------
    seen = set()
    #    (a line between the total and the heading, such as the revenue the margin is of, is a supporting fact above and not a consideration)
    for i, row in enumerate(rows):
        if (i <= last_total or (heading is not None and i <= heading) or row.kind not in ("line", "subtotal") or not row.label or row.label in seen
                or not any(_figure(row, col) is not None for col, _i, _m in columns)):
            continue
        figures = [f"{iso}: {_figure(row, col) * multiplier:,.0f} yuan" for col, iso, _m in columns if _figure(row, col)]
        text = f"{row.label}" + (f" ({'; '.join(figures)})" if figures else "")
        if row.label in part_of:
            text += f"; a part of {part_of[row.label]}, not an item of its own: write it under that item, never beside it"
        elif row.label in made_of:
            text += f"; made up of {', '.join(made_of[row.label])}"
        # the label decides, not the figures after it: a tax is three characters ("企业所得税" is five) and the old count of eight letters in the whole text, "yuan" included, lost it
        if len(re.findall(r"[一-鿿A-Za-z]", row.label)) >= 2:
            seen.add(row.label)
            contract.notes.append({"id": f"{account}|note|{len(contract.notes) + 1}", "kind": "other_consideration", "text": text[:NOTE_CHARS], "period": None,
                                   "sheet": bridge.sheet, "row": row.row})
    # -- what the databook says beside a row: the page printed it and the model was shown it with no ref, so no sentence could rest on it (2026-12-23) --------
    for row in rows:
        if row.label and row.remark:
            contract.notes.append({"id": f"{account}|note|{len(contract.notes) + 1}", "kind": "row_remark", "text": f"{row.label}: {row.remark}"[:NOTE_CHARS], "period": None,
                                   "sheet": bridge.sheet, "row": row.row})
    # -- what a person said about the page ------------------------------------------------------------------------------------
    for line in [x.strip() for x in re.split(r"\n+", str(remarks or "")) if x.strip()]:
        contract.notes.append({"id": f"{account}|note|{len(contract.notes) + 1}", "kind": "person_remark", "text": line[:NOTE_CHARS], "period": None,
                               "sheet": None, "origin": "person"})
    # -- short references --------------------------------------------------------------------------------------------------------
    for n, item in enumerate(sorted(contract.facts, key=lambda f: f["id"]), 1):
        item["ref"] = f"F{n}"
    ref_of = {f["id"]: f["ref"] for f in contract.facts}
    for item in contract.facts:
        if item.get("nested_in") in ref_of:
            item["nested_in"] = ref_of[item["nested_in"]]
        if item.get("total_of"):
            item["total_of"] = [ref_of[k] for k in item["total_of"] if k in ref_of]
    for n, item in enumerate(contract.notes, 1):
        item["ref"] = f"N{n}"
    return contract
