"""How a figure reaches a sentence: the agent names it, Python prints it.

A paragraph is written with handles in place of its figures:

    {{F3}}            the amount of fact F3 of this account, in the house style of the report's language
    {{AR:F3}}         fact F3 of another account (an account name with the ref after the last colon)
    {{F3|period}}     the period of F3 as the report writes it (31 December 2024, FY2024, 2024年12月31日, 2024年度 ...)
    {{F3|abs}}        the amount without its sign (a balance below zero otherwise reads "negative CNY..." / "负...")
    {{F3|name}}       the name the databook gives F3: a line's label as its schedule writes it, an account's total by the heading the deck prints
    {{D1|up}}         a movement the agent says is an increase: the amount alone, and Python refuses it when the figure went down
    {{D1|down}}       the same for a decrease
    {{D1|pct,up}}     the movement as a percentage of the earlier figure, with the direction the agent states (held the same way)
    {{D1|base}}       the period the movement is measured from, as the report writes it (its later period is {{D1|period}})
    {{D1}}            a movement with no stated direction: Python writes the direction itself ("an increase of CNY1.2 million", "增加120.0万元")
    {{C2}}            a figure `compute` made: a share or a ratio prints as a percentage, a sum, difference or annualised figure as an amount
    {{C2|times}}      a ratio as a multiple (1.8x)
    {{X1}}            a figure pinned from the grid, in the measure it was pinned with

The amount, its unit, its sign, its period and the name of its line are therefore never typed by the model next to the figure they belong to. What the model does
type (a date, a count, a percentage quoted from a note) is held to the evidence by report/checks.py."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

HANDLE = re.compile(r"\{\{\s*([^{}|]+?)\s*(?:\|\s*([^{}]*?)\s*)?\}\}")
REF = re.compile(r"^[FDNXC]\d+$")
EN_MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
FORMS = {"period", "abs", "up", "down", "pct", "times", "name", "base"}
WORDS = ("period", "name", "base")       # the forms that print words about a figure (its date, its name) and not the figure


@dataclass
class Handle:
    start: int
    end: int
    raw: str
    account: str                    # "" = the section's own account
    ref: str
    forms: List[str] = field(default_factory=list)
    problem: str = ""


def split_token(token: str) -> Tuple[str, str]:
    """("account" or "", REF) of a cite written F3 or Account:F3. The ref is what follows the last colon."""
    token = str(token or "").strip()
    if ":" in token or "：" in token:
        token = token.replace("：", ":")
        account, ref = token.rsplit(":", 1)
        return account.strip(), ref.strip().upper()
    return "", token.upper()


def parse(text: str) -> List[Handle]:
    out: List[Handle] = []
    for m in HANDLE.finditer(str(text or "")):
        account, ref = split_token(m.group(1))
        forms = [f.strip().lower() for f in re.split(r"[,|]", m.group(2) or "") if f.strip()]       # {{D2|up,pct}} and {{D2|up|pct}} both
        handle = Handle(m.start(), m.end(), m.group(0), account, ref, forms)
        if not REF.match(ref):
            handle.problem = f"'{m.group(1).strip()}' is not a ref (F3, D1, C2, X1, or Account:F3)"
        elif any(f not in FORMS for f in forms):
            handle.problem = f"unknown form '{', '.join(f for f in forms if f not in FORMS)}' (forms: {', '.join(sorted(FORMS))})"
        out.append(handle)
    return out


def is_chinese(language: str) -> bool:
    return str(language or "").strip().lower().startswith(("chi", "chn", "zh", "cn"))


# -- amounts in the house style ------------------------------------------------------------------------------------------

def english_amount(yuan: float) -> str:
    """CNY millions with two decimals, one decimal from CNY100 million, CNY1.52 billion from a thousand million; whole thousands (CNY598k)
    from CNY10 thousand to a million; yuan under CNY10 thousand. (The house style of the English report, 2026-12-11.)"""
    a = abs(float(yuan))
    if a >= 999_500_000:
        return f"CNY{a / 1e9:,.2f} billion"
    if a >= 99_950_000:
        return f"CNY{a / 1e6:,.1f} million"
    if a >= 999_500:
        return f"CNY{a / 1e6:,.2f} million"
    if a >= 1e4:
        return f"CNY{a / 1e3:,.0f}k"
    return f"CNY{a:,.0f}"


def chinese_amount(yuan: float) -> str:
    """亿元 with two decimals from a hundred million, 万元 with one decimal from ten thousand, 元 below."""
    a = abs(float(yuan))
    if a >= 1e8:
        return f"{a / 1e8:,.2f}亿元"
    if a >= 1e4:
        return f"{a / 1e4:,.1f}万元"
    return f"{a:,.0f}元"


def money(yuan: float, chinese: bool, *, signed: bool = True) -> str:
    body = chinese_amount(yuan) if chinese else english_amount(yuan)
    if signed and float(yuan) < 0 and _rounds_to_nonzero(body):
        return ("负" + body) if chinese else ("negative " + body)
    return body


def _rounds_to_nonzero(body: str) -> bool:
    return any(ch in "123456789" for ch in body)


def printed_precision(yuan: float, chinese: bool) -> float:
    """Half of the last printed unit of the house form of this amount, in yuan: how far a typed figure may sit from it and still be it."""
    a = abs(float(yuan))
    if chinese:
        return 5e5 if a >= 1e8 else 500.0 if a >= 1e4 else 0.5
    return 5e6 if a >= 999_500_000 else 5e4 if a >= 99_950_000 else 5e3 if a >= 999_500 else 500.0 if a >= 1e4 else 0.5


def percent(ratio: float, decimals: int = 1) -> str:
    return f"{abs(float(ratio)) * 100:,.{decimals}f}%"


def number(value: float) -> str:
    v = float(value)
    return f"{v:,.0f}" if abs(v - round(v)) < 1e-9 else f"{v:,.2f}".rstrip("0").rstrip(".")


# -- periods -------------------------------------------------------------------------------------------------------------

def date_words(period: str, chinese: bool) -> str:
    y, m, d = (int(x) for x in str(period)[:10].split("-"))
    return f"{y}年{m}月{d}日" if chinese else f"{d} {EN_MONTHS[m - 1]} {y}"


def period_label(period: str, *, flow: bool, chinese: bool, months: Optional[int] = None) -> str:
    """A balance at its date; a flow as the year or the months it covers (FY2024, the 9 months ended 30 September 2024, 2024年1-9月)."""
    if not period:
        return ""
    y, m, _d = (int(x) for x in str(period)[:10].split("-"))
    if not flow:
        return date_words(period, chinese)
    if months in (None, 0):
        months = 12 if m == 12 else None
    if months == 12 and m == 12:
        return f"{y}年度" if chinese else f"FY{y}"
    if months and int(months) == m:                       # a part-year from January
        if chinese:
            return f"{y}年1月" if m == 1 else f"{y}年1-{m}月"
        return f"the {int(months)} month{'' if int(months) == 1 else 's'} ended {date_words(period, False)}"
    return f"截至{date_words(period, True)}止期间" if chinese else f"the period ended {date_words(period, False)}"


# -- one handle, printed -------------------------------------------------------------------------------------------------

class RenderError(Exception):
    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code, self.message = code, message


def render_one(record: Dict[str, Any], forms: List[str], chinese: bool) -> str:
    """The text a handle prints for the evidence record it names. Raises RenderError where the form does not fit the record: a direction the
    figure does not have, a text used as a figure, a derived figure that could not be computed."""
    forms = list(forms or [])
    kind, measure = record.get("kind"), record.get("measure")
    if "name" in forms:
        if len(forms) > 1:
            raise RenderError("BAD_FORM", f"{record.get('raw') or record['cite']}: name prints the name alone; the figure is a handle of its own next to it")
        label = str(record.get("name") or "").strip()
        if not label:
            raise RenderError("NO_NAME", f"{record['cite']} has no name of its own in the databook (a line of a schedule and an account's total have one; "
                                         "a computed figure and a pinned cell do not): say what it is in words")
        return label
    if "base" in forms:
        if len(forms) > 1:
            raise RenderError("BAD_FORM", f"{record.get('raw') or record['cite']}: base prints the period alone; the movement is a handle of its own next to it")
        label = str(record.get("base_label") or "").strip()
        if not label:
            raise RenderError("NO_PERIOD", f"{record['cite']} is not a movement between two periods: base prints the period a movement is measured from")
        return label
    if "period" in forms:
        label = record.get("period_label") or ""
        if not label:
            raise RenderError("NO_PERIOD", f"{record['cite']} has no period of its own to print")
        return label
    if measure == "text":
        raise RenderError("TEXT_NOT_A_FIGURE", f"{record['cite']} is a text ({str(record.get('text') or '')[:60]!r}): cite it as a reason source, "
                                               "it prints no figure")
    if record.get("valid") is False:
        raise RenderError("NOT_COMPUTABLE", f"{record['cite']} cannot be stated: {record.get('invalid_reason') or 'it could not be computed'}")
    value = record.get("value")
    if value is None:
        raise RenderError("NO_VALUE", f"{record['cite']} holds no figure")
    direction = "up" if "up" in forms else "down" if "down" in forms else ""
    if "up" in forms and "down" in forms:
        raise RenderError("BAD_FORM", f"{record['raw']} says both up and down")
    dkind = record.get("dkind") or ""
    if dkind == "movement":
        actual = "up" if value > 0 else "down" if value < 0 else "flat"
        if direction and direction != actual:
            words = {"up": "an increase", "down": "a decrease", "flat": "no change"}
            raise RenderError("WRONG_DIRECTION", f"{record['cite']} is {words[actual]} ({record.get('formula') or 'later minus earlier'}), "
                                                 f"and the handle says {direction}")
        if "pct" in forms:
            ratio = record.get("pct")
            if ratio is None:
                raise RenderError("NO_PERCENT", f"{record['cite']} has no percentage: the earlier figure is nil")
            if abs(ratio) >= 10:
                raise RenderError("NO_PERCENT", f"{record['cite']} is a change of over 1,000% on a small base: state the two amounts, not the percentage")
            body = percent(ratio)
            if direction:
                return body
            if actual == "flat":
                return "持平" if chinese else "no change"
            return (("增长" if actual == "up" else "下降") + body) if chinese else (("an increase of " if actual == "up" else "a decrease of ") + body)
        body = money(value, chinese, signed=False)
        if direction:
            return body
        if actual == "flat":
            return "持平" if chinese else "no change"
        return (("增加" if actual == "up" else "减少") + body) if chinese else (("an increase of " if actual == "up" else "a decrease of ") + body)
    if direction:
        raise RenderError("BAD_FORM", f"{record['cite']} is not a movement: up and down are for a movement made by compute or offered as a D ref")
    if dkind in ("share", "ratio") or measure == "percent":
        ratio = record.get("pct") if record.get("pct") is not None else value
        if "times" in forms:
            return f"{float(ratio):,.1f}x"
        return ("负" if chinese and ratio < 0 else "negative " if ratio < 0 else "") + percent(ratio)
    if "pct" in forms or "times" in forms:
        raise RenderError("BAD_FORM", f"{record['cite']} is an amount: pct and times are for a share, a ratio or a movement")
    if measure == "number":
        return number(abs(value) if "abs" in forms else value)
    return money(value, chinese, signed="abs" not in forms)
