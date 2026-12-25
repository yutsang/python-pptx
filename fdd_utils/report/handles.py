"""How a figure reaches a sentence: the agent names it, Python prints it.

A paragraph is written with handles in place of its figures:

    {{F3}}            the amount of fact F3 of this account, in the house style of the report's language
    {{AR:F3}}         fact F3 of another account (an account name with the ref after the last colon)
    {{F3|period}}     the period of F3 as the report writes it (31 December 2024, FY2024, 2024年12月31日, 2024年度 ...)
    {{F3|abs}}        the amount without its sign (a balance below zero otherwise reads "negative CNY..." / "负...")
    {{F3|name}}       the name the databook gives F3: a line's label as its schedule writes it, an account's total by the heading the deck prints
    {{D1|up}}         a movement the agent says is an increase: Python refuses it when the figure went down, and prints the amount, with the direction in front of it
                      where the clause has not said it already ("rose by CNY1.2 million", "较2023年末增加120.0万元"; compose, below). Where a clause can be read either way
                      round the amount stands alone, and the writer is told to say the word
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


# -- the handles of a paragraph, printed where they stand ----------------------------------------------------------------------------------

#: The words a clause says a direction with, looked for only to print the direction where it is missing: they let no sentence through and refuse none (what holds a
#: direction to the figure is render_one). "增至" and "下降至" lead to a balance and not to the change, so they are not the change's direction.
_SAID = {(True, "up"): re.compile(r"(?:增加|增长|上升|上涨|升高|提高|提升|回升|攀升|扩大|新增|净增|增幅|涨幅|升幅|增加额|高出|多出)(?!至|到)|[增升涨高多](?:[了约近达出])?$"),
         (True, "down"): re.compile(r"(?:减少|下降|降低|下滑|下跌|回落|缩减|收窄|净减|减幅|降幅|跌幅|减少额|低于)(?!至|到)|[减降跌低少](?:[了约近达])?$"),
         (False, "up"): re.compile(r"\b(?:increas\w*|r[oi]se\w*|rising|gr[eo]w\w*|up|upward|higher|gain\w*|climb\w*|expan\w*|more|above)\b", re.I),
         (False, "down"): re.compile(r"\b(?:decreas\w*|fell|fall\w*|drop\w*|declin\w*|down|downward|lower\w*|reduc\w*|shr[aiu]nk\w*|less|fewer|below)\b", re.I)}
_BREAK = re.compile(r"[，。；、：！？;:!?\n]|,(?!\d)|\.(?!\d)")
_CLOSED = re.compile(r"（[^（）]*）|\([^()]*\)")
_COMPARED = re.compile(r".*(?:较|比)", re.S)
_THOUSANDS = re.compile(r"(?<![\d.,])(\d[\d,]*(?:\.\d+)?)\s*(?:千元人民币|人民币千元|千元)")


def _clause_before(text: str) -> str:
    """What the clause has said by the end of `text`: from its last comma or stop, without the brackets that are closed again. Inside a bracket that is still open
    it is what the bracket has said, or, where that is nothing, the clause the bracket belongs to."""
    clause = _CLOSED.sub("", text)
    clause = clause[max((m.end() for m in _BREAK.finditer(clause)), default=0):]
    at = max(clause.rfind("（"), clause.rfind("("))
    return clause[at + 1:] if at >= 0 and clause[at + 1:].strip() else clause


def _either_way(record: Dict[str, Any], clause: str) -> int:
    """How many dates a Chinese clause has behind its last 较 or 比 when the first of them is the change's LATER end, else 0. "2023年末余额较2024年末…" measures the earlier
    figure against the later one, and there a change that went up is "低". "与2023年末相比2024年末余额…" has the same two dates in the same places, and there it is "增加".

    Failed attempt: from d07c22b to e49c431 Python took both for the first, and printed "低9.0万元" of a balance that had gone up by 9.0 (the review of e49c431, F2).
    Which of the two a sentence is takes reading it. So no word is printed there, and the writer is told (checks.py, DIRECTION_NOT_PRINTED)."""
    from ..ai import figures
    against, periods = _COMPARED.search(clause), record.get("periods") or []
    dates = figures.period_mentions(clause[against.end():]) if against and len(periods) == 2 else []
    if not dates:
        return 0
    key = tuple(dates[0][part] for part in ("year", "month", "day") if dates[0].get(part))
    ends = [tuple(int(x) for x in str(p)[:10].split("-"))[:len(key)] for p in periods]
    return len(dates) if key == ends[1] and key != ends[0] else 0


def movement_in_place(record: Dict[str, Any], forms: List[str], printed: str, before: str, after: str, chinese: bool, as_on_1223: bool = False) -> str:
    """A change as it reads where it stands. 2026-12-23, the third deck of a real databook: forty changes were written {{D1|up}} or {{D1|down}} in clauses that said no
    direction, and the page read "较2023年末50.0万元", which says neither more nor less and can be taken for the balance itself. The agent had stated each direction, in
    the form; Python had checked it and kept it to itself. It is printed now unless the clause has the word already, or can be read either way round (_either_way):
    then the amount stands alone, and `direction_open` on the record says so when the clause says no direction of its own. `as_on_1223` prints what was printed there
    until e49c431, by which a report saved in those days is known for what it is."""
    if record.get("dkind") != "movement" or not {"up", "down"} & set(forms):
        return printed
    way = "up" if "up" in forms else "down"
    clause = _clause_before(before)
    said = _SAID[(chinese, way)]
    if chinese:
        dates = _either_way(record, clause)
        if dates and not (as_on_1223 and dates > 1):
            here = clause[_COMPARED.search(clause).end():].rstrip()
            record["direction_open"] = not any(_SAID[(True, either)].search(here) for either in ("up", "down"))
            return ("低" if way == "up" else "高") + printed if as_on_1223 else printed
        if said.search(clause.rstrip()) or re.match(r"的?(?:[增减升降涨跌]幅|增加|减少|增长|下降)(?:额)?", after):
            return printed
        return ({"up": "增长", "down": "下降"} if "pct" in forms else {"up": "增加", "down": "减少"})[way] + printed
    rest = _BREAK.split(after, maxsplit=1)[0]
    if said.search(clause) or said.search(rest) or re.search(r"\b(?:by|of|an?|the|net|plus|minus)\s*$|[+\-\u2212]\s*$", clause, re.I):
        return printed
    return ("an increase of " if way == "up" else "a decrease of ") + printed


def _copy_of(name: str, text: str) -> int:
    """Where the words `name` start at the end of `text`, however either is spaced; -1 when the text does not end with them."""
    want = [ch for ch in name.casefold() if not ch.isspace()]
    at = len(text)
    while want and at:
        at -= 1
        if text[at].isspace():
            continue
        if text[at].casefold() != want.pop():
            return -1
    return -1 if want or (at and text[at].isascii() and text[at].isalnum() and text[at - 1].isascii() and text[at - 1].isalnum()) else at


def compose(text: str, pieces: List[Tuple[int, int, str, Dict[str, Any]]], chinese: bool, as_on_1223: bool = False) -> Tuple[str, str, List[Tuple[int, int, Dict[str, Any]]], str]:
    """(the paragraph as the deck prints it, the same with everything a handle printed blanked out, where each figure stands in it, the paragraph with every handle
    printed and nothing else done to it). What is done to it, 2026-12-23, each seen in the same deck:
      * a change says its direction (movement_in_place);
      * a name typed and then printed in a bracket behind itself ("租金收入（租金收入）") is printed once: the words before the bracket are the databook's, and count as such;
      * an amount typed in thousands, as a note of the databook has it, is written as the page writes every other amount ("648.0千元", "64.8万元")."""
    plain, out, masked, placed, cursor = [], "", "", [], 0

    def typed(words: str) -> None:
        nonlocal out, masked
        plain.append(words)
        if chinese:
            words = _THOUSANDS.sub(lambda m: chinese_amount(float(m.group(1).replace(",", "")) * 1000), words)
        out, masked = out + words, masked + words

    for at, (start, end, printed, record) in enumerate(pieces):
        typed(text[cursor:start])
        cursor = end
        plain.append(printed)
        if "name" in record.get("forms", []) and re.search(r"[（(]\s*$", out) and re.match(r"\s*[)）]", text[end:]):
            head = re.sub(r"\s*[（(]\s*$", "", out)
            copy = _copy_of(printed, head)
            if copy >= 0:
                closing = re.match(r"\s*[)）]", text[end:]).end()
                plain.append(text[end:end + closing])
                cursor = end + closing
                if not any(a < len(head) and copy < b for a, b, _r in placed):          # typed: the words that stay are Python's from here on
                    out, masked = out[:copy] + printed, masked[:copy] + " " * len(printed)
                    placed.append((copy, len(out), record))
                else:
                    out, masked = out[:len(head)], masked[:len(head)]
                continue
        upto = pieces[at + 1][0] if at + 1 < len(pieces) else len(text)
        printed = record["printed"] = movement_in_place(record, record.get("forms", []), printed, out, text[end:upto], chinese, as_on_1223)
        placed.append((len(out), len(out) + len(printed), record))
        out, masked = out + printed, masked + " " * len(printed)
    typed(text[cursor:])
    lead = len(out) - len(out.lstrip())
    rendered = out.strip()
    return rendered, masked[lead:lead + len(rendered)], [(a - lead, b - lead, r) for a, b, r in placed], "".join(plain).strip()
