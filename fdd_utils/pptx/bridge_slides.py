"""The QoE and NAV pages of a deck, drawn from the bridge tables read off the databook (2026-12-14, agent.nav_qoe, the first end-to-end slice).

The pages are added to the deck AFTER the generator has saved it: nothing here touches the generator, its packing or its tables, so a deck made without
the tick box is the deck it always was. A page is cloned from the template's first slide (the title, the summary band, the commentary header and box,
the table placeholder: the same shapes the balance sheet page has, so its fonts and positions are the template's) and the placeholder is replaced by a
native table whose cells are the cells of the databook.

What is on a page, and who put it there:
  * the table: every figure is a cell the reader read (workbook/bridges.py); a figure that Excel keeps as 0.325 under a per cent format is shown 32.5%,
    a negative in brackets, a zero as -, a text cell ("[ - ]") as it is. Rows the sheet hides are not drawn (the sample deck omits some hidden rows and
    shows others, and no rule predicts which); the caller is told which of them hold figures.
  * the summary band: the first figure row and the subtotal rows of the last period, label and figure as the cells have them. No model.
  * the commentary: what the caller passes (verified sentences, later). With none, one line says it is not written, so a page is never mistaken for a
    finished one.

SLIDE_ORDER is data: the pages follow the others in this order, and the team may want them between the statements later. Moving them there means
moving slides in the saved deck, which this file does not do (the generator's slide order is the owner's file).
"""
from __future__ import annotations

import copy
import re
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

#: the order the pages follow the deck's own; a kind that is not in `bridges` is skipped
SLIDE_ORDER = ("QoE", "NAV")
SOURCE_SHAPES = ("projTitle", "coSummaryShape", "Text-commentary", "textMainBullets", "Table Placeholder")
#: what a page that only carries the commentary on (2/2) is cloned from
CONTINUATION_SHAPES = ("projTitle", "Text-commentary", "textMainBullets")
#: statement name, commentary header, per language (generation.py words the other pages the same way: "财务概览 - 资产负债表（项目）", "Financial Overview - Balance Sheet")
_NAMES = {
    "QoE": {"zh": ("盈利质量分析", "盈利质量分析"), "en": ("Quality of Earnings", "Quality of earnings overview")},
    "NAV": {"zh": ("净资产", "净资产分析"), "en": ("Net Assets", "Net assets overview")},
}
_PENDING = {"zh": "本部分的评论尚未生成。", "en": "The commentary for this section has not been generated yet."}
#: a one-period table (the NAV) is the narrow column of the team's page and the commentary the wide one (a photo of the team's NAV page, 2026-12-16: the table is 31% of the slide's
#: width, the box 56%, 0.35 M EMU between them; a table of several periods keeps the template's half and half)
NARROW_TABLE_WIDTH, NARROW_GAP = 3_050_000, 350_000
#: the line under each table, which the team writes on every page ("资料来源：管理层信息；<the firm>分析"). The words are the statement tables' own (gen_tables.py: the same default,
#: and the firm's name is the person's to add in `pptx.source_labels` of config.yml, not in the code)
_SOURCE = {"zh": "资料来源：管理层信息；独立分析", "en": "Source: Management information; independent analysis"}
_NOTICE_HEAD = {"zh": "重要提示：", "en": "Important notice:"}
#: below the template's table area, above its footer; and the room a table leaves at the bottom of its area for the line under it (the 23-row QoE filled the whole area and the line
#: was dropped, the company's run of 2026-12-16)
AREA_BOTTOM = 6_030_000
SOURCE_ROOM = 230_000
_FONT = "Arial"
DARK_BLUE, HEADER_BLUE, GREY_TOTAL = (0x00, 0x33, 0x8D), (0x1E, 0x4C, 0xE2), (0xD9, 0xD9, 0xD9)
#: the team's pages: a note number is white on a blue square, a per cent row is blue italic (a deck of the team's own, 2026-12-15)
NOTE_BLUE, PERCENT_BLUE = (0x2E, 0x86, 0xC1), (0x2F, 0x5C, 0xB5)
MAX_ROWS_ON_A_PAGE = 34


def _chinese(language: str) -> bool:
    return str(language or "").strip().lower() in ("chi", "chn", "chinese", "zh")


def _repeats_the_header(row: Any, bridge: Any) -> bool:
    """A row with no figure whose every cell is the period label the header above already carries: the databook's own header, which the page draws as its first row
    ("人民币千元 | 注释 | 2023年 | 2024年" under the page's own "人民币千元 | 附注 | 2023年 | 2024年", photos of a deck with the pages, 2026-12-15). It holds no figure, so the
    contract, which reads bridge.visible_rows(), is not touched."""
    texts = getattr(row, "texts", None) or {}
    if not texts or any(v is not None for v in row.values.values()):
        return False
    return all(text == bridge.periods.get(col) for col, text in texts.items())


#: what a cell holds where the figure would be and says "nothing here" (a dash, with or without the brackets the team's pages put round it)
_DASH_TEXT = re.compile(r"^\s*[\[(]?\s*[-\u2013\u2014]+\s*[\])]?\s*$")


def _placeholder(row: Any) -> bool:
    """A row that holds a dash where the figure would be ("-", "[ - ]"): no number, and not nothing."""
    return any(_DASH_TEXT.match(str(t or "")) for t in (getattr(row, "texts", None) or {}).values())


def hidden_rows_the_totals_add(bridge: Any) -> set:
    """The sheet rows the sheet hides and that a total above the "other considerations" heading is worked out from (by its own formulas, down to the lines), and that hold
    something the table can show: a figure (a zero is one: the team's NAV draws 补计提总包工程质保金 as a dash), a dash the cell holds as text, or (2026-12-17) a label and a note
    number over cells that are empty, which the total's formula reads all the same. A table that leaves the first out does not foot: the NAV of the team's report has a hidden row
    of (5) between 313,468 less 4,339 and 309,129, and the page drew 313,468, (4,118), (216) and 309,129, five off (a deck with the pages, 2026-12-15). The other two are shown
    because the formula is the evidence that the row is one of the total's lines, and the page can say so (a note number with nothing beside it is the row of the team's page that
    has no figure); a hidden row with no note number and no figure stays out, as a spacer is. A hidden row that no total adds (the tax items under the exposure, which the team's
    page leaves out) stays out. Ratio rows are not totals of lines. The contract is not touched: it reads bridge.visible_rows(), so no sentence rests on these rows, and the delivery
    says which were drawn."""
    heading = bridge.consideration_heading()
    leaves: set = set()
    read: set = set()
    for row in bridge.visible_rows():
        if row.kind != "subtotal" or (heading is not None and row.row > heading):
            continue
        if any("%" in str(v) for v in (row.formats or {}).values()) or any("/" in str(v) for v in (row.formulas or {}).values()):
            continue
        leaves.update(bridge.rows_adding_up_to(row.row) or [])
        read.update(bridge.rows_read_by(row.row) if hasattr(bridge, "rows_read_by") else [])
    drawn = {r.row for r in bridge.rows if r.hidden and r.row in leaves and r.kind not in ("blank", "check", "header")
             and (any(v is not None for v in r.values.values()) or _placeholder(r))}
    drawn |= {r.row for r in bridge.rows if r.hidden and r.row in read and r.kind == "header" and (r.label or "").strip() and (r.note or "").strip()}
    return drawn


def display_rows(bridge: Any) -> List[Any]:
    """The rows that are drawn: not hidden (except those a total adds, hidden_rows_the_totals_add), not a CHECK row, not blank, and not the databook's own header
    repeated under the page's."""
    shown = {r.row for r in bridge.visible_rows()} | hidden_rows_the_totals_add(bridge)
    return [r for r in bridge.rows if r.row in shown and not _repeats_the_header(r, bridge)]


def rows_not_drawn(bridge: Any) -> List[Tuple[int, str, str, str]]:
    """[(sheet row, label, note number, why)] for every row of the sheet that carries a note number, a zero, a dash or a label over empty cells and that the page does not draw, with
    the reason (2026-12-17: the real NAV's 补计提总包工程质保金 is on the team's page with note 1 and a dash and was not on ours, and nothing said why). Rows that hold a figure other
    than zero are not here: the delivery already lists those (bridge.hidden_with_values). Only a hidden row can be left out, so the reason is always the sheet's own: it hides the row and
    no total above the "other considerations" heading reads it; a row a total reads is drawn (hidden_rows_the_totals_add)."""
    drawn = {r.row for r in display_rows(bridge)}
    with_figures = {r.row for r in bridge.hidden_with_values()}
    out: List[Tuple[int, str, str, str]] = []
    for row in bridge.rows:
        if row.row in drawn or row.row in with_figures or row.kind in ("blank", "check") or _repeats_the_header(row, bridge):
            continue
        has_value = any(v is not None for v in row.values.values())
        if not ((row.note or "").strip() or has_value or _placeholder(row)):
            continue                                    # a label-only heading with no note is not an item
        what = "a zero" if has_value else ("a dash" if _placeholder(row) else "empty value cells")
        out.append((row.row, row.label, (row.note or "").strip(),
                    ("the sheet hides the row" if row.hidden else "the row is not drawn") + f", its cells hold {what}, and no total above the 'other considerations' heading reads it"))
    return out


def format_value(row: Any, col: str) -> str:
    """One cell as the deck shows it: 1,234 / (1,234) / - / 32.5% / the text the cell holds."""
    text = (getattr(row, "texts", None) or {}).get(col)
    value = row.values.get(col)
    if value is None:
        return text or ""
    if "%" in (getattr(row, "formats", None) or {}).get(col, ""):
        return f"{value * 100:.1f}%"
    rounded = int(round(value))
    if value == 0:
        return "-"
    if rounded == 0:
        # a figure that is not zero and rounds to it is what the sheet's own format shows: (0) for -0.116 ("调减固定资产账面价值 (0)" on the team's page), 0 for 0.4;
        # a dash is for a zero only
        return "(0)" if value < 0 else "0"
    return f"({abs(rounded):,})" if rounded < 0 else f"{rounded:,}"


def summary_text(bridge: Any, language: str) -> str:
    """One line for the summary band, from the cells and nothing else: the last period, then the first figure row and the subtotals, each as its label and figure."""
    rows = [r for r in display_rows(bridge) if not r.hidden]
    if not rows or not bridge.value_cols:
        return ""
    col = bridge.value_cols[-1]
    period = bridge.periods.get(col, "")
    chosen: List[Any] = []
    for row in rows:
        if row.values.get(col) is None or "%" in (row.formats or {}).get(col, ""):
            continue
        if not chosen or row.kind == "subtotal":
            chosen.append(row)
    parts = [f"{r.label} {format_value(r, col)}" for r in chosen[:4] if r.label]
    unit = f" ({bridge.unit})" if bridge.unit else ""
    head = f"{period}：" if _chinese(language) and period else (f"{period}: " if period else "")
    return head + ("；" if _chinese(language) else "; ").join(parts) + unit + ("。" if _chinese(language) else ".")


def _rgb(triple):
    from pptx.dml.color import RGBColor
    return RGBColor(*triple)


def _set_runs(shape: Any, lines: Sequence[str]) -> None:
    """Replace the text of a cloned text box with `lines`, one paragraph each, keeping the first paragraph's and first run's formatting."""
    frame = shape.text_frame
    first = frame.paragraphs[0]
    template_paragraph = copy.deepcopy(first._p)
    for extra in list(frame.paragraphs)[1:]:
        extra._p.getparent().remove(extra._p)
    for run in list(first.runs)[1:]:
        run._r.getparent().remove(run._r)
    lines = list(lines) or [""]
    if first.runs:
        first.runs[0].text = lines[0]
    else:
        first.text = lines[0]
    for line in lines[1:]:
        clone = copy.deepcopy(template_paragraph)
        first._p.getparent().append(clone)
    for paragraph, line in zip(frame.paragraphs, lines):
        if paragraph.runs:
            paragraph.runs[0].text = line
            for run in list(paragraph.runs)[1:]:
                run._r.getparent().remove(run._r)
        else:
            paragraph.text = line


_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_BULLET_CHOICE = {_A + name for name in ("buNone", "buAutoNum", "buChar", "buBlip")}
_NO_AMOUNT = {"zh": "各期均无金额", "en": "no amount in any period"}
#: what a numbered item says when the databook has no remark for it and the writer found no reason (2026-12-17). The team's page says, for every item, why it was adjusted, how it was
#: treated and what it does to the figure, which is management's word and is not in the table; the page used to copy the table's figures there instead ("2023年为-37.8万元"), which the
#: table beside it already shows. A line that says what is missing, and a delivery finding that lists it, is what a person can act on.
_REASON_PENDING = {"zh": "（待补充：调整原因、处理方式及影响）", "en": "(to be added: why it was adjusted, how it was treated and its effect)"}
#: what an item that was NOT looked into says besides (2026-12-17, the owner: only an item the databook was really searched for is marked as lacking evidence): the search never ran, or ran out of budget.
#: An item that was searched and found nothing, or nothing enough, has the plain marker; the delivery says which of the four (agent/nav_qoe.item_statuses).
_PENDING_WHY = {"not_searched": {"zh": "；尚未在databook中查找", "en": "; the databook has not been searched for it"},
                "budget_stopped": {"zh": "；查找次数已用完", "en": "; the search ran out of budget"},
                "model_error": {"zh": "；查找时模型出错，下次下载会再查", "en": "; the search failed on a model error, the next download looks again"}}


def pending_text(chinese: bool, status: str = "") -> str:
    """The marker of an item with no reason: (待补充：…) and, for an item the databook was not searched for, why not."""
    base = _REASON_PENDING["zh" if chinese else "en"]
    extra = (_PENDING_WHY.get(status) or {}).get("zh" if chinese else "en", "")
    return base[:-1] + extra + base[-1] if extra else base


def _yi(yuan: float) -> str:
    """`4.27亿元`: two decimals, half up from the exact value, so a figure the page writes is the one the verifier reads back (4.27亿 for 427,350 千元; 4.28亿 is refused)."""
    from decimal import ROUND_HALF_UP, Decimal
    return f"{(Decimal(str(float(yuan))) / Decimal(100000000)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,.2f}亿元"


_WAN_AMOUNT = re.compile(r"(?<![\d.,])(-?\d[\d,]*(?:\.\d+)?)\s*万元")


def in_yi(text: str, yi_from: float = 0) -> str:
    """A sentence the verifier passed, with each amount written in 万元 that is `yi_from` yuan or more written in 亿元 as the schedule writes it (agent.nav_qoe_yi_from; 0 = nothing
    changes). The brief tells the writer where 亿元 begins and the company's run of dfefced still wrote 30,912.9万元 in the NAV band beside a schedule in 亿元. The figure is the one the
    verifier passed, only in the unit the page uses: the same rounding the schedule uses (`_yi`), which is the one the verifier reads 亿元 back with."""
    if not yi_from or "万元" not in text:
        return text

    def one(found: Any) -> str:
        try:
            yuan = float(found.group(1).replace(",", "")) * 10000
        except ValueError:
            return found.group(0)
        return _yi(yuan) if abs(yuan) >= yi_from else found.group(0)
    return _WAN_AMOUNT.sub(one, text)


def _amount_text(yuan: float, yi_from: float = 0) -> str:
    """An amount as the page's sentences write it: 万元 to one decimal from 10,000 yuan up (half up from the exact value, as the evidence view's _wan), yuan below. From `yi_from`
    yuan up (the team writes 4.27亿元 for 42,735万, config `agent.nav_qoe_yi_from`; 0 = never, as before) it is 亿元 to two decimals, and a figure below 10,000 yuan is whole yuan
    (the team writes whole yuan for a small figure; the run of 2026-12-16 wrote the cents of the cell). The setting is the page written as the team writes it; without it nothing changes."""
    from fdd_utils.ai.figures import _wan
    if yi_from and abs(yuan) >= yi_from:
        return _yi(yuan)
    if abs(yuan) < 10000:
        return f"{yuan:,.0f}元" if yi_from or abs(yuan - round(yuan)) < 0.005 else f"{yuan:,.2f}元"
    return _no_zero_decimal(f"{_wan(yuan):,.1f}万元")


def _no_zero_decimal(text: str) -> str:
    """`2,446.0万元` as the team writes it, `2,446万元` (and `1万元`, `116元`): a figure whose one decimal is 0 has none. The value is the same and so is what the verifier reads back."""
    return re.sub(r"(?<![\d.])(\d[\d,]*)\.0万元", r"\1万元", text)


def tidy_amounts(text: str, yi_from: float = 0) -> str:
    """A sentence the verifier passed, with its amounts as the page writes them: 亿元 from `yi_from` (in_yi) and no `.0` on a 万元 figure."""
    return _no_zero_decimal(in_yi(text, yi_from))


def _item_text(row: Any, bridge: Any, language: str, yi_from: float = 0) -> str:
    """What the databook's own cells say about one item, period by period: `2023年为-37.8万元，2025年1-7月为411.8万元`. A period with no figure or a zero is left out; a text cell
    ("[ - ]", "无法匡算") is quoted as it is. Chinese amounts are in 万元 from the table's unit; a table whose unit says none, and English, quote the figures of the table."""
    from fdd_utils.ai.bridge_contract import unit_multiplier
    chinese = _chinese(language)
    multiplier = unit_multiplier(getattr(bridge, "unit", "")) if chinese else None
    parts, quoted = [], []
    for col in bridge.value_cols:
        value, period = row.values.get(col), bridge.periods.get(col, "")
        text = (getattr(row, "texts", None) or {}).get(col)
        if value is None and text:
            if text not in quoted:
                quoted.append(text)
            continue
        if value is None or value == 0 or "%" in (row.formats or {}).get(col, ""):
            continue
        shown = _amount_text(value * multiplier, yi_from) if multiplier else format_value(row, col)
        if len(bridge.value_cols) == 1:                 # the header already says which date it is
            parts.append(shown)
        else:
            parts.append(f"{period}为{shown}" if chinese else f"{period}: {shown}")
    if parts:
        return ("，" if chinese else "; ").join(parts)
    if quoted:
        return "表中为“" + "”、“".join(quoted) + "”" if chinese else "the table has " + ", ".join(f"'{q}'" for q in quoted)
    return ""


#: the item of the table that says the tax exposure, and the sentence the team's own pages put under it, which is the same from one project to the next: only the taxes differ
#: (QoE: 尽调期间，目标公司主要存在房产税、增值税以及印花税的税务风险敞口。详见税务主要发现). The owner's word, 2026-12-15: "两个的税务都和原本项目组的差不多，只是涉及的税项可能有分别，
#: 分析是死的，可以写死". The taxes are the labels of the lines the item adds up from, so no figure and no tax is the page's own. V2, 2026-12-22: where the sheet hides one of
#: those lines the sentence is said without the taxes. What a sheet hides is named in no sentence, and the taxes that are left would pass for all of them.
_TAX_RISK = re.compile(r"税务风险|税务敞口|税项风险|tax\s+(?:risk|exposure)", re.I)
_TAX_NOTE = {"zh": "尽调期间，目标公司主要存在{names}的税务风险敞口，详见税务主要发现。",
             "en": "During the due diligence period the target company's tax exposure mainly relates to {names}; see the key tax findings."}
_TAX_NOTE_NO_NAMES = {"zh": "尽调期间，目标公司存在税务风险敞口，详见税务主要发现。",
                      "en": "During the due diligence period the target company had a tax exposure; see the key tax findings."}


def _joined(names: Sequence[str], chinese: bool) -> str:
    """`房产税、增值税以及印花税` as the team writes it; `property tax, VAT and stamp duty` in English."""
    if len(names) == 1:
        return names[0]
    return ("、".join(names[:-1]) + "以及" + names[-1]) if chinese else (", ".join(names[:-1]) + " and " + names[-1])


def _tax_note(row: Any, bridge: Any, language: str) -> str:
    """The fixed sentence for a tax-exposure item, with the taxes read from the lines it adds up from; "" for any other item or when it has no line under it that holds a figure."""
    if not _TAX_RISK.search(row.label or ""):
        return ""
    by_row = {r.row: r for r in bridge.rows}
    chinese = _chinese(language)
    lines = [by_row[leaf] for leaf in bridge.rows_adding_up_to(row.row) or [] if leaf in by_row and by_row[leaf].label and any(v for v in by_row[leaf].values.values())]
    if any(line.hidden for line in lines):
        return _TAX_NOTE_NO_NAMES["zh" if chinese else "en"]
    names = list(dict.fromkeys(line.label.strip() for line in lines))
    if not names:
        return ""
    return _TAX_NOTE["zh" if chinese else "en"].format(names=_joined(names, chinese))


_RATIO_OPERANDS = re.compile(r"\$?[A-Z]{1,3}\$?(\d+)\s*/\s*\$?[A-Z]{1,3}\$?(\d+)")
_CROSS_SHEET = re.compile(r"(?:'[^']+'|[A-Za-z0-9_.一-鿿]+)!\$?[A-Z]{1,3}\$?\d+")


def _is_ratio(row: Any) -> bool:
    return any("%" in str(f) for f in (getattr(row, "formats", None) or {}).values())


def _band_rows(bridge: Any) -> Dict[str, Any]:
    """The rows the band speaks of, found as the contract finds them: the table's total (the last subtotal above the 'other considerations' heading that names what the table is about),
    the line it starts from and the lines it adds (by the sheet's own formulas), and the table's ratio row of that total. {} when the table has no total. A line the sheet hides is
    not among them (V2, 2026-12-22): the table draws it where the total needs it, and no sentence names it; `whole` says whether every line is there."""
    rows = bridge.visible_rows()
    heading = bridge.consideration_heading()
    at = next((i for i, r in enumerate(rows) if r.row == heading), None) if heading is not None else None
    subtotals = [i for i, r in enumerate(rows) if r.kind == "subtotal" and not _is_ratio(r) and any(v is not None for v in r.values.values())]
    above = [i for i in subtotals if at is None or i < at] or subtotals
    if not above:
        return {}
    total_at = ([i for i in above if bridge.names_the_measure(rows[i].label)] or above)[-1]
    total = rows[total_at]
    leaves = bridge.rows_adding_up_to(total.row)
    by_row = {r.row: r for r in bridge.rows}
    if leaves:
        lines = [by_row[n] for n in leaves if n in by_row and by_row[n].kind != "header" and any(v is not None for v in by_row[n].values.values())]
    else:
        lines = [r for r in rows[:total_at] if r.kind == "line" and any(v is not None for v in r.values.values())]
    ratio = None
    for r in rows:
        if not _is_ratio(r) or not r.label:
            continue
        for formula in (r.formulas or {}).values():
            found = _RATIO_OPERANDS.search(_CROSS_SHEET.sub("", formula or ""))
            if found and int(found.group(1)) == total.row:
                ratio = r
                break
        if ratio is not None:
            break
    if ratio is None:
        ratio = next((r for r in rows[total_at + 1:] if _is_ratio(r) and r.label and bridge.names_the_measure(r.label)), None)
    return {"total": total, "start": lines[0] if lines and not lines[0].hidden else None, "lines": [r for r in lines[1:] if not r.hidden], "ratio": ratio,
            "whole": not any(r.hidden for r in lines)}


def _first_heading_items(schedule: Sequence[Dict[str, str]]) -> List[str]:
    """The names of the numbered items under the first heading of the schedule (QoE: 示意性会计调整), and no further."""
    names: List[str] = []
    seen_heading = False
    for part in schedule:
        if part["type"] == "heading":
            if seen_heading:
                break
            seen_heading = True
        elif part["type"] == "item" and seen_heading:
            names.append(part["lead"])
    return names


def _consideration_names(bridge: Any, schedule: Sequence[Dict[str, str]]) -> List[str]:
    """The items listed under 'other considerations', by name, and not the lines under an item."""
    label = next((r.label for r in bridge.visible_rows() if r.row == bridge.consideration_heading()), "")
    names: List[str] = []
    inside = False
    for part in schedule:
        if part["type"] == "heading":
            inside = bool(label) and part["lead"].startswith(label)
        elif part["type"] == "item" and inside:
            names.append(part["lead"])
    return names


def _in_words(items: Sequence[str], chinese: bool, last: str = "以及") -> str:
    items = [str(i) for i in items if str(i)]
    if len(items) <= 1:
        return "".join(items)
    return ("、".join(items[:-1]) + last + items[-1]) if chinese else (", ".join(items[:-1]) + " and " + items[-1])


def _cells(row: Any, bridge: Any, chinese: bool, yi_from: float) -> List[str]:
    """One row's figure in every period, as a sentence writes them: Chinese in 万元 / 亿元 from the table's unit, the per cent as the cell shows it; English the table's own figures."""
    from fdd_utils.ai.bridge_contract import unit_multiplier
    multiplier = unit_multiplier(getattr(bridge, "unit", "")) if chinese else None
    out: List[str] = []
    for col in bridge.value_cols:
        value = row.values.get(col)
        if value is None:
            return []
        out.append(_amount_text(value * multiplier, yi_from) if (multiplier and not _is_ratio(row)) else format_value(row, col))
    return out


#: an item under "other considerations" that is the premium of the target property over its book value: the table itself says the agreed asset price is a consideration and is not in
#: the net assets above it, which the team's band says in a bracket after the adjusted figure ("3.09亿元（未考虑目标物业的商定资产价格）")
_PROPERTY_PREMIUM = re.compile(r"溢价|商定|premium|agreed", re.I)
_NOT_AGREED_PRICE = {"zh": "（未考虑目标物业的商定资产价格）", "en": " (before the agreed asset price of the target property)"}


def python_band(bridge: Any, kind: str, language: str = "english", yi_from: float = 0) -> List[str]:
    """The three sentences under a page's title, written from the table's cells with no model (agent.nav_qoe_band, 2026-12-16). The team's page writes them one way
    (QoE: the table is the normalised performance / the EBITDA and its margin in every period / the illustrative accounting adjustments it lists; NAV: the adjustments to the net
    assets of the management accounts / the net assets of the date before and after / the other considerations), and a model wrote them three different ways in three runs, two of them
    wrong in a way the verifier cannot see (a subtotal row and the tax exposure named as adjustments; the management figure dropped). The names are the databook's labels and the
    figures its cells. [] where the table lacks what a sentence needs (no unit, no total): the page then has no band of its own and the model's sentences stand."""
    from fdd_utils.ai.bridge_contract import unit_multiplier
    chinese = _chinese(language)
    if chinese and not unit_multiplier(getattr(bridge, "unit", "")):
        return []
    found = _band_rows(bridge)
    if not found:
        return []
    total, start, lines, ratio = found["total"], found["start"], found["lines"], found["ratio"]
    periods = [bridge.periods.get(col, "") for col in bridge.value_cols]
    schedule = item_schedule(bridge, language, yi_from)
    if kind == "QoE":
        amounts = _cells(total, bridge, chinese, yi_from)
        margins = _cells(ratio, bridge, chinese, yi_from) if ratio is not None else []
        names = _first_heading_items(schedule)
        if not amounts or not all(periods):
            return []
        if chinese:
            label = "正常化调整后的EBITDA" if "正常化" in total.label else ("示意性会计调整后的EBITDA" if "示意性" in total.label else total.label)
            when = _in_words(periods, True, last="和")
            second = f"{when}，目标公司{label}为{_in_words(amounts, True)}" + (f"，EBITDA%为{_in_words(margins, True)}" if margins else "") + "。"
            out = [f"下表列示了目标公司经{'正常化调整后' if '正常化' in total.label else '调整后'}的经营表现。", second]
            if names:
                out.append(f"示意性会计调整包括{_in_words(names, True)}。")
        else:
            unit = f" ({bridge.unit})" if getattr(bridge, "unit", "") else ""
            second = f"In {_in_words(periods, False)}, {total.label} was {_in_words(amounts, False)}" + (f", and {ratio.label} was {_in_words(margins, False)}" if margins else "") + f"{unit}."
            out = ["The table below presents the target's performance after adjustments.", second]
            if names:
                out.append(f"The adjustments listed include {_in_words(names, False)}.")
        return out
    if kind == "NAV":
        if start is None:
            return []
        date = periods[-1] if periods else ""
        before, after = _cells(start, bridge, chinese, yi_from)[-1:], _cells(total, bridge, chinese, yi_from)[-1:]
        adjustments = [r.label.strip() for r in lines if any(v for v in r.values.values())]
        others = _consideration_names(bridge, schedule)
        premium = any(_PROPERTY_PREMIUM.search(name) for name in others)
        if not (before and after and date):
            return []
        if chinese:
            out = []
            if adjustments:
                out.append(f"我方基于管理层账面净资产，提出了{_in_words(adjustments, True)}的会计示意性调整。")
            out.append(f"截至{date}，管理层账面净资产为{before[0]}，经示意性调整后的净资产为{after[0]}{_NOT_AGREED_PRICE['zh'] if premium else ''}。")
            if others:
                out.append(f"建议贵方在净资产中考虑{'、'.join(others)}等其他考虑事项。")
        else:
            unit = f" ({bridge.unit})" if getattr(bridge, "unit", "") else ""
            out = []
            if adjustments:
                out.append(f"Starting from the net assets of the management accounts, we propose illustrative adjustments for {_in_words(adjustments, False)}.")
            out.append(f"As at {date}, the net assets of the management accounts were {before[0]} and the net assets after the illustrative adjustments {after[0]}{unit}"
                       f"{_NOT_AGREED_PRICE['en'] if premium else ''}.")
            if others:
                out.append(f"We suggest the buyer also consider {_in_words(others, False)} as other considerations.")
        return out
    return []


def _adjustments_block(bridge: Any, language: str, yi_from: float, see_bs: bool = False, own_opening: bool = True) -> List[Dict[str, str]]:
    """The box of the team's NAV page opens with the adjustments, before the other considerations (a photo of its page, 2026-12-16): the heading the table itself has over them
    ("示意性调整") and one paragraph, "截至2025年7月31日，目标公司管理层账面净资产为3.13亿元，经示意性调整后的净资产为3.09亿元，我方识别出的影响2025年7月31日净资产金额的示意性调整包括：
    1）…；2）…；3）…". The figures and the names are the table's. [] where the table does not have the lines or says no unit."""
    from fdd_utils.ai.bridge_contract import unit_multiplier
    chinese = _chinese(language)
    if chinese and not unit_multiplier(getattr(bridge, "unit", "")):
        return []
    found = _band_rows(bridge)
    if not found or found["start"] is None or not bridge.value_cols:
        return []
    names = [r.label.strip() for r in found["lines"] if any(v for v in r.values.values())]
    before, after = _cells(found["start"], bridge, chinese, yi_from)[-1:], _cells(found["total"], bridge, chinese, yi_from)[-1:]
    date = bridge.periods.get(bridge.value_cols[-1], "")
    if not (names and before and after and date):
        return []
    rows = bridge.visible_rows()
    start_at = next((i for i, r in enumerate(rows) if r.row == found["start"].row), 0)
    heading = next((r.label for r in rows[start_at:] if r.kind == "header" and r.label and not any(v is not None for v in r.values.values())), "")
    if chinese:
        listed = "；".join(f"{i}）{name}" for i, name in enumerate(names, 1))
        text = f"截至{date}，目标公司管理层账面净资产为{before[0]}，经示意性调整后的净资产为{after[0]}，我方识别出的影响{date}净资产金额的示意性调整包括：{listed}" + (f"，{_LINK_WORDS['bs'][0]}。" if see_bs else "。")
    else:
        listed = "; ".join(f"{i}) {name}" for i, name in enumerate(names, 1))
        text = (f"As at {date}, the net assets of the management accounts were {before[0]} and the net assets after the illustrative adjustments {after[0]}; the adjustments we identified {'are' if found['whole'] else 'include'}: "
                f"{listed}" + (f"; {_LINK_WORDS['bs'][1]}." if see_bs else "."))
    label = heading or ("示意性调整" if chinese else "Illustrative adjustments")
    unit = "" if chinese or not getattr(bridge, "unit", "") else f" ({bridge.unit})"          # English quotes the table's own figures, so the unit is said at the first heading
    # V2, 2026-12-21: the paragraph above is Python's own wording of the page's opening. It stays the default (a page whose writer said nothing still opens as the
    # team's does), and a writer that opens the page itself (body paragraphs of the section) replaces it: the heading is kept, the paragraph is not said twice.
    if not own_opening:
        return [{"type": "heading", "no": "", "lead": label + unit, "label": label, "text": ""}]
    return [{"type": "heading", "no": "", "lead": label + unit, "label": label, "text": ""},
            {"type": "note", "no": "", "lead": "", "text": text, "italic": False}]


def _with_cause(why: str, cause: str, chinese: bool) -> str:
    """The databook's own remark (or the fixed tax sentence) and then the reason the writer found. The remark ends in its own full stop, so the joint takes it off before it adds
    one (the run of 2026-12-16 on the real QoE drew '。。' where the tax sentence met a reason)."""
    if not (why and cause):
        return why or cause
    if re.search(r"[。.]\s*[（(][^（()）]*[）)]\s*$", why):          # V2, 2026-12-23: "...准备。（待核实）" is a finished sentence with a remark of its own after it, and got a "。" more
        return why.rstrip() + ("" if chinese else " ") + cause
    return why.rstrip("。.；; ") + ("。" if chinese else ". ") + cause


_CLAUSE = re.compile(r"(?:[^，。；！？,;.]|(?<=\d),(?=\d)|\.(?!\s|$))+(?:[，。；！？;.]+|,(?!\d))?\s*")


def _clauses(text: str) -> List[Tuple[str, bool]]:
    """(each clause without its punctuation, whether a sentence ends with it)."""
    out = [(re.sub(r"\s+", " ", c.strip(" ，。；！？,;.\n\t")).casefold(), c.strip()[-1:] in "。；！？;.") for c in _CLAUSE.findall(str(text or ""))]
    return [(c, ends) for c, ends in out if c]


def is_the_remark(text: str, said: str) -> bool:
    """Whether `text` is whole sentences of `said`, word for word, commas and full stops aside: the only case in which the page can leave it out and lose nothing.

    Failed attempt, both of 2026-12-23: a paragraph with four fifths of its characters in runs the remark has too was not printed, and the end of one that said the
    remark again was cut off ("该调整与应收账款的50.0万元对应，管理层预计无法收回。"). By that measure "管理层预计可以收回" is "管理层预计无法收回", 50.0 is 500.0, and a sentence
    lost its condition with its end (the review of e49c431, F5). What was checked is printed whole now, and what is close to the remark is told to the writer (near_the_remark)."""
    mine, theirs = _clauses(text), _clauses(said)
    n = len(mine)
    return bool(n) and any([c for c, _e in theirs[i:i + n]] == [c for c, _e in mine] and (i == 0 or theirs[i - 1][1]) and (i + n == len(theirs) or theirs[i + n - 1][1])
                           for i in range(len(theirs) - n + 1))


def _close(text: str, said: str) -> bool:
    text, said = (re.sub(r"[\W_]+", "", str(t or "")).casefold() for t in (text, said))
    runs = {said[i:i + 4] for i in range(len(said) - 3)}
    covered = {j for i in range(len(text) - 3) if text[i:i + 4] in runs for j in range(i, i + 4)}
    return bool(text) and (len(covered) >= 0.8 * len(text) or text in said)


def near_the_remark(text: str, said: str) -> str:
    """The words `text` closes with (or all of it) that are nearly the remark's: four fifths of their characters stand in runs of four or more that `said` has too. The
    page prints the remark right before them. Whether they say the same thing or the opposite takes reading, so this decides nothing: it is what the writer is shown."""
    text = str(text or "").strip()
    if not said or not text:
        return ""
    if _close(text, said):
        return text
    clauses = _CLAUSE.findall(text)
    at = len(clauses)
    while at > 1 and _close(clauses[at - 1], said):
        at -= 1
    return "".join(clauses[at:]).strip()


def remarks_of(bridge: Any) -> Dict[str, str]:
    """{an item's name: what the databook says beside it}, as the page prints it."""
    return {row.label: str(getattr(row, "remark", "") or "").strip() for row in display_rows(bridge) if not row.hidden and str(getattr(row, "remark", "") or "").strip()}


def item_schedule(bridge: Any, language: str = "english", yi_from: float = 0, causes: Optional[Dict[str, str]] = None, see_bs: bool = False,
                  status: Optional[Dict[str, str]] = None, traces: Optional[Dict[str, str]] = None, own_opening: bool = True) -> List[Dict[str, str]]:
    """The commentary of a page that does not need a model: every item of the table that has a note number (and every line with an amount under 'other considerations',
    numbered or not), under the heading of its section, in the table's order (the team's pages are written this way: 示意性会计调整 / 1. 计提应收账款坏账减值：... / 其他考虑事项 / 5. ...).
    Paragraphs, each {"type": "heading" | "note" | "item" | "child", "no", "lead", "text", "why"}. `text` is the item's figures as its own cells give them, kept as data (the comparison with
    a writer's sentence reads it, and so do the probes); what the page DRAWS under an item is `why` (_plan), and no longer the figures, which the table beside the box shows
    (2026-12-17). `why` is the databook's own remark, or the fixed tax sentence, with the reason the writer found (`causes`, {item name: a reason}, agent.nav_qoe_research) after it; an item
    with none is marked and listed as missing in the delivery. An item with a figure under it that is one of the lines it adds (the formulas of the sheet say which, rows_adding_up_to)
    follows it as a child, but only when that line has a reason of its own. Why an item is there, which only management can say, is not in the databook and is not written.
    `traces` ({item name: a sentence}, agent/nav_qoe.file_traces, 2026-12-17) is where the item's amount was also found in the databook, a source and not a reason: it is drawn under the item as
    `source`, and an item with no reason of its own still carries the marker after it."""
    chinese = _chinese(language)
    causes = causes or {}
    body = [r for r in display_rows(bridge) if not r.hidden]        # V2, 2026-12-22: a row the sheet hides is drawn for the sum only. It is no item: its name asked for a reason nobody can give
    if body and body[0].kind == "header" and not any(v is not None for v in body[0].values.values()) and not body[0].texts and body[0].label:
        body = body[1:]
    out: List[Dict[str, str]] = _adjustments_block(bridge, language, yi_from, see_bs, own_opening) if getattr(bridge, "kind", "") == "NAV" else []
    heading_of_considerations = bridge.consideration_heading()      # asked of the table: this module does not import the reader (test_bridges.TheFlag)
    by_row = {r.row: r for r in body}
    section, opened, used, unit_said = None, False, set(), bool(out) and out[0]["lead"] != out[0].get("label", out[0]["lead"])
    lead_said = False
    adds = {leaf for r in body if r.kind == "subtotal" and r.note for leaf in (bridge.rows_adding_up_to(r.row) or [])}      # lines an item adds up from: its children, not items
    for row in body:
        if row.row in used:
            continue
        if row.kind == "header" and not any(v is not None for v in row.values.values()) and not (row.texts or {}):
            section, opened = row, False
            said = (getattr(row, "remark", "") or "").strip()
            if said:
                # a label-only row that has a remark of the databook's beside it (the reader only keeps one below the first figures): the label as a heading and the
                # remark under it, as written. A real databook has this under its items (其他潜在截止性调整, 2026-12-16), and the page showed neither.
                unit = "" if chinese or unit_said or not getattr(bridge, "unit", "") else f" ({bridge.unit})"
                unit_said = unit_said or bool(unit)
                out.append({"type": "heading", "no": "", "lead": section.label + unit, "text": ""})
                out.append({"type": "note", "no": "", "lead": "", "text": said, "italic": False, "remark": True})
                opened = True
            continue
        if section is None or row.kind in ("blank", "check", "header"):
            continue
        under_considerations = section.row == heading_of_considerations
        # a ratio row has no amount to list
        said = "" if any("%" in str(f) for f in (row.formats or {}).values()) else (getattr(row, "remark", "") or "").strip()
        # A row the databook wrote a remark beside is listed whatever else it is: no note number, no figure in any period (a label-only row was first read as the only such
        # case, 2026-12-16 morning; the same evening's run still did not show it, which can be a row of zeros). A line the item above adds up from stays its child.
        if not row.note and not under_considerations and (not said or row.row in adds):       # the old brief asked for every item of that list that has an amount, with or without a number
            continue
        text = _item_text(row, bridge, language, yi_from)
        if not text and said:
            text = _NO_AMOUNT["zh" if chinese else "en"]
        if not text:
            continue
        if not opened:
            # English quotes the table's own figures, so the unit is said once, at the first heading; Chinese amounts carry their 万元
            unit = "" if chinese or unit_said or not getattr(bridge, "unit", "") else f" ({bridge.unit})"
            unit_said = unit_said or bool(unit)
            if out and not lead_said and out[0]["type"] == "heading" and out[0].get("label") == section.label:
                lead_said = True                         # the NAV block already opened this heading with its paragraph: the items follow it, the heading is not said twice
            else:
                out.append({"type": "heading", "no": "", "lead": section.label + unit, "text": ""})
            opened = True
        # the databook's own remark beside the row, as written, is the cause the page may give (it is the databook's words, not the page's); without one, the tax item has the fixed sentence
        used.add(row.row)                       # V2, 2026-12-23: a subtotal with a remark of its own listed the lines it adds once more under it, each of them an item above
        out.append({"type": "item", "no": row.note, "lead": row.label, "text": text,
                    "why": _with_cause((getattr(row, "remark", "") or "").strip() or _tax_note(row, bridge, language), causes.get(row.label, ""), chinese),
                    "remark": bool((getattr(row, "remark", "") or "").strip()), "status": (status or {}).get(row.label, ""), "source": (traces or {}).get(row.label, "")})
        if row.kind == "subtotal":
            for leaf in bridge.rows_adding_up_to(row.row) or []:
                child = by_row.get(leaf)
                if child is None or child.note or child.row in used:
                    continue
                child_said = (getattr(child, "remark", "") or "").strip()
                child_text = _item_text(child, bridge, language, yi_from) or (_NO_AMOUNT["zh" if chinese else "en"] if child_said else "")
                if child_text:
                    used.add(child.row)
                    why = _with_cause(child_said, causes.get(child.label, ""), chinese)
                    if not why:
                        continue                # a line the item adds up from, with no reason of its own: its figure is in the table, and copying it here says nothing more
                    out.append({"type": "child", "no": "", "lead": child.label, "text": child_text, "why": why, "remark": bool(child_said)})
    return out


def unshown_remarks(bridge: Any, schedule: Sequence[Dict[str, Any]]) -> List[Tuple[int, str, str]]:
    """[(row, label, why)] for every remark the databook has beside a row that the page does not show: the paragraphs of `schedule` are asked, so whatever the reader or the
    schedule drops is said and not guessed. The reasons are the ones a row can fail on: the sheet hides it, it is not in the table at all (a blank or a CHECK row)."""
    shown = " ".join(str(part.get(key) or "") for part in schedule for key in ("text", "why"))
    drawn = {r.row for r in display_rows(bridge)}
    out: List[Tuple[int, str, str]] = []
    for row in bridge.rows:
        said = (getattr(row, "remark", "") or "").strip()
        if not said or said in shown:
            continue
        if getattr(row, "hidden", False):
            why = "the sheet hides the row"
        elif row.row not in drawn:
            why = f"the row is a {row.kind} row, which the page does not draw"
        else:
            why = "the row is in the table but no paragraph of the page carries its remark"
        out.append((row.row, row.label, why))
    return out

#: PowerPoint's own line breaks are not known here (CLAUDE.md: only real PowerPoint knows where lines break), so the room the box has is cut by this much before the
#: page is judged full. One real sample decides it (a photo of the pages in PowerPoint on the company's template, 2026-12-15, Chinese): the schedule of the QoE with the
#: placeholder line came out 267 pt against 270 pt measured here, a 1% error. At 1.15 (the factor a first sample of the text-height constants passed at, before a second
#: hit 101%) the seventh item went alone on a second page with 0.7 in of the box unused. 1.05 keeps a margin; below the box there is 0.36 in before the footer. A second,
#: differently shaped text (English, long sentences) is still to be measured, and what is left out or carried over is said in the delivery.
_COMMENTARY_SAFETY = 1.05
_ITEM_INDENT_IN, _CHILD_INDENT_IN, _CHILD_HANG_IN, _LINE_INDENT_IN = 0.2, 0.4, 0.15, 0.15
#: pages one kind of page may take for its commentary (the team's QoE is two); beyond them what does not fit is left out and said
MAX_COMMENTARY_PAGES = 3
#: sentences of the model that make the band under the title (QoE: the normalised EBITDA of every period, its margin, the names of the adjustments)
BAND_SENTENCES = 3


def _separator(chinese: bool) -> str:
    return "：" if chinese else ": "


def _number_prefix(no: str) -> str:
    no = str(no).strip()
    if not no:
        return ""
    return f"{no} " if no[-1:] in ".)）" else f"{no}. "


def _plan(model_lines: Sequence[str], schedule: Sequence[Dict[str, str]], chinese: bool) -> List[Dict[str, Any]]:
    """The paragraphs of the commentary box, in order: the model's verified sentences as they are, then the schedule (see item_schedule). Each paragraph is
    {"kind", "runs": [(text, bold, italic)], "marL", "hang" (inches)}; `name` is what the delivery calls it when it is left out."""
    sep = _separator(chinese)
    # The company's template gives the commentary box a square bullet on every paragraph (the local template has none, so a render here does not show it; photos of the
    # pages, 2026-12-15): the model's sentences keep it, with the hanging indent the generator's own bullets have, and the schedule's lines, which carry their own number,
    # have none ("nobullet").
    plan: List[Dict[str, Any]] = [{"kind": "line", "runs": [(t, False, False)], "marL": _LINE_INDENT_IN, "hang": _LINE_INDENT_IN, "name": t[:24]} for t in model_lines]
    for part in schedule:
        kind = part["type"]
        if kind == "heading":
            plan.append({"kind": kind, "runs": [(part["lead"], True, False)], "marL": 0.0, "hang": 0.0, "name": part["lead"], "nobullet": True})
        elif kind == "note":
            plan.append({"kind": kind, "runs": [(part["text"], False, part.get("italic", True))], "marL": 0.0, "hang": 0.0, "name": part["text"][:24], "nobullet": True})
        elif kind == "item":
            # 2026-12-17: the figures of the table are not copied here (the table beside the box shows them); the line says why the item is there, as the databook's remark or a reason
            # the writer found and the verifier passed has it, and says what is missing when neither has
            runs = [(_number_prefix(part["no"]) + part["lead"], True, False)]
            source = str(part.get("source") or "").strip().rstrip("。.；; ")
            if part.get("why"):
                runs.append((sep + _with_cause(part["why"], source, chinese), False, False))
            elif source:
                # where the amount was also found, said with what is still missing: the pages used to be eleven markers and nothing else (the reviewer's reading of the company's deck, 2026-12-17)
                runs.append((sep + source + ("。" if chinese else ". "), False, False))
                runs.append((pending_text(chinese, part.get("status", "")), False, True))
            else:
                runs.append((sep + pending_text(chinese, part.get("status", "")), False, True))
            plan.append({"kind": kind, "runs": runs, "marL": _ITEM_INDENT_IN, "hang": _ITEM_INDENT_IN, "name": part["lead"], "nobullet": True,
                         "pending": not part.get("why")})
        else:
            # a line an item adds up from that has a reason of its own: a round bullet, its name underlined, then the reason (the team's page, a photo of it, 2026-12-17)
            plan.append({"kind": "child", "runs": [("• ", False, False), (part["lead"], False, False, True), (sep + part["why"], False, False)],
                         "marL": _CHILD_INDENT_IN, "hang": _CHILD_HANG_IN, "name": part["lead"], "nobullet": True})
    return plan


def _paragraph_heights_pt(plan: Sequence[Dict[str, Any]], shape: Any, chinese: bool) -> List[float]:
    """What each paragraph of `plan` comes to in the box, measured as the other pages are (text_metrics.get_measurer: the client font's metrics.json when the deck has
    one, line pitch 1.2 x the size), with the gap _size_commentary gives each paragraph and the 4 pt before a heading. A measurer that cannot be built falls back to a
    width in characters, a full em for Chinese and 0.55 em for Latin."""
    from .helpers import _measurer_family, _resolve_font_metrics_path
    from .text import get_font_size_for_text, get_space_after_for_text, get_line_spacing_for_text
    from fdd_utils.text_metrics import get_measurer, text_box_from_shape
    size = get_font_size_for_text("", force_chinese_mode=chinese).pt
    gap = get_space_after_for_text("x", force_chinese_mode=chinese).pt
    spacing = get_line_spacing_for_text("x", chinese)
    box_width = text_box_from_shape(shape).width_pt
    try:
        measurer = get_measurer(_measurer_family(chinese, {}), size, is_cjk=chinese, line_spacing=spacing, metrics_path=_resolve_font_metrics_path(chinese, {}))
        pitch = measurer.line_height_pt()

        def lines_of(text: str, first: float, rest: float) -> int:
            return max(1, len(measurer.wrap(text, rest, first_line_width_pt=first)))
    except Exception:
        pitch, em = 1.2 * size * spacing, (1.0 if chinese else 0.55) * size

        def lines_of(text: str, first: float, rest: float) -> int:
            return max(1, -(-int(len(text) * em) // int(max(rest, em))))
    heights: List[float] = []
    for paragraph in plan:
        text = "".join(run[0] for run in paragraph["runs"])
        left, hang = paragraph["marL"] * 72, paragraph["hang"] * 72
        heights.append(lines_of(text, box_width - (left - hang), box_width - left) * pitch + gap + (4.0 if paragraph["kind"] == "heading" else 0.0))
    return heights


def _room_pt(shape: Any) -> float:
    from fdd_utils.text_metrics import text_box_from_shape
    return text_box_from_shape(shape).height_pt / _COMMENTARY_SAFETY


def _can_break_before(plan: Sequence[Dict[str, Any]], index: int) -> bool:
    """A page may start at a sentence of the model, at a heading or at an item; never at a child (it stays under its item), at the line that says the considerations are not
    in the total, or at an item right under its heading (the heading would be the last line of the page before)."""
    if plan[index]["kind"] not in ("line", "heading", "item"):
        return False
    return index == 0 or plan[index - 1]["kind"] not in ("heading", "note")


def _split_pages(plan: List[Dict[str, Any]], heights: Sequence[float], room: float) -> List[List[Dict[str, Any]]]:
    """Cut `plan` into pages of at most `room` points, filling each page and breaking at the last place a page may start (_can_break_before); a paragraph taller than a page is
    alone on its page, and a heading is never the last of one. Every paragraph is on exactly one page."""
    pages: List[List[Dict[str, Any]]] = []
    start, used, last_break = 0, 0.0, None
    for index, height in enumerate(heights):
        if index > start and _can_break_before(plan, index):
            last_break = index
        if used + height > room and index > start:
            # no place to cut and the paragraph cannot start a page (it is a child, or it is under a heading): the page runs on to the next place there is one
            cut = last_break if last_break is not None and last_break > start else (index if _can_break_before(plan, index) else None)
            if cut is not None:
                pages.append(plan[start:cut])
                start = cut
                used = sum(heights[start:index])
                last_break = None
        used += height
    pages.append(plan[start:])
    return pages


def _paginate(plan: List[Dict[str, Any]], shape: Any, chinese: bool) -> tuple:
    """(pages, names of what was left out): `plan` cut into the pages the box holds, at most MAX_COMMENTARY_PAGES of them. The team's own QoE is two pages when its commentary
    is long (the second is headed 盈利质量分析（续）, a photo of the team's deck, 2026-12-15), so the text continues and is not cut. Beyond the last page the model's last sentences
    go first (the schedule is the page's structure, and its figures are the databook's own), then the children of the items, then the items from the end."""
    left_out: List[str] = []
    room = _room_pt(shape)
    pages = _split_pages(plan, _paragraph_heights_pt(plan, shape, chinese), room)
    for kind in ("line", "child", "item"):
        while len(pages) > MAX_COMMENTARY_PAGES:
            index = next((i for i in range(len(plan) - 1, -1, -1) if plan[i]["kind"] == kind), None)
            if index is None:
                break
            left_out.append(plan[index]["name"])
            plan = plan[:index] + plan[index + 1:]
            plan = [q for i, q in enumerate(plan) if not (q["kind"] in ("heading", "note") and not any(r["kind"] in ("item", "child", "line") for r in plan[i + 1:i + 3]))]
            pages = _split_pages(plan, _paragraph_heights_pt(plan, shape, chinese), room)
    return pages, left_out


#: the space between the blue bar that heads the commentary and its first line (the team's page has about a line of it; ours started at the bar's edge, a photo, 2026-12-17). The box is
#: moved down and made shorter by it, so the room the pages are cut by (_room_pt) is the box that is left, and not the template's
BODY_GAP = 91_440


def _leave_gap(box: Any) -> None:
    box.top, box.height = int(box.top) + BODY_GAP, max(int(box.height) - BODY_GAP, 0)


#: the words the team's pages link, and the page of the deck each goes to ("详见资产负债表概览", "详见税务主要发现"): the link is made only when the deck has that page (append_bridge_slides
#: looks for it), so a deck without it has the words and no link, and the NAV paragraph that would send a reader to a page that is not there does not say it
_LINK_WORDS = {"bs": ("详见资产负债表概览", "see the balance sheet overview"), "tax": ("详见税务主要发现", "see the key tax findings")}
_LINK_TITLES = {"bs": re.compile(r"资产负债表概览|balance\s+sheet\s+overview", re.I), "tax": re.compile(r"税务主要发现|key\s+tax\s+findings", re.I)}


def _pieces(runs: Sequence[tuple], links: Dict[str, Any]) -> List[Dict[str, Any]]:
    """The runs of a paragraph as pieces: (text, bold, italic[, underline]) each, cut where one of the words of a link whose page the deck has stands, which is a piece of its own."""
    found = {key: target for key, target in links.items() if target is not None}
    words = {word: key for key, pair in _LINK_WORDS.items() if key in found for word in pair}
    out: List[Dict[str, Any]] = []
    for run in runs:
        text, bold, italic = run[0], run[1], run[2]
        underline = run[3] if len(run) > 3 else False
        cut = [text]
        if words:
            cut = [part for part in re.split("(" + "|".join(re.escape(w) for w in words) + ")", text) if part]
        for part in cut:
            key = words.get(part)
            out.append({"text": part, "bold": bold, "italic": italic, "underline": underline or key is not None, "target": found.get(key) if key else None})
    return out or [{"text": "", "bold": False, "italic": False, "underline": False, "target": None}]


def _style_run(run: Any, piece: Dict[str, Any], shape: Any) -> None:
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    run.text = piece["text"]
    run.font.bold, run.font.italic = piece["bold"] or None, piece["italic"] or None
    if piece["underline"]:
        run.font.underline = True
    if piece["target"] is not None:
        link = run._r.get_or_add_rPr().get_or_add_hlinkClick()
        link.rId = shape.part.relate_to(piece["target"].part, RT.SLIDE)
        link.set("action", "ppaction://hlinksldjump")


def find_page(deck: Any, key: str) -> Any:
    """The slide of `deck` a link goes to: the first whose title or commentary header says the words of `key` (_LINK_TITLES), None when the deck has none."""
    pattern = _LINK_TITLES[key]
    for slide in deck.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and len(shape.text_frame.text) <= 60 and pattern.search(shape.text_frame.text):
                return slide
    return None


def _write_commentary(shape: Any, plan: Sequence[Dict[str, Any]], chinese: bool, links: Optional[Dict[str, Any]] = None) -> None:
    """Write the paragraphs of one page of `plan` into the box: bold lead-ins, a hanging indent for the items, the size and colour every other page's commentary has, and the links to
    the pages of the deck that `links` ({"bs": slide, "tax": slide}) names."""
    from pptx.util import Inches, Pt
    from .helpers import _set_paragraph_left_indent
    _set_runs(shape, ["".join(run[0] for run in paragraph["runs"]) for paragraph in plan] or [""])
    if not plan:
        return
    for paragraph, spec in zip(shape.text_frame.paragraphs, plan):
        first, *more = _pieces(spec["runs"], links or {})
        _style_run(paragraph.runs[0], first, shape)
        for piece in more:
            run = paragraph.add_run()
            _style_run(run, piece, shape)
        _set_paragraph_left_indent(paragraph, int(Inches(spec["marL"])), int(Inches(-spec["hang"])))
    _size_commentary(shape, chinese)
    from pptx.oxml import parse_xml
    for paragraph, spec in zip(shape.text_frame.paragraphs, plan):
        if spec["kind"] == "heading":
            paragraph.space_before = Pt(4)
        if spec.get("nobullet"):
            # The company's commentary box has `<a:buFont Wingdings/><a:buChar §/>` in its own pPr and every paragraph here is a copy of it. buNone put beside the buChar is two of the
            # schema's one bullet choice (buNone | buAutoNum | buChar | buBlip): PowerPoint asked to repair the deck and the squares stayed (photos of the pages, 2026-12-15, after
            # 5cbb9ad, which had added buNone to a fixture that had no bullet in it). The template's own choice is taken out first, so the one that is left is ours and in its place.
            pPr = paragraph._p.get_or_add_pPr()
            for old in [c for c in pPr if c.tag in _BULLET_CHOICE]:
                pPr.remove(old)
            pPr.insert_element_before(parse_xml('<a:buNone xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'), "a:tabLst", "a:defRPr", "a:extLst")


def _break_lines_as_chinese(paragraph: Any) -> None:
    """What keeps "。" and "，" from starting a line in PowerPoint: the paragraph asks for the East Asian rules and every run says its language and its Chinese font. The other pages have
    had it since 2026-08 (helpers._apply_east_asian_line_breaking, generation._declare_run_language, which tell what was tried first); these pages were written without it, and ten
    lines of the first real deck with long remarks began with a full stop or a comma (photos in PowerPoint, 2026-12-23)."""
    from pptx.oxml.ns import qn
    from .helpers import _apply_east_asian_line_breaking
    _apply_east_asian_line_breaking(paragraph)
    for run in paragraph.runs:
        properties = run._r.get_or_add_rPr()
        properties.set("lang", "zh-CN" if re.search(r"[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]", run.text or "") else "en-US")
        properties.set("altLang", "zh-CN")
        for old in properties.findall(qn("a:ea")):
            properties.remove(old)
        latin = properties.find(qn("a:latin"))
        if latin is not None:
            latin.addnext(properties.makeelement(qn("a:ea"), {"typeface": "Microsoft YaHei"}))


def _size_commentary(shape: Any, chinese: bool) -> None:
    """Every commentary run of the deck is one size and one font (text.get_font_size_for_text: 9 pt Arial) with the paragraph's own spacing. The template's commentary box
    has no run at all, only an end mark at 2.17 pt, so the text _set_runs puts in it has no size of its own and comes out at the default 18 pt, twice the other pages'
    (a render of a deck with the pages, 2026-12-15; the fixture of the tests had a 10 pt run in it and hid it)."""
    from .text import get_font_name_for_text, get_font_size_for_text, get_line_spacing_for_text, get_space_after_for_text
    for paragraph in shape.text_frame.paragraphs:
        text = paragraph.text
        paragraph.line_spacing = get_line_spacing_for_text(text, chinese)
        paragraph.space_after = get_space_after_for_text(text, chinese)
        for run in paragraph.runs:
            run.font.size = get_font_size_for_text(text, force_chinese_mode=chinese)
            run.font.name = get_font_name_for_text(text)
            # Black and not bold, as the other pages' commentary runs are (gen_tables sets both on every run it writes). The template's commentary box has no run, so
            # a run put into it inherits the theme's default text colour, and on the company's template that is white: the sentences were there and could not be read
            # (photos of a deck with the pages, 2026-12-15). The local template's default is black, so a render here does not show it; the test reads the colour off the run.
            run.font.color.rgb = _rgb((0, 0, 0))
            if run.font.bold is None:          # a lead-in the page wrote bold (the schedule's headings and item names) keeps it
                run.font.bold = False
        if chinese:
            _break_lines_as_chinese(paragraph)


def _numbered(name: str, page: int, pages: int, chinese: bool) -> str:
    """`盈利质量分析（1/2）` / `Quality of Earnings (1/2)`, as the team's deck titles the pages of one subject; a subject on one page has the name alone."""
    if pages <= 1:
        return name
    return f"{name}（{page}/{pages}）" if chinese else f"{name} ({page}/{pages})"


def _title(name: str) -> str:
    """The title of a page is what the team's own pages say: `盈利质量分析`, `净资产` (a deck of the team's, 2026-12-15), with no "财务概览 -" and no entity. It used to be
    `财务概览 - 净资产（甲项目）` as the balance sheet page is, and the entity was a databook's file name when no project name was set: at 32 pt it wrapped to a second line
    and drew over the summary band under it (photos of a deck with the pages, 2026-12-15). With the name alone it cannot wrap."""
    return name


def _size_summary(shape: Any, text: str, chinese: bool) -> None:
    """The template's band carries a 2pt placeholder size (the generator sets the size of every summary it writes, text.get_font_size_for_text), so a cloned
    band says nothing until its runs are sized the same way."""
    from .text import get_font_name_for_text, get_font_size_for_text
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = get_font_size_for_text(text, force_chinese_mode=chinese)
            run.font.name = get_font_name_for_text(text)
        if chinese:
            _break_lines_as_chinese(paragraph)


def _style_cell(cell: Any, text: str, *, bold: bool = False, italic: bool = False, color=(0, 0, 0), fill=None, align: str = "left", size_pt: float = 8.0,
                indent: int = 0) -> None:
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt
    cell.margin_left = Inches(0.04 + 0.12 * indent)
    cell.margin_right = Inches(0.04)
    cell.margin_top = cell.margin_bottom = Inches(0.01)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame = cell.text_frame
    frame.word_wrap = True
    paragraph = frame.paragraphs[0]
    paragraph.alignment = {"right": PP_ALIGN.RIGHT, "center": PP_ALIGN.CENTER}.get(align, PP_ALIGN.LEFT)
    run = paragraph.add_run()
    # " ", never "": PowerPoint does not measure a run with an empty <a:t/> for line height and falls back to the theme default, which grows the row (the generator's
    # _set_cell has the same rule, and the 2026-08-11 blank-space page was this). A third of this table's cells are empty (the note column, the figures of a heading row), and the
    # 23-row QoE table came out 5.3 in tall in a deck with the pages, 0.4 in more than the 4.88 in it was given, over the footer (2026-12-15). The indent is the cell's margin and
    # not spaces in the text, so a label that wraps keeps its indent.
    run.text = text or " "
    run.font.name, run.font.size, run.font.bold, run.font.italic = _FONT, Pt(size_pt), bold, italic
    run.font.color.rgb = _rgb(color)
    cell.fill.solid()
    cell.fill.fore_color.rgb = _rgb(fill or (255, 255, 255))


def _has_styles(rows: Sequence[Any]) -> bool:
    return any(r.style.get(k) for r in rows for k in ("bold", "italic", "filled", "indent"))


def _look(row: Any, has_styles: bool, in_section: bool) -> Dict[str, Any]:
    """How a row is drawn: bold, italic, grey, indented, blue. The databook's own bold, italic, indent and fill when it has any (the team's page is that table, pasted);
    otherwise from what the row is: a heading is bold, a total of lines is bold on grey, a per cent row is italic and blue, a line under a heading is indented. A heading has no
    fill on either page; only a total does."""
    style = getattr(row, "style", None) or {}
    percent = any("%" in str(v) for v in (row.formats or {}).values())
    if has_styles:
        look = {"bold": bool(style.get("bold")) or row.kind == "header", "italic": bool(style.get("italic")) or percent, "grey": bool(style.get("filled")),
                "indent": int(style.get("indent", 0))}
    else:
        look = {"bold": row.kind in ("header", "subtotal") and not percent, "italic": percent, "grey": row.kind == "subtotal" and not percent,
                "indent": 1 if in_section and row.kind == "line" else 0}
    look["blue"] = percent or bool(style.get("blue"))
    return look


def _table(slide: Any, bridge: Any, frame: Any, title: str, language: str) -> Dict[str, Any]:
    """A native table where the template's placeholder is, as the team's pages draw it: a navy band with the table's own title (the databook's first row when it is a heading,
    else `title`), a blue header row (the unit, the note column's own name, the periods), then every displayed row in the databook's own bold, italic, indent and fill, note numbers
    on blue squares."""
    from pptx.util import Inches
    shown = display_rows(bridge)
    body = list(shown)
    band = title
    if body and body[0].kind == "header" and not any(v is not None for v in body[0].values.values()) and not body[0].texts and body[0].label:
        band, body = body[0].label, body[1:]
    note = bool(bridge.note_col) and any(r.note for r in body)
    cols = bridge.value_cols
    n_cols = 1 + (1 if note else 0) + len(cols)
    left, top, width, height = int(frame.left), int(frame.top), int(frame.width), int(frame.height)
    n_rows = 2 + len(body)
    size = 8.0 if n_rows <= 24 else 7.0
    narrow = len(cols) == 1
    note_w = Inches(0.38) if note else 0
    has_styles = _has_styles(body)
    room = height - SOURCE_ROOM

    def widths(pt: float) -> Tuple[int, int]:
        # The figure columns are as wide as the widest thing in them needs (the period headers, bold, and every figure as it is drawn), no wider, and the label column has the rest:
        # a fixed 0.78 in for each of three periods left 1.99 in for the labels of the QoE, and the two longest ("物业管理费及物管咨询费截止性调整", "还原无法收回的租户某某租金及物管费")
        # wrapped to two lines where the team's page, whose label column is wider, has them on one (a photo of each, 2026-12-17). One period is a date ("2025年7月31日"), which
        # wrapped at 0.78 in, and its column comes out wider by the same rule.
        need = max([_text_in(bridge.periods.get(col, ""), pt, bold=True) for col in cols] + [_text_in(format_value(r, col), pt, bold=True) for r in body for col in cols] + [0.0])
        value = max(Inches(0.5), Inches(need + 0.08 + 0.04))
        # The 0.04 in on top of the estimate (itself 6% over for bold) is the slack a figure column can give up: when the longest label would still wrap, the figure columns give
        # it up first, down to the estimate and the cell's margins, and no further (a period header that wrapped would make its row two lines high and push the table into the source line).
        least = max(Inches(0.5), Inches(need + 0.08))
        label_need = Inches(max([_text_in(r.label, pt, bold=_look(r, has_styles, True)["bold"]) + 0.12 * _look(r, has_styles, True)["indent"] for r in body] + [0.0]) + 0.08)
        n_value = max(len(cols), 1)
        if int(width) - note_w - value * n_value < label_need:
            value = max(least, min(value, int((int(width) - note_w - label_need) / n_value)))
        value = min(value, int((int(width) - note_w - Inches(1.2)) / n_value))
        return max(int(width) - note_w - value * len(cols), Inches(1.2)), int(value)

    def planned(pt: float) -> List[int]:
        # A label that wraps makes its row two lines high, and PowerPoint grows the row whatever height it was given, so the height the page plans the lines under the table by is
        # the sum of what each row needs (an estimate of the lines, not PowerPoint's own count). The narrow column of the NAV had this from the photo of 2026-12-16; the QoE's wide
        # table did not, and the photo of its page the same evening had the source line over the last row, whose labels had wrapped. The rows that do not wrap give up the height
        # the wrapped ones need (down to one line of text and the cell's margins), so a table keeps the room for its source line; a table that cannot even then is set one size
        # smaller, down to 6.5 pt, before the line is left without room.
        line = Inches(pt * 1.2 / 72)
        label_w = widths(pt)[0]
        usable = (label_w - Inches(0.08)) / 914400
        wrapped: Dict[int, int] = {}
        for r, row in enumerate(body, start=2):
            lines = _lines_of(row.label, usable - 0.12 * _look(row, has_styles, True)["indent"], pt, _chinese(language))
            if lines > 1:
                wrapped[r] = Inches(0.02) + int(line * lines)
        base = min(Inches(0.17) if narrow else Inches(0.24), int((room - sum(wrapped.values())) / max(n_rows - len(wrapped), 1)))
        base = max(int(base), Inches(0.02) + int(line))
        out = [base] * n_rows
        for r, h in wrapped.items():
            out[r] = max(base, int(h))
        return out
    heights = planned(size)
    for step in (7.5, 7.0, 6.5):
        if sum(heights) <= room or step >= size:
            continue
        size, heights = step, planned(step)
    label_w, value_w = widths(size)
    shape = slide.shapes.add_table(n_rows, n_cols, left, top, width, int(sum(heights)))
    shape.name = "BridgeTable"
    table = shape.table
    table.first_row, table.horz_banding = True, False
    widths = [label_w] + ([note_w] if note else []) + [value_w] * len(cols)
    for i, w in enumerate(widths):
        table.columns[i].width = int(w)
    for r in range(n_rows):
        table.rows[r].height = int(heights[r])
    first = 2 if note else 1
    # row 0: the navy band, merged across every column (the generator's tables do the same)
    table.cell(0, 0).merge(table.cell(0, n_cols - 1))
    _style_cell(table.cell(0, 0), band, bold=True, color=(255, 255, 255), fill=DARK_BLUE, size_pt=size)
    # row 1: the header, one blue
    _style_cell(table.cell(1, 0), bridge.unit, bold=True, color=(255, 255, 255), fill=HEADER_BLUE, size_pt=size)
    if note:
        _style_cell(table.cell(1, 1), getattr(bridge, "note_header", "") or ("附注" if _chinese(language) else "Note"), bold=True, color=(255, 255, 255), fill=HEADER_BLUE,
                    align="center", size_pt=size)
    for j, col in enumerate(cols):
        _style_cell(table.cell(1, first + j), bridge.periods.get(col, ""), bold=True, color=(255, 255, 255), fill=HEADER_BLUE, align="right", size_pt=size)
    in_section = False
    for i, row in enumerate(body, start=2):
        in_section = True if row.kind == "header" else in_section
        look = _look(row, has_styles, in_section)
        fill = GREY_TOTAL if look["grey"] else None
        color = PERCENT_BLUE if look["blue"] else (0, 0, 0)
        _style_cell(table.cell(i, 0), row.label, bold=look["bold"], italic=look["italic"], color=color, fill=fill, size_pt=size, indent=look["indent"])
        if note:
            if row.note:
                _style_cell(table.cell(i, 1), row.note, bold=True, color=(255, 255, 255), fill=NOTE_BLUE, align="center", size_pt=size)
            else:
                _style_cell(table.cell(i, 1), "", fill=fill, size_pt=size)
        for j, col in enumerate(cols):
            _style_cell(table.cell(i, first + j), format_value(row, col), bold=look["bold"], italic=look["italic"], color=color, fill=fill, align="right", size_pt=size)
    return {"rows": len(shown), "columns": n_cols, "note_column": note, "height": int(sum(heights)), "narrow": narrow}


def _text_in(text: str, size_pt: float, bold: bool = False) -> float:
    """The width in inches of `text` at `size_pt` in Arial / a CJK font, estimated by character class (a CJK character is one em, a digit 0.56, punctuation 0.3, any other
    Latin letter 0.6; bold 6% wider). A little above what PowerPoint measures, which is the safe side for a column that must not wrap; only the page's own planning reads it."""
    em = size_pt / 72
    total = 0.0
    for ch in str(text or ""):
        if ord(ch) > 0x2E80:
            total += em
        elif ch.isdigit():
            total += 0.56 * em
        elif ch in " ,.:;'()[]-%":
            total += 0.3 * em
        else:
            total += 0.6 * em
    return total * (1.06 if bold else 1.0)


def _lines_of(text: str, usable_in: float, size_pt: float, chinese: bool) -> int:
    """How many lines `text` takes in a box `usable_in` inches wide at `size_pt`: a CJK character is one em, a Latin one about half. An estimate, which only the page's own planning
    reads (PowerPoint wraps where it wraps)."""
    em = size_pt / 72
    width = sum(em if ord(ch) > 0x2E80 else 0.52 * em for ch in str(text or ""))
    return max(1, int(-(-width // max(usable_in, em))))


def _text_below(slide: Any, left: int, top: int, width: int, paragraphs: Sequence[Tuple[str, bool]], size_pt: float, chinese: bool, *, border: bool = False,
                limit: int = AREA_BOTTOM, name: str = "BridgeSource") -> Optional[Any]:
    """A box of text under the table: (text, bold) paragraphs at `size_pt`, `width` wide, its height the estimate of its lines (and no more than `limit` - `top`). No autofit: python-pptx's
    text box ships spAutoFit, and PowerPoint then overrides the height that was computed and blocks a manual resize (the 'phantom blank line', commentary box of 2026-08)."""
    from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
    from pptx.util import Emu, Inches, Pt
    margin = Inches(0.06) if border else Inches(0.02)
    usable = (width - 2 * margin) / 914400
    lines = sum(_lines_of(text, usable, size_pt, chinese) for text, _bold in paragraphs)
    height = min(int(Inches(size_pt * 1.2 / 72) * lines + 2 * Inches(0.03) + (Pt(2) * (len(paragraphs) - 1) if len(paragraphs) > 1 else 0)), max(limit - top, 0))
    if height <= 0:
        return None
    box = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(height))
    box.name = name
    frame = box.text_frame
    frame.word_wrap, frame.auto_size, frame.vertical_anchor = True, MSO_AUTO_SIZE.NONE, MSO_ANCHOR.TOP
    frame.margin_left = frame.margin_right = margin
    frame.margin_top = frame.margin_bottom = Inches(0.03)
    for i, (text, bold) in enumerate(paragraphs):
        paragraph = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        paragraph.space_after = Pt(2) if i < len(paragraphs) - 1 else Pt(0)
        run = paragraph.add_run()
        run.text = text
        run.font.name, run.font.size, run.font.bold = _FONT, Pt(size_pt), bold
        run.font.color.rgb = _rgb(DARK_BLUE if bold else (0, 0, 0))
    if border:
        box.line.color.rgb = _rgb(DARK_BLUE)
        box.line.width = Pt(0.75)
    return box


def _under_the_table(slide: Any, kind: str, frame: Any, table_height: int, chinese: bool, source_labels: Optional[Dict[str, str]], notice: Optional[Sequence[str]]) -> Dict[str, Any]:
    """The source line under the table and, on the NAV page when the person's config has text for it, the boxed notice under that (the team's pages, a photo of its NAV page,
    2026-12-16). `source_labels` is `pptx.source_labels` of the config ({"zh": ..., "en": ...}, as the statement tables read it, the default line when it has none); `notice` is the
    paragraphs of the person's own config (they name the project and the periods audited, which no databook says, so there is no default). Returns where each ended and whether
    the notice fitted above the footer."""
    out: Dict[str, Any] = {"source_bottom": None, "notice": False, "notice_fits": None}
    language = "zh" if chinese else "en"
    text = str((source_labels or {}).get(language) or "").strip() or _SOURCE[language]
    top = int(frame.top) + int(table_height) + 40_000
    if text:
        box = _text_below(slide, int(frame.left), top, int(frame.width), [(text, False)], 7.0, chinese)
        if box is not None:
            top = int(box.top) + int(box.height) + 60_000
            out["source_bottom"] = top
    paragraphs = [str(p).strip() for p in (notice or []) if str(p).strip()]
    if kind == "NAV" and paragraphs:
        head = _NOTICE_HEAD["zh" if chinese else "en"]
        for size in (7.0, 6.5, 6.0):
            wanted = [(head, True)] + [(p, False) for p in paragraphs]
            box = _text_below(slide, int(frame.left), top, int(frame.width), wanted, size, chinese, border=True, limit=10 ** 9, name="BridgeNotice")
            if box is not None and int(box.top) + int(box.height) <= AREA_BOTTOM:
                break
            if box is not None and size > 6.0:
                box._element.getparent().remove(box._element)
        out["notice"] = box is not None
        out["notice_fits"] = box is not None and int(box.top) + int(box.height) <= AREA_BOTTOM
    return out


def _narrow_layout(shapes: Dict[str, Any]) -> None:
    """The table in a narrow column and the commentary (its header bar and its box) in the wide one beside it, up to the right edge they had."""
    table = shapes["Table Placeholder"]
    left = int(table.left) + NARROW_TABLE_WIDTH + NARROW_GAP
    for name in ("Text-commentary", "textMainBullets"):
        shape = shapes[name]
        right = int(shape.left) + int(shape.width)
        shape.left, shape.width = left, right - left
    table.width = NARROW_TABLE_WIDTH


def append_bridge_slides(deck_path: str, template_path: str, bridges: Dict[str, Any], *, language: str = "english", project_name: Optional[str] = None,
                         order: Iterable[str] = SLIDE_ORDER, commentary: Optional[Dict[str, List[str]]] = None, yi_from: float = 0,
                         causes: Optional[Dict[str, Dict[str, str]]] = None, source_labels: Optional[Dict[str, str]] = None, notice: Optional[Sequence[str]] = None,
                         status: Optional[Dict[str, Dict[str, str]]] = None, traces: Optional[Dict[str, Dict[str, str]]] = None,
                         bands: Optional[Dict[str, str]] = None) -> List[Dict[str, Any]]:
    """Add one page per bridge in `order` to the saved deck (and a page of commentary after it when the commentary does not fit one, up to MAX_COMMENTARY_PAGES) and save it.
    Returns one record per kind: kind, slide number (`slides`: all of them), rows drawn, hidden rows that hold figures (not drawn), and whether the commentary is a placeholder. Raises ValueError when the template's first slide lacks one of SOURCE_SHAPES, and
    leaves the deck as it was in that case."""
    from pptx import Presentation
    chinese = _chinese(language)
    template = Presentation(str(template_path))
    sources = {shape.name: shape for shape in template.slides[0].shapes}
    missing = [name for name in SOURCE_SHAPES if name not in sources]
    if missing:
        raise ValueError(f"the template's first slide has no {', '.join(missing)}")
    deck = Presentation(str(deck_path))
    layout = deck.slides[0].slide_layout
    # the pages of the deck the words "详见资产负债表概览" and "详见税务主要发现" can link to, looked for before these pages are added; None when the deck has none
    links = {"bs": find_page(deck, "bs"), "tax": find_page(deck, "tax")}
    added: List[Dict[str, Any]] = []
    for kind in order:
        bridge = bridges.get(kind)
        if bridge is None or not display_rows(bridge):
            continue
        name, overview = _NAMES[kind]["zh" if chinese else "en"]
        slide = deck.slides.add_slide(layout)
        for placeholder in list(slide.shapes):
            placeholder._element.getparent().remove(placeholder._element)
        for source in SOURCE_SHAPES:
            slide.shapes._spTree.append(copy.deepcopy(sources[source]._element))
        shapes = {shape.name: shape for shape in slide.shapes}
        _leave_gap(shapes["textMainBullets"])
        lines = list((commentary or {}).get(kind) or [])
        # The band under the title is the page's headline. The team's pages put a short paragraph there (QoE: the normalised EBITDA and its margin of every period and the
        # names of the adjustments; NAV: the adjustments, the adjusted net assets, the other considerations) and nothing but the items under the table; a strip of the first
        # figures ("EBITDA 11,117; 成本费用截止性调整 442; ...", in the table's thousands) read as nothing and picked lines by position (a deck with the pages, 2026-12-15).
        # The first BAND_SENTENCES verified sentences are the headline (the brief asks for exactly those, in that order) and are not said again in the box; the box keeps the
        # rest, and the figures of the table are the band only when no sentence passed. Before 2026-12-15 evening it was the first sentence alone, and the box held four
        # more that said again what the table's ratios say.
        if bands is not None:
            # V2, 2026-12-21: the writer says which of its paragraphs is the band and which belong in the box (`bands`: {kind: the band's text}); counting the first
            # BAND_SENTENCES lines as the band moved a body paragraph into it whenever the band was shorter, and a fourth band sentence into the box.
            summary, body = str(bands.get(kind) or "") or summary_text(bridge, language) or name, lines
            lines = lines or ([summary] if bands.get(kind) else [])
        elif lines:
            summary, body = ("" if chinese else " ").join(lines[:BAND_SENTENCES]), lines[BAND_SENTENCES:]
        else:
            summary, body = summary_text(bridge, language) or name, []
        if len(bridge.value_cols) == 1:
            _narrow_layout(shapes)
        _set_runs(shapes["coSummaryShape"], [summary])
        _size_summary(shapes["coSummaryShape"], summary, chinese)
        _set_runs(shapes["Text-commentary"], [overview])
        schedule = item_schedule(bridge, language, yi_from, (causes or {}).get(kind), see_bs=links["bs"] is not None, status=(status or {}).get(kind), traces=(traces or {}).get(kind),
                                 own_opening=not (bands is not None and body))
        plan = _plan(body or ([] if lines else [_PENDING["zh" if chinese else "en"]]), schedule, chinese)
        pages, left_out = _paginate(plan, shapes["textMainBullets"], chinese)
        _set_runs(shapes["projTitle"], [_numbered(name, 1, len(pages), chinese)])
        _write_commentary(shapes["textMainBullets"], pages[0], chinese, links)
        placeholder = shapes["Table Placeholder"]
        drawn = _table(slide, bridge, placeholder, name, language)
        under = _under_the_table(slide, kind, placeholder, drawn["height"], chinese, source_labels, notice)
        placeholder._element.getparent().remove(placeholder._element)
        also_drawn = hidden_rows_the_totals_add(bridge)
        hidden = [r for r in bridge.hidden_with_values() if r.row not in also_drawn]
        slides = [len(deck.slides)]
        for number, page_plan in enumerate(pages[1:], start=2):
            # The commentary goes on: a page of its own with the title numbered (2/2), the box under the header 盈利质量分析（续） at the left where the table is on the first page,
            # and no table, as the team's second page of the QoE is (a photo of the team's deck, 2026-12-15)
            more = deck.slides.add_slide(layout)
            for placeholder in list(more.shapes):
                placeholder._element.getparent().remove(placeholder._element)
            for source in CONTINUATION_SHAPES:
                more.shapes._spTree.append(copy.deepcopy(sources[source]._element))
            further = {shape.name: shape for shape in more.shapes}
            _set_runs(further["projTitle"], [_numbered(name, number, len(pages), chinese)])
            _set_runs(further["Text-commentary"], [f"{overview}（续）" if chinese else f"{overview} (cont'd)"])
            for box in (further["Text-commentary"], further["textMainBullets"]):
                box.left = sources["Table Placeholder"].left
            _leave_gap(further["textMainBullets"])
            _write_commentary(further["textMainBullets"], page_plan, chinese, links)
            slides.append(len(deck.slides))
        added.append({"kind": kind, "slide": slides[0], "slides": slides, "pages": len(pages), "rows": drawn["rows"], "hidden_with_figures": [r.row for r in hidden], "hidden_drawn": sorted(also_drawn),
                      "commentary_pending": not lines, "too_many_rows": drawn["rows"] > MAX_ROWS_ON_A_PAGE, "narrow": drawn["narrow"], "notice": under["notice"], "notice_fits": under["notice_fits"],
                      "table_bottom": int(placeholder.top) + drawn["height"], "source_line": under["source_bottom"] is not None,
                      "schedule_items": sum(1 for part in schedule if part["type"] == "item"), "remark_items": sum(1 for part in schedule if part["type"] in ("item", "note", "child") and part.get("remark")),
                      "remarks_not_shown": unshown_remarks(bridge, schedule), "left_out": left_out,
                      "reasons_missing": [part["lead"] for part in schedule if part["type"] == "item" and not part.get("why")],
                      "rows_not_drawn": rows_not_drawn(bridge), "linked": sorted(key for key, target in links.items() if target is not None)})
    if added:
        deck.save(str(deck_path))
    return added
