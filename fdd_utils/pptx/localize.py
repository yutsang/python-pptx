"""The words of a deck in the language of the report, when the databook was written in the other one (2026-12-11).

The owner's rule: an English deck is English all through and a Chinese deck Chinese, whatever language the databook is in; a mismatch is handled by
what the project remembers (mappings.yml and the glossary below) or by translation. The statements' rows and an account's own name are done where
they are built (payloads.py: `_find_english_display_name`, `english_statement_frames`; mappings.yml and keyword_registry). This module does the
lines of an account's own breakdown table (title, rows, the rows under a row, the total), which carry the tab's wording.

What it does not do: translate a name it was not told. A counterparty, a project, a company stays as written (it is a name, not a word), and a
label that is neither is left as the databook has it and counted, so the delivery decision says how many were left rather than the deck looking
translated when it is not. A model translating those is the next step and a paid one; it is not here.
"""
from __future__ import annotations

import copy
import re
from typing import Any, Dict, List, Optional, Tuple

from ..financial_common import contains_chinese_text
from ..workbook import find_mapping_key

#: English -> Chinese, the wording of a Chinese finished report. One row each; the other direction is read from it.
GLOSSARY = {
    "cost": "原值", "accumulated depreciation": "累计折旧", "net book value": "净值", "carrying amount": "账面价值", "carrying value": "账面价值",
    "impairment": "减值准备", "provision for impairment": "减值准备", "building": "房屋建筑物", "buildings": "房屋建筑物", "land use rights": "土地使用权",
    "machinery": "机器设备", "equipment": "设备", "motor vehicles": "运输工具", "office equipment": "办公设备", "electronic equipment": "电子设备",
    "leasehold improvements": "租入固定资产改良", "construction in progress": "在建工程", "others": "其他", "other": "其他", "subtotal": "小计",
    "opening balance": "期初余额", "closing balance": "期末余额", "additions": "本期增加", "disposals": "本期减少", "depreciation": "折旧",
    "amortisation": "摊销", "amortization": "摊销", "rental income": "租金收入", "property management fee income": "物业管理费收入",
    "property management fee": "物业管理费", "interest expense": "利息支出", "interest income": "利息收入", "exchange gain/loss": "汇兑损益",
    "bank charges": "银行手续费", "audit fee": "审计费", "legal fee": "法律咨询费", "consulting fee": "咨询费", "accounting service fee": "会计服务费",
    "salaries": "工资", "staff costs": "职工薪酬", "utilities": "水电费", "repair and maintenance": "维修费", "insurance": "保险费",
    "property tax": "房产税", "land use tax": "土地使用税", "stamp duty": "印花税", "value-added tax": "增值税", "vat": "增值税",
    "urban maintenance and construction tax": "城市维护建设税", "education surcharge": "教育费附加", "local education surcharge": "地方教育费附加",
    "corporate income tax": "企业所得税", "deposits": "押金", "security deposits": "保证金", "retention money": "质保金", "prepaid expenses": "预付费用",
    "total": "合计", "land": "土地", "deposits with banks": "银行存款", "revenue from principal operations": "主营业务收入",
    "other operating income": "其他业务收入", "other operating costs": "其他业务成本", "depreciation and amortisation": "折旧与摊销",
    "asset management fee": "资产管理费", "phase i": "一期", "phase ii": "二期", "phase iii": "三期",
    "electricity income": "电费收入", "water income": "水费收入", "straight-line adjustment": "直线法调整",
    "straight line levelling adjustments": "直线法调整", "related parties": "关联方", "third parties": "第三方", "within 1 year": "1年以内", "1-2 years": "1-2年", "2-3 years": "2-3年",
    "over 3 years": "3年以上", "bank deposits": "银行存款", "other monetary funds": "其他货币资金", "cash on hand": "库存现金",
    # The two labels a real Chinese deck still showed in English (company log 2026-12-11). Literal wordings, added after the first of each meaning so
    # the reverse table (Chinese -> the first English wording) keeps "Rental income" and "Property management fee income".
    "rental revenue": "租金收入", "management income": "管理费收入", "management fee income": "管理费收入", "property management income": "物业管理费收入",
}

_COMPANY = re.compile(r"公司|集团|银行|有限|合伙|事务所|\b(?:co\.?|ltd\.?|limited|inc\.?|corp\.?|bank|llc|plc)\b", re.IGNORECASE)


def _key(label: str) -> str:
    text = str(label or "").strip().rstrip(":：").replace("（", "(").replace("）", ")").replace("／", "/")
    return re.sub(r"\s+", " ", text).casefold() if not contains_chinese_text(text) else re.sub(r"\s+", "", text)


_TO_ENGLISH = {zh: en for en, zh in reversed(list(GLOSSARY.items()))}          # the first English wording of a Chinese one wins ("building" before "buildings")
_TO_ENGLISH = {_key(zh): en[:1].upper() + en[1:] for zh, en in _TO_ENGLISH.items()}
_TO_CHINESE = {_key(en): zh for en, zh in GLOSSARY.items()}
_TO_ENGLISH.update({_key("房屋"): "Buildings", _key("一期"): "Phase I", _key("二期"): "Phase II", _key("三期"): "Phase III"})                                       # said alone, where the glossary has 房屋建筑物
_JOINED = re.compile(r"\s*[-－—–]\s*")                                                 # "房屋-原值-一期": a name made of the words of the glossary


def translate_label(label: str, to_chinese: bool, mappings: Optional[Dict[str, Any]]) -> str:
    """`label` in the language of the report, or as it is when it is a name, already in that language, or not known."""
    text = str(label or "")
    if not text.strip():
        return text
    if to_chinese:
        if contains_chinese_text(text):
            return text
        hit = _TO_CHINESE.get(_key(text))
        if hit:
            return hit
        if mappings:
            from .payloads import _find_chinese_display_name
            key = find_mapping_key(text, mappings)
            if key:
                name = _find_chinese_display_name(key, text, mappings)
                if contains_chinese_text(name):
                    return name
        return text
    if not contains_chinese_text(text):
        return text
    hit = _TO_ENGLISH.get(_key(text))
    if hit:
        return hit
    from .payloads import _translate_statement_row_label_to_english
    named = _translate_statement_row_label_to_english(text, mappings)
    if not contains_chinese_text(named):
        return named
    parts = _JOINED.split(text.strip())
    if len(parts) >= 2:
        done = [translate_label(part, False, mappings) for part in parts]
        if not any(contains_chinese_text(part) for part in done):
            return " - ".join(done)                                                       # every part known: the name is told part by part
    return text


def _left_in_source(label: str, to_chinese: bool) -> bool:
    """A label the report's language did not reach, and that is a word and not a name."""
    text = str(label or "").strip()
    if not text or _COMPANY.search(text) or len(text) > 40:
        return False
    return (not contains_chinese_text(text) and bool(re.search(r"[A-Za-z]{3,}", text))) if to_chinese else contains_chinese_text(text)


_ISO = re.compile(r"^\d{4}-\d{2}-\d{2}")


def _period_labels(table: Dict[str, Any], to_chinese: bool, statement_type: Any, fiscal_year_end: Any) -> Dict[str, str]:
    """The column headers of a breakdown table in the language of the report. The tab's own header is kept when it already is (2023年, FY23) and a
    date no header was kept for reads as the deck's tables read it; a header of the other language (FY23 in a Chinese deck, 2025年 in an English
    one) is made from the period it stands for. Without this a Chinese deck had FY23..1M26 over three tables and 2023-12-31 over a fourth (2026-12-11)."""
    from .helpers import _format_header_period
    labels = dict(table.get("period_labels") or {})
    for period in table.get("periods") or []:
        current = str(labels.get(period) or "")
        other_language = bool(re.search(r"[A-Za-z]", current)) if to_chinese else contains_chinese_text(current)
        if current and not _ISO.match(current) and not other_language:
            continue
        made = _format_header_period(period, to_chinese, statement_type, fiscal_year_end)
        if made and made != period:
            labels[period] = made
    return labels


def _localize_table(table: Dict[str, Any], to_chinese: bool, mappings: Optional[Dict[str, Any]], left: List[str],
                    statement_type: Any = None, fiscal_year_end: Any = None) -> Dict[str, Any]:
    out = copy.deepcopy(table)
    labels = _period_labels(out, to_chinese, statement_type, fiscal_year_end)
    if labels:
        out["period_labels"] = labels

    def one(holder: Dict[str, Any], field: str = "label") -> None:
        if not isinstance(holder, dict) or not isinstance(holder.get(field), str):
            return
        translated = translate_label(holder[field], to_chinese, mappings)
        if _left_in_source(translated, to_chinese) and translated not in left:
            left.append(translated)
        holder[field] = translated

    one(out, "title")
    for row in out.get("rows") or []:
        one(row)
        for child in row.get("children") or []:
            one(child)
    if isinstance(out.get("total_row"), dict) and "label" in out["total_row"]:
        one(out["total_row"])
    return out


def localize_payload_tables(items: List[Dict[str, Any]], mappings: Optional[Dict[str, Any]], to_chinese: bool) -> Tuple[List[Dict[str, Any]], List[str]]:
    """(the payload items with their breakdown tables in the language of the report, the labels left in the databook's). An item with no table, and
    every item when nothing changes, is the same object it was; the frames and tables of the session are copied, never changed."""
    left: List[str] = []
    out: List[Dict[str, Any]] = []
    for item in items or []:
        frame = item.get("financial_data") if isinstance(item, dict) else None
        table = (getattr(frame, "attrs", None) or {}).get("presentation_detail_table")
        if not isinstance(table, dict):
            out.append(item)
            continue
        attrs = getattr(frame, "attrs", None) or {}
        statement_type = attrs.get("statement_type") or (attrs.get("integrity") or {}).get("statement_type")
        new_table = _localize_table(table, to_chinese, mappings, left, statement_type, attrs.get("fiscal_year_end"))
        if new_table == table:
            out.append(item)
            continue
        copied = frame.copy()
        copied.attrs = dict(frame.attrs)
        copied.attrs["presentation_detail_table"] = new_table
        out.append(dict(item, financial_data=copied))
    return out, left
