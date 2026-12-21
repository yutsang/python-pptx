from __future__ import annotations

# re-added: bound by an import in another section of the pre-split module
import re


from .text import clean_content_quotes
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from ..financial_common import (
    contains_chinese_text,
    contains_predominantly_chinese_text,
    get_pipeline_result_text,
    load_yaml_file,
    package_file_path,
)
from ..keyword_registry import ENGLISH_ACCOUNT_NAMES, STATEMENT_ORDER_SKIP_KEYWORDS, translate_statement_line_to_chinese, translate_statement_line_to_english
from ..workbook import find_mapping_key, mapping_key_for_account


PPTX_DEFAULT_SETTINGS: Dict[str, Any] = {
    "max_commentary_slides_per_statement": 4,
    "executive_summary": {
        "target_words_eng": 110,
        "target_chars_chi": 144,
        "max_sentences_eng": 4,
        "max_sentences_chi": 4,
        "max_tokens": 240,
        "validation_max_tokens": 180,
        "max_input_chars": 1400,
        "max_numeric_sentences": 2,
        "max_workers": 2,
        "enable_validation": True,
        "generation_temperature": 0.2,
        "validation_temperature": 0.1,
    },
    "commentary_packing": {
        "use_pillow_text_fitting": True,
        # Repeatedly bumped up (1.08 -> 1.15 -> 1.25, and the BS override
        # further to 1.13 -> 1.47) in response to page fill plateauing too
        # low -- but the real cause turned out to be _real_para_gap_pt/
        # _real_line_spacing assuming a 6-9pt inter-paragraph gap and 0.9
        # Chinese line spacing that _fill_text_main_bullets_with_category_
        # and_key never actually applies (it hardcodes a flat 3pt gap and
        # 1.0 spacing for every paragraph, any language) plus a capacity
        # formula that floored away up to a full extra line on every box.
        # Once those are fixed at the source (real capacity ~40-50% higher
        # than before), this relax tier goes back to being a small genuine
        # second-chance buffer instead of a compensating hack for an
        # undersized first tier.
        "shape_height_utilization": 1.00,
        "minimum_slot_lines": 22,
        "split_min_remaining_lines": 3,
        "split_min_content_lines": 5,
        # Lowered: pull a whole bullet forward into a slot even when the slot
        # is already 50% full (was 74%). This stops the first IS slot from
        # sitting at 35% fill while later slots are full.
        "move_whole_min_fill_ratio": 0.50,
        "target_fill_min_ratio": 0.95,
        "target_fill_max_ratio": 1.00,
        "ppt_length_ratio": 0.84,
        "ppt_min_chars_eng": 190,
        "ppt_min_chars_chi": 110,
        "ppt_max_sentences_eng": 6,
        "ppt_max_sentences_chi": 5,
        "ppt_max_numeric_sentences": 2,
        "category_line_cost": 0.95,
        "key_line_cost": 1.0,
        "continuation_spacing_penalty": 0.15,
        "line_height_padding_pt": 1.6,
        "split_slot_height_penalty": 1.02,
        "width_scale_min": 0.9,
        "width_scale_max": 1.22,
        "chars_per_line": {
            "single": {"eng": 100, "chi": 50},
            "L": {"eng": 56, "chi": 30},
            "R": {"eng": 56, "chi": 30},
            "default": {"eng": 66, "chi": 36},
        },
        "statement_overrides": {
            "BS": {
                "shape_height_utilization": 1.00,
                "line_height_padding_pt": 1.3,
                "chars_per_line": {
                    "single": {"eng": 106},
                    "L": {"eng": 59},
                    "R": {"eng": 59},
                    "default": {"eng": 69},
                },
            },
        },
    },
}


def _merge_nested_dict(base: Dict[str, Any], overrides: Dict[str, Any]) -> Dict[str, Any]:
    merged = dict(base or {})
    for key, value in (overrides or {}).items():
        if isinstance(value, dict) and isinstance(merged.get(key), dict):
            merged[key] = _merge_nested_dict(merged[key], value)
        else:
            merged[key] = value
    return merged


def _load_pptx_settings(config_path: Optional[str] = None) -> Dict[str, Any]:
    config = load_yaml_file(config_path or package_file_path("config.yml"))
    return _merge_nested_dict(PPTX_DEFAULT_SETTINGS, (config or {}).get("pptx") or {})


def _split_text_sentences(text: str, is_chinese: bool) -> List[str]:
    normalized = str(text or "").strip()
    if not normalized:
        return []
    if is_chinese:
        parts = re.split(r"(?<=[。！？；])", normalized)
    else:
        parts = re.split(r"(?<=[.!?;])\s+", normalized)
    return [part.strip() for part in parts if part and part.strip()]


#: Legal-form tails and place-of-registration brackets carry NO identifying
#: information -- they say what kind of company it is and where it was
#: registered, not which company. The reference deck strips both throughout
#: (甲物业, not 甲物业管理有限公司) and only writes a full legal name
#: when first naming a specific contract counterparty.
_LEGAL_FORM_TAILS = (
    "股份有限责任公司", "股份有限公司", "有限责任公司", "私人有限公司",
    "有限合伙企业", "会计师事务所", "律师事务所", "有限公司",
)
#: Removed only when the bracket holds a short place name. A long bracket is
#: usually a real qualifier and gets left alone.
_REGISTRATION_BRACKET = re.compile(r"[（(][一-鿿]{2,4}[）)](?=[一-鿿]*(?:%s))"
                                   % "|".join(_LEGAL_FORM_TAILS))


_WORKPAPER_ASTERISK = re.compile(r"(?<!\*)\*(?=[\u4e00-\u9fffA-Za-z])")
_LEGAL_FORM_TAIL_RE = re.compile(
    r"(?<![为是属系])(?:" + "|".join(
        sorted(_LEGAL_FORM_TAILS, key=len, reverse=True)
    ) + r")"
)


def shorten_company_names(text: str) -> str:
    """Strip legal-form tails and registration brackets from company names.

    Done deterministically, NOT by prompt. Two separate prompt attempts
    failed outright: the databook's own row labels ARE the full legal names
    (e.g. a row literally reading *某某咨询管理有限公司), and the prompts
    carry a much older, much stronger instruction to reproduce entity names
    from the data exactly. The model correctly followed the stronger rule.
    Shortening a name is a mechanical string operation, so it belongs here
    rather than in an instruction that has to win an argument.

    Deliberately conservative: only the legal form and the registration
    bracket are removed, because neither identifies the party. Trailing
    business descriptors (物业管理 / 企业管理) are NOT stripped -- that would
    reach the reference deck's brevity but risks making two counterparties
    read the same.
    """
    body = str(text or "")
    if not body:
        return body
    # The databook marks counterparty rows with a leading asterisk (*甲企业发
    # 展, *ABC LOGISTICS). It is a workpaper marker, not part of the name,
    # and it reached a real deck as "*乙纸业有限公司" once the model was
    # given the component rows to quote from. Same reasoning as the legal-form
    # tail below: mechanical, so it does not belong in an instruction.
    # Anywhere in the sentence, not only at its start. The old lookbehind
    # required a NON-word character before the asterisk, and Chinese is all
    # word characters, so "应付*甲企业发展" kept its marker and a real deck
    # shipped "备注提及*乙纸业1,234元". Guarding on a preceding asterisk
    # instead leaves markdown emphasis alone: in "**x**" the first star is
    # followed by a star (not a name character) and the second is preceded by
    # one.
    body = _WORKPAPER_ASTERISK.sub("", body)
    body = _REGISTRATION_BRACKET.sub("", body)
    # A legal form is only a legal form when it TAILS A NAME. Replacing the
    # bare string everywhere deleted it out of ordinary prose --
    # "该公司为有限合伙企业性质" came out as "该公司为性质" -- which is the
    # same blind-deletion mistake as the reverted enumeration dedupe. A copula
    # in front means the phrase names a CATEGORY, not a company.
    body = _LEGAL_FORM_TAIL_RE.sub("", body)
    return body


#: A minus sign glued to an amount, e.g. "管理层调整-473.2万元". A report does
#: not write a negative that way, and here it is worse than a style point: the
#: account labels in this data are themselves hyphen-joined
#: ("累计摊销-土地使用权-自用资产", "其他应付款-非关联公司-其他"), so a reader
#: meeting "管理层调整-473.2万元" cannot tell a negative amount from another
#: hyphenated segment of the label. Compare the positive "其他应付款-非关联
#: 公司-其他169.0万元" from the same deck -- identical shape, opposite meaning.
#:
#: Guards, each earning its place against a real string in the shipped deck:
#:   (?<![\d\-])  a digit before it makes this a RANGE, not a sign
#:                ("2026年1-6月", "2023-01-01"); a hyphen before it is a label
#:                separator that happens to precede a number.
#:   (?=[\d])     "ABCD-005中国银行" is a code, but so is anything else
#:                hyphen-then-digit -- what disqualifies it is the missing
#:                currency unit below, not this.
#:   the unit     only 元/千元/万元/亿元. "1-6月" and bare "2024-2025" carry no
#:                currency unit and are left alone.
_GLUED_NEGATIVE_AMOUNT = re.compile(
    r"(?<![\d\-−－])[-−－](?=\d)((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*(亿元|万元|千元|元)"
)


def _rewrite_glued_negative_amounts(text: str) -> str:
    """"...调整-473.2万元" -> "...调整负473.2万元".

    负 rather than 减少/冲减: this is a negative BALANCE, not necessarily a
    movement, and asserting a direction the data may not support is the kind
    of unsupported inference the Validator exists to catch. Where the model
    does know the semantics the prompt asks it to say so outright; this is the
    floor, not the ceiling.
    """
    return _GLUED_NEGATIVE_AMOUNT.sub(r"负\1\2", str(text or ""))


#: 「于A年度、B年度、C年度及D期间分别为W、X、Y及Z」. Every period must open with a
#: four-digit year, which is what keeps the frame from swallowing the subject in
#: front of it: a looser pattern rewrote 「折旧摊销于2023年度…」 into
#: 「…，折旧摊销于2023年度未发生」, carrying the account name into the tail.
_PERIOD_TOKEN = r"\d{4}年[^、及和，。；;]{0,14}?"
# 于 / 在 / nothing at all -- a real deck writes all three ("X于2023年度…",
# "X在2023年度…", "X：2023年度、2024年度…分别为"). The prefix can be dropped
# safely only because every period token must still open with a four-digit year.
_PERIOD_SERIES_SENTENCE = re.compile(
    r"(于|在)?((?:" + _PERIOD_TOKEN + r"[、及和])+" + _PERIOD_TOKEN + r")"
    r"(?:期间|期末)?\s*分别为\s*"
    # 「分别为人民币0万元、92.0万元…」 -- the currency word sits between 分别为 and
    # the first digit and stopped the match dead. A real run kept three nil
    # mentions for exactly this, while the probe filed them as unpairable.
    r"(?:人民币|人民幣|CNY|RMB)?\s*((?:(?:人民币|人民幣|CNY|RMB)?\s*-?[\d,]+(?:\.\d+)?\s*(?:万元|亿元|元)\s*[、及和]?\s*)+)"
)
# The same series written the other way round -- 「分别为0万元、29.4万元…，于2023
# 年度、2024年度…期间发生」. Seven of the eight nil mentions left in a real deck
# after the first pass were this shape; it pairs exactly as well, just in the
# reverse order, so there is no reason to leave it alone.
_PERIOD_SERIES_REVERSED = re.compile(
    r"分别为\s*" r"(?:人民币|人民幣|CNY|RMB)?\s*((?:(?:人民币|人民幣|CNY|RMB)?\s*-?[\d,]+(?:\.\d+)?\s*(?:万元|亿元|元)\s*[、及和]?\s*)+)"
    r"[，,]\s*(于|在)?((?:" + _PERIOD_TOKEN + r"[、及和])+" + _PERIOD_TOKEN + r")"
    # 发生/列示 is REQUIRED, and that is the whole point: the period token is
    # non-greedy, so with an all-optional tail the engine stopped at 「2026年」
    # and left 「1至6月期间发生」 stranded after the rewrite. A mandatory
    # terminator forces the token out to its full 「2026年1至6月」.
    r"(?:期间|期末)?\s*(?:发生|列示)"
)
#: 「2023年度、2024年度、2025年度及2026年1至6月期间，三代手续费返还分别为…」 --
#: the frame, a comma, then a NAMED series. The name is short by construction so
#: this cannot reach back across a clause boundary.
_FRAMED_NAMED_SERIES = re.compile(
    r"((?:" + _PERIOD_TOKEN + r"[、及和])+" + _PERIOD_TOKEN + r")(?:期间|期末)?\s*[，,]\s*"
    r"([^，。；;：:]{1,24}?)分别为\s*(?:人民币|人民幣|CNY|RMB)?\s*"
    r"((?:(?:人民币|人民幣|CNY|RMB)?\s*-?[\d,]+(?:\.\d+)?\s*(?:万元|亿元|元)\s*[、及和]?\s*)+)"
)
_SERIES_AMOUNT = re.compile(r"(?:人民币|人民幣|CNY|RMB)?\s*(-?[\d,]+(?:\.\d+)?)\s*(万元|亿元|元)")


#: A frame ends at 期间/期末, at punctuation, or straight into 分别为 -- a real
#: deck writes 「于2023年、2024年、2025年及2026年1-6月分别为…」 with no 期间 at
#: all, and requiring one made the bullet-scoped pass see no frame and leave
#: three nil mentions standing.
#: A bare 「X分别为A、B、C、D」 with no frame of its own, optionally closed by
#: 「，于同期发生」. Resolved against the last frame seen EARLIER IN THE SAME
#: BULLET -- which is where the frame usually is. Six of the seven survivors of
#: the sentence-local passes were this: the writer states the periods once and
#: then runs several series under them.
_BARE_SERIES = re.compile(
    r"分别为\s*(?:人民币|人民幣|CNY|RMB)?\s*"
    r"((?:(?:人民币|人民幣|CNY|RMB)?\s*-?[\d,]+(?:\.\d+)?\s*(?:万元|亿元|元)\s*[、及和]?\s*)+)"
    r"(?:\s*[，,]\s*(?:于|在)?同期(?:发生|列示)?)?"
)
_ANY_FRAME = re.compile(r"(?:" + _PERIOD_TOKEN + r"[、及和])+" + _PERIOD_TOKEN + r"(?=期间|期末|分别为|[，,。；;])")


def _split_series(periods, pairs):
    """(kept, nil) as [(period, "12.3万元"), ...], or None when unpairable."""
    if len(periods) != len(pairs) or len(periods) < 2:
        return None
    kept, nil = [], []
    for period, (value, unit) in zip(periods, pairs):
        try:
            zero = float(value.replace(",", "")) == 0.0
        except ValueError:
            return None
        (nil if zero else kept).append((period, value + unit))
    if not nil or not kept:
        return None
    return kept, nil


def _join(items, index):
    picked = [item[index] for item in items]
    return picked[0] if len(picked) == 1 else "、".join(picked[:-1]) + "及" + picked[-1]


def _phrase(kept, nil, lead="于"):
    head = ("%s%s为%s" % (lead, kept[0][0], kept[0][1]) if len(kept) == 1
            else "%s%s期间分别为%s" % (lead, _join(kept, 0), _join(kept, 1)))
    return "%s，%s未发生" % (head, _join(nil, 0))


def rewrite_nil_periods_out_of_series(text: str) -> str:
    """Pull the nil periods out of a multi-period enumeration.

    prompts.yml has asked for this since it was written, in as many words and
    with a worked example of the wrong form. A seven-entity run shipped about
    forty of them anyway, which is the same lesson the company-name rule taught:
    a rule stated only in the prompt is a request, and the model declines it
    often enough to matter.

    Four shapes, because a real deck writes all four:

      于A、B、C、D期间分别为W、X、Y、Z          frame first, then amounts
      A、B、C、D期间，某项分别为W、X、Y、Z      frame, then a NAMED series
      分别为W、X、Y、Z，于A、B、C、D期间发生    amounts first, frame after
      某项分别为W、X、Y、Z[，于同期发生]        no frame -- use the bullet's last

    The fourth is why this works on a whole bullet rather than a sentence at a
    time. The writer states the periods once and runs several series under them,
    so the frame for 「加计抵减分别为0万元、0.4万元、0万元及0万元」 is two clauses
    back. Pairing is positional and the counts must match exactly; anything that
    does not pair is left alone.
    """
    body = str(text or "")
    if "分别为" not in body:
        return body

    def _fix(match: "re.Match") -> str:
        lead = match.group(1) or ""
        split = _split_series(
            [p.strip() for p in re.split(r"[、及和]", match.group(2)) if p.strip()],
            _SERIES_AMOUNT.findall(match.group(3)))
        return match.group(0) if split is None else _phrase(*split, lead=lead)

    def _fix_framed_named(match: "re.Match") -> str:
        frame, name, amounts = match.group(1), match.group(2), match.group(3)
        split = _split_series(
            [p.strip() for p in re.split(r"[、及和]", frame) if p.strip()],
            _SERIES_AMOUNT.findall(amounts))
        # The frame is consumed along with the series: restating it and then
        # immediately contradicting it ("2023年度…期间，X于2024年度为…") reads
        # like two sentences fighting.
        return match.group(0) if split is None else name + _phrase(*split)

    def _fix_reversed(match: "re.Match") -> str:
        split = _split_series(
            [p.strip() for p in re.split(r"[、及和]", match.group(3)) if p.strip()],
            _SERIES_AMOUNT.findall(match.group(1)))
        return match.group(0) if split is None else _phrase(*split, lead=match.group(2) or "于")

    # ONE left-to-right pass over the ORIGINAL text. Rewriting in stages and
    # then looking for a frame does not work: the earlier stage consumes or
    # reshapes the very frame the later one needs, and a run where the frame had
    # been rewritten to three periods refused to pair a four-amount series --
    # correctly, against text that no longer said what the writer wrote.
    spans = []
    for pattern, kind in ((_PERIOD_SERIES_SENTENCE, "own"),
                          (_FRAMED_NAMED_SERIES, "named"),
                          (_PERIOD_SERIES_REVERSED, "rev"),
                          (_BARE_SERIES, "bare")):
        for match in pattern.finditer(body):
            spans.append((match.start(), -(match.end() - match.start()), kind, match))
    spans.sort()

    frames = [(m.end(), m.group(0)) for m in _ANY_FRAME.finditer(body)]

    out, cursor = [], 0
    for start_at, _neg_len, kind, match in spans:
        if start_at < cursor:
            continue                      # already covered by a more specific span
        if kind == "own":
            periods, amounts, lead, name = match.group(2), match.group(3), match.group(1) or "", ""
        elif kind == "named":
            periods, amounts, lead, name = match.group(1), match.group(3), "于", match.group(2)
        elif kind == "rev":
            periods, amounts, lead, name = match.group(3), match.group(1), match.group(2) or "于", ""
        else:
            earlier = [text for end_at, text in frames if end_at <= start_at]
            if not earlier:
                continue
            periods, amounts, lead, name = earlier[-1], match.group(1), "于", ""
        split = _split_series(
            [p.strip() for p in re.split(r"[、及和]", periods) if p.strip()],
            _SERIES_AMOUNT.findall(amounts))
        if split is None:
            continue
        out.append(body[cursor:start_at])
        out.append(name + _phrase(*split, lead=lead))
        cursor = match.end()
    out.append(body[cursor:])
    return "".join(out)


_OVERPRECISE = re.compile(r"(-?[\d,]+)\.(\d{2,})\s*(万元)|(-?[\d,]+)\.(\d{3,})\s*(亿元)")


def round_to_house_precision(text: str) -> str:
    """万元 to one decimal, 亿元 to two -- which prompts.yml has asked for all
    along ("万元保留**1位小数**、亿元保留**2位小数**").

    A real deck shipped 「押金余额较上年末增长4.9787万元」. Four decimals on a
    万元 figure is a raw division printed as-is, and it is the kind of thing a
    reader notices before anything else on the page. Only ever REDUCES
    precision; a figure already at or under the house rule is untouched.
    """
    from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

    def _fix(match: "re.Match") -> str:
        whole, frac, unit = (match.group(1), match.group(2), match.group(3))
        places = 1
        if whole is None:
            whole, frac, unit, places = match.group(4), match.group(5), match.group(6), 2
        try:
            # decimal half-up on the written digits: float formatting printed 1.95 as 1.9 (client file, 2026-11-09). Rounding
            # an already-rounded figure can still be off by the last digit (12.348675 written 12.35 becomes 12.4); the agent's
            # evidence gives one decimal from the exact value so its text never reaches this with two.
            value = Decimal(whole.replace(",", "") + "." + frac).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
        except (InvalidOperation, ValueError):
            return match.group(0)
        return "{:,.{p}f}{u}".format(value, p=places, u=unit)

    return _OVERPRECISE.sub(_fix, str(text or ""))


#: 「应收账款余额合计人民币0万元」. prompts.yml line 213 asks for 「无余额」 and
#: forbids 「余额为0元」. Anchored on the word 余额 immediately before the figure,
#: so it can only ever hit an account's own balance and never a zero inside a
#: composition list.
_NIL_BALANCE = re.compile(
    r"余额(?:合计|总计)?\s*(?:为|是)?\s*(?:人民币|人民幣|CNY|RMB)?\s*-?0(?:\.0+)?\s*(?:万元|亿元|元)"
)


#: 「其余0.0万元为管理层调整等」. A residual of nothing is a clause that says
#: nothing -- prompts.yml already forbids 「等于重复科目名称、没有新增信息」
#: filler. Cut to the clause boundary, never across a sentence end.
_NIL_RESIDUAL = re.compile(r"[，,、；;]\s*其余\s*-?0(?:\.0+)?\s*(?:万元|亿元|元)[^。；;]*")
_NIL_RESIDUAL_ALONE = re.compile(r"(?:^|(?<=[。；;]))\s*其余\s*-?0(?:\.0+)?\s*(?:万元|亿元|元)[^。；;]*[。；;]?")


def drop_nil_residual(text: str) -> str:
    """Delete a residual clause whose residual is zero."""
    body = _NIL_RESIDUAL.sub("", str(text or ""))
    return _NIL_RESIDUAL_ALONE.sub("", body)


def rewrite_nil_balance(text: str) -> str:
    """An account with no balance reads 「无余额」, not 「余额合计0万元」."""
    return _NIL_BALANCE.sub("无余额", str(text or ""))


def _normalize_slide_commentary_text(text: str) -> str:
    normalized = clean_content_quotes(str(text or ""))
    if not normalized:
        return ""
    normalized = normalized.replace("\r\n", "\n")
    normalized = re.sub(r"[ \t]+", " ", normalized)
    normalized = re.sub(r"\n{3,}", "\n\n", normalized)
    # FDD Agent 2.0 (2026-12-21): the rewrites that used to follow (shorten_company_names, _rewrite_glued_negative_amounts,
    # rewrite_nil_periods_out_of_series, round_to_house_precision, rewrite_nil_balance, drop_nil_residual) are not applied. In the old product
    # they repaired figures and phrases a model had typed; here every figure of a paragraph is printed by Python from the evidence (report/handles.py)
    # and the paragraph was checked as printed, so a rewrite after the check would put text on the slide that nothing checked. The functions stay
    # in this file, with their history, and nothing on the agent path calls them.
    return normalized.strip()


def _extract_summary(content):
    text = str(content or "").strip()
    if not text:
        return ""
    if _looks_like_blocked_ai_content(text):
        return ""
    return text


def _looks_like_blocked_ai_content(text: str) -> bool:
    normalized = str(text or "").strip()
    if not normalized:
        return False
    lowered = normalized.lower()
    blocked_markers = (
        "<!doctype html",
        "<html",
        "ac_block_page",
        "sp.eagleyun.cn",
        "form.submit()",
        "api.deepseek.com",
        "request_uri",
        "request_user_agent",
    )
    return any(marker in lowered for marker in blocked_markers)


def _extract_final_content(result_dict):
    # Defence in depth: strip any Qwen3 <think> block that slipped through (e.g.
    # via run_generator_reprompt, which skips the _ensure pass) before it can
    # render into a no-autofit text box and overflow / leak reasoning.
    from fdd_agentic.ai import strip_thinking
    return strip_thinking(get_pipeline_result_text(result_dict))


def _build_statement_order(
    financial_statement_df: Optional[pd.DataFrame],
    mappings: Dict[str, Any],
) -> tuple[Dict[str, int], Dict[str, str]]:
    financial_statement_order: Dict[str, int] = {}
    statement_display_names: Dict[str, str] = {}
    if financial_statement_df is None or financial_statement_df.empty or len(financial_statement_df.columns) == 0:
        return financial_statement_order, statement_display_names

    first_col = financial_statement_df.iloc[:, 0]
    skip_keywords = STATEMENT_ORDER_SKIP_KEYWORDS
    for idx, account_name_in_statement in enumerate(first_col):
        if pd.isna(account_name_in_statement):
            continue

        account_name_str = str(account_name_in_statement).strip()
        if not account_name_str or any(skip in account_name_str.lower() for skip in skip_keywords):
            continue

        mapping_key = find_mapping_key(account_name_str, mappings)
        if mapping_key:
            financial_statement_order[mapping_key] = idx
            statement_display_names[mapping_key] = account_name_str

        financial_statement_order[account_name_str] = idx

    return financial_statement_order, statement_display_names


# Common Traditional -> Simplified character pairs that show up in
# mappings.yml's own Chinese aliases (e.g. "貨幣資金" vs "货币资金"). Not a
# general S/T converter -- just enough of this narrow FDD-account-name
# vocabulary to (a) normalize a Traditional alias to its Simplified spelling
# for detecting "these two aliases are the same concept, just different
# script" and (b) prefer Simplified for the final label, matching the
# convention CATEGORY_TRANSLATIONS_ZH already uses for section headers
# (fdd_agentic/keyword_registry.py).
_TRADITIONAL_TO_SIMPLIFIED_PAIRS = {
    "貨": "货", "應": "应", "產": "产", "負": "负", "稅": "税", "資": "资",
    "積": "积", "準": "准", "幣": "币", "讓": "让", "長": "长", "遞": "递",
    "認": "认", "賬": "账", "債": "债", "現": "现", "後": "后", "裡": "里",
    "歸": "归", "屬": "属", "歷": "历", "業": "业", "當": "当", "項": "项",
    "餘": "余", "繳": "缴", "會": "会", "計": "计", "師": "师", "貴": "贵",
    "賣": "卖", "買": "买", "須": "须", "廠": "厂", "聯": "联", "繫": "系",
    "務": "务", "單": "单", "帳": "帐", "報": "报",
    # Audited (extracted directly from mappings.yml's own alias vocabulary,
    # see: "python3 -c 'grep aliases + CJK char diff'" in this commit's history)
    "內": "内", "動": "动", "發": "发", "實": "实", "損": "损", "據": "据",
    "攤": "摊", "權": "权", "減": "减", "潤": "润", "無": "无", "營": "营",
    "綜": "综", "職": "职", "譽": "誉", "財": "财", "費": "费", "賃": "赁",
    "預": "预",
}
_TRADITIONAL_TO_SIMPLIFIED = str.maketrans(_TRADITIONAL_TO_SIMPLIFIED_PAIRS)


def _find_chinese_display_name(mapping_key: str, fallback: str, mappings: Dict[str, Any]) -> str:
    """display_name (built in _build_statement_order) is whatever literal
    text sits in that account's row in the Financials-summary sheet -- for
    an English-labelled source databook (e.g. reference workbook's "Cash at bank and
    on hand"), that stays English even when the REPORT is being generated
    in Chinese, since nothing translates it. mappings.yml already carries a
    Chinese alias for essentially every account (used for matching Chinese
    source sheets) -- reuse one of those as the Chinese-report label instead
    of leaving the English source text in an otherwise fully-translated
    Chinese bullet.

    A single mapping_key's aliases list often mixes a precise term with
    broader catch-all synonyms for MATCHING purposes (e.g. Capital's aliases
    include both "实收资本"/paid-in capital AND "股东权益"/shareholders'
    equity -- correct for fuzzy-matching a client's sheet name, but "股东权益"
    would be a semantically WRONG display label for a paid-in-capital
    account). Picking "any CJK alias" isn't safe.

    Approach: group the CJK aliases by their Simplified-normalized spelling
    (so a Traditional/Simplified pair like "實收資本"/"实收资本" is treated as
    ONE concept, not two competing candidates), rank the resulting concepts
    by how close any of their members sit to where `fallback` itself
    appears in the alias list (aliases are typically authored in loosely
    paired EN/CN blocks, e.g. "...实收资本", "Paid-in capital" sit adjacent),
    and return the Simplified spelling of the winning concept."""
    # The databook's own Chinese wording is the account's name in its deck, as the left-hand table already writes it. Only a clean label: one
    # with a colon, a bracket, a comma or a space is a line of a statement ("减：营业税金及附加"), not the account's name. 营业税金及附加 in the
    # table and 税金及附加 in the heading above its commentary was the same account called two things (a reviewer of a client deck, 2026-12-10).
    own = str(fallback or "").strip()
    if own and contains_chinese_text(own) and len(own) <= 14 and not re.search(r"[\s:：（）()、，,;；]", own):
        return own.translate(_TRADITIONAL_TO_SIMPLIFIED)
    config = mappings.get(mapping_key) if isinstance(mappings, dict) else None
    aliases = config.get("aliases") if isinstance(config, dict) else None
    if not isinstance(aliases, list) or not aliases:
        return fallback
    aliases = [str(a).strip() for a in aliases]
    chinese_indices = [i for i, a in enumerate(aliases) if contains_chinese_text(a)]
    if not chinese_indices:
        return fallback

    normalized_fallback = str(fallback or "").strip().lower()
    fallback_idx = next(
        (i for i, a in enumerate(aliases) if a.lower() == normalized_fallback),
        len(aliases) // 2,  # unknown position -- fall back to the list midpoint
    )

    concepts: Dict[str, Dict[str, Any]] = {}
    for i in chinese_indices:
        simplified = aliases[i].translate(_TRADITIONAL_TO_SIMPLIFIED)
        entry = concepts.setdefault(simplified, {"best_distance": None, "simplified_form": None})
        distance = abs(i - fallback_idx)
        if entry["best_distance"] is None or distance < entry["best_distance"]:
            entry["best_distance"] = distance
        if aliases[i] == simplified:
            entry["simplified_form"] = aliases[i]

    best_concept = min(concepts.items(), key=lambda kv: kv[1]["best_distance"])
    simplified_key, entry = best_concept
    return entry["simplified_form"] or simplified_key


def _translate_statement_row_label(label: str, mappings: Optional[Dict[str, Any]]) -> str:
    """Translates ONE row label from the embedded BS/IS summary table
    (embed_financial_tables) to Chinese, for a Chinese-language report.

    Unlike commentary bullets (which carry their own resolved mapping_key
    via build_pptx_structured_payloads), these rows come straight from
    extract_balance_sheet_and_income_statement's own parse of the raw
    Financials-sheet text -- there was previously NO translation path for
    them at all, so a Chinese report's embedded table stayed 100% English
    even though the title/commentary around it were fully translated.

    Two label classes need two different lookups: (1) individual account
    rows (e.g. "Cash at bank and on hand") resolve via the same
    mappings.yml alias machinery _find_chinese_display_name already uses
    for commentary, by first recovering the mapping_key with
    find_mapping_key; (2) statement-structure total/subtotal rows (e.g.
    "Total current assets") aren't mapping_key accounts at all, so they
    fall back to the small fixed STATEMENT_TOTAL_LINE_TRANSLATIONS_ZH
    table. Returns `label` unchanged if neither resolves (e.g. an
    already-Chinese source label, or a genuinely unmapped line) --
    partial coverage beats a blank or crashed cell.
    """
    label = str(label or "")
    if not label.strip() or contains_chinese_text(label):
        return label
    if mappings:
        mapping_key = find_mapping_key(label, mappings)
        if mapping_key:
            return _find_chinese_display_name(mapping_key, label, mappings)
    return translate_statement_line_to_chinese(label) or label


def _find_english_display_name(mapping_key: str, fallback: str, mappings: Dict[str, Any]) -> str:
    """The English name of an account whose row in the databook is Chinese (2026-12-11, the owner: an English deck is English all through; a
    Chinese databook's own wording stood in the bullets and the tables of one). The counterpart of `_find_chinese_display_name`: mappings.yml
    is the memory of how each account is called in both languages, and the English alias written nearest to the databook's own Chinese wording
    is taken, sentence case before title case ('Accounts payable', not 'Accounts Payable'), an abbreviation ('AP') never. keyword_registry's
    ENGLISH_ACCOUNT_NAMES is looked at first: the nearest alias gave 'Accounts payables' and 'Deferred tax liabilities' for 递延所得税资产. A label
    that is already English is returned as it is. With no English alias the mapping's own key is used when it reads as a name; else the Chinese label
    stays and the caller reports it."""
    own = str(fallback or "").strip()
    if not own or not contains_chinese_text(own):
        return fallback
    if mapping_key in ENGLISH_ACCOUNT_NAMES:
        return ENGLISH_ACCOUNT_NAMES[mapping_key]
    config = mappings.get(mapping_key) if isinstance(mappings, dict) and mapping_key else None
    aliases = [str(a).strip() for a in (config.get("aliases") if isinstance(config, dict) else None) or []]
    named = [(i, a) for i, a in enumerate(aliases) if a and not contains_chinese_text(a) and len(a) > 3 and not a.isupper()]
    if not named:
        key = str(mapping_key or "")
        return key if key and not contains_chinese_text(key) and len(key) > 3 and not key.isupper() else fallback
    simplified = own.translate(_TRADITIONAL_TO_SIMPLIFIED)
    at = next((i for i, a in enumerate(aliases) if a.translate(_TRADITIONAL_TO_SIMPLIFIED) == simplified), None)
    if at is None:
        chinese = [i for i, a in enumerate(aliases) if contains_chinese_text(a)]
        at = sum(chinese) / len(chinese) if chinese else len(aliases) / 2

    def rank(item):
        i, a = item
        title_case = a != a[0] + a[1:].lower()               # 'Accounts Payable', 'Long-term Deferred Tax Assets'
        return (abs(i - at), title_case, i)
    return min(named, key=rank)[1]


def _translate_statement_row_label_to_english(label: str, mappings: Optional[Dict[str, Any]]) -> str:
    """One row label of the embedded BS/IS table, for an English deck. A line of the statement's own structure ('流动资产合计') through the
    fixed table, an account through mappings.yml; what neither knows is returned as it is (the caller counts those)."""
    label = str(label or "")
    if not label.strip() or not contains_chinese_text(label):
        return label
    simplified = label.translate(_TRADITIONAL_TO_SIMPLIFIED)
    line = translate_statement_line_to_english(simplified)
    if line:
        return line
    if mappings:
        mapping_key = find_mapping_key(label, mappings)
        if mapping_key:
            name = _find_english_display_name(mapping_key, label, mappings)
            if not contains_chinese_text(name):
                return name
    return label


def english_statement_frames(bs_is_results: Optional[Dict[str, Any]], mappings: Optional[Dict[str, Any]]) -> Tuple[Optional[Dict[str, Any]], List[str]]:
    """(a copy of bs_is_results whose balance sheet and income statement name their rows in English, the labels no table or alias could
    translate). The first column is the label; nothing else of a frame is touched. The input is not changed."""
    if not bs_is_results:
        return bs_is_results, []
    out = dict(bs_is_results)
    left: List[str] = []
    for key in ("balance_sheet", "income_statement"):
        df = out.get(key)
        if df is None or getattr(df, "empty", True) or len(df.columns) == 0:
            continue
        labels = [_translate_statement_row_label_to_english(v, mappings) if isinstance(v, str) else v for v in df.iloc[:, 0].tolist()]
        left += [v for v in labels if isinstance(v, str) and contains_chinese_text(v) and v not in left]
        copy = df.copy()
        copy.attrs = dict(df.attrs)
        copy.iloc[:, 0] = labels
        out[key] = copy
    return out, left


def _has_significant_balance(financial_data: Optional[pd.DataFrame]) -> bool:
    """Does this account carry a balance worth commenting on?

    The dataframe handed in is the PROJECTION frame -- one stage, ONE date
    column -- so scanning it answers "is the latest period non-zero", not the
    question actually being asked. An account that ran to nil by the reporting
    date but had real activity in earlier periods (a real reference case 投资收益
    reads 0 at 2026-03-31 with prior-year movement) was silently dropped from
    the deck after its commentary had already been generated and paid for.

    workbook.py already computes exactly the right signal while parsing --
    any_period_nonzero_by_description, |v| >= 0.01 over ALL periods of the
    stage -- and filter_zero_value_rows already uses it to decide which ROWS
    survive. Use it here for the same decision at ACCOUNT level; fall back to
    the single-column scan only when the attribute is absent.
    """
    if financial_data is None or financial_data.empty:
        return True

    any_period = financial_data.attrs.get("any_period_nonzero_by_description")
    if isinstance(any_period, dict) and any_period:
        return any(bool(v) for v in any_period.values())

    numeric_cols = financial_data.select_dtypes(include=[float, int]).columns
    if len(numeric_cols) == 0:
        return True

    for col in numeric_cols:
        if (financial_data[col].abs() >= 0.01).any():
            return True
    return False


def build_pptx_structured_payloads(
    ai_results,
    mappings,
    bs_is_results=None,
    dfs=None,
    resolved_keys=None,
    keep_without_balance=False,
):
    """`resolved_keys` is {tab name: mapping key} from the resolver (workbook.resolved_mapping_keys): the account's mapping is what the resolver
    decided, and only without it the tab's name or the title of its block is looked up.
    `keep_without_balance` (FDD Agent 2.0): an account is not left out for failing _has_significant_balance. Whether an account is worth a
    paragraph is the agent's decision there (it leaves a section with leave_section, and what it left is not in `ai_results`), and the test
    below is not safe to decide it in its place: on a real databook it read False for an account whose contract held 29 non-zero component
    facts, because the frame's any_period_nonzero_by_description held one description, a remark the reader had taken for the only line."""
    from .exporters import logger  # local: payloads imports the later exporters; module-level would be a cycle
    if not ai_results:
        return {"BS": [], "IS": []}

    balance_sheet_df = bs_is_results.get("balance_sheet") if bs_is_results else None
    income_statement_df = bs_is_results.get("income_statement") if bs_is_results else None
    bs_order, bs_display_names = _build_statement_order(balance_sheet_df, mappings)
    is_order, is_display_names = _build_statement_order(income_statement_df, mappings)

    payloads = {"BS": [], "IS": []}
    sortable_items = {"BS": [], "IS": []}

    def _title_of(account_key):
        frame = dfs.get(account_key) if dfs and account_key in dfs else None
        attrs = getattr(frame, "attrs", {}) or {}
        return attrs.get("block_title") or (attrs.get("integrity") or {}).get("block_title")

    # Two passes: what the tab's name and the resolver say, then the title of the block for the tabs left over -- and a title only fills a
    # mapping no other account already holds (a tab copied from Long-term loans with its title left on it is not a second Long-term loans).
    keys_by_account = {account_key: mapping_key_for_account(account_key, mappings, resolved_keys) for account_key in ai_results}
    claimed = {key for key in keys_by_account.values() if key}
    for account_key, key in keys_by_account.items():
        if key or str(account_key).startswith("__") or str(account_key).strip() in (resolved_keys or {}):
            continue
        guess = mapping_key_for_account(account_key, mappings, None, _title_of(account_key))
        if guess and guess not in claimed:
            keys_by_account[account_key] = guess
            claimed.add(guess)
        elif guess:
            logger.warning("Not filing %s under %s by its block title: another account already is", account_key, guess)

    for account_key, result in ai_results.items():
        financial_data = dfs.get(account_key) if dfs and account_key in dfs else None
        mapping_key = keys_by_account.get(account_key)
        if not mapping_key:
            if str(account_key).startswith("__"):
                continue                      # an internal entry of the results (__run_health__), never an account
            # Commentary the agent wrote and a person may have paid for, dropped with no trace: say it, and say what was tried.
            logger.warning("Dropping %s from the deck: no mapping key (tried the tab name, the resolver's answer and the block title %r)",
                           account_key, _title_of(account_key))
            continue

        account_type = mappings[mapping_key].get("type")
        if account_type not in {"BS", "IS"}:
            continue

        if not keep_without_balance and not _has_significant_balance(financial_data):
            # Dropping an account here throws away commentary the AI pipeline
            # has already produced and been paid for, and it happens silently
            # -- the only trace was a smaller "IS items: N". Say which account
            # and on what evidence, so the next run answers "why is 投资收益
            # missing" instead of another round of guessing.
            _attrs = getattr(financial_data, "attrs", {}) or {}
            _any = _attrs.get("any_period_nonzero_by_description")
            logger.warning(
                "Dropping %s from the deck: no period carries a balance. "
                "any_period_nonzero_by_description=%s, stage=%s, columns=%s",
                mapping_key,
                dict(_any) if isinstance(_any, dict) else _any,
                _attrs.get("prompt_analysis_stage"),
                list(getattr(financial_data, "columns", [])) or None,
            )
            continue

        final_content = _extract_final_content(result)
        commentary_text = (
            str(final_content).strip()
            if final_content and str(final_content).strip()
            else f"[No content generated for {account_key}]"
        )

        clause_reviews: List[Dict[str, Any]] = []
        if isinstance(result, dict):
            validator_metadata = result.get("agent_4_validation") or {}
            if isinstance(validator_metadata, dict):
                raw_reviews = validator_metadata.get("clause_reviews") or []
                if isinstance(raw_reviews, list):
                    clause_reviews = [r for r in raw_reviews if isinstance(r, dict)]

        statement_order = bs_order if account_type == "BS" else is_order
        statement_display_names = bs_display_names if account_type == "BS" else is_display_names
        order = statement_order.get(mapping_key, statement_order.get(account_key, 9999))
        display_name = statement_display_names.get(mapping_key, account_key)

        display_name_zh = _find_chinese_display_name(mapping_key, display_name, mappings)
        # An English deck names an account in English even when its databook does not (2026-12-11): the Chinese wording stays in display_name_zh
        # for a Chinese deck, and display_name, which the English deck prints, becomes the account's English name.
        english_name = _find_english_display_name(mapping_key, display_name, mappings)
        if contains_chinese_text(str(display_name)) and not contains_chinese_text(str(english_name)):
            display_name = english_name

        sortable_items[account_type].append(
            (
                order,
                mappings[mapping_key].get("category", ""),
                mapping_key,
                {
                    "account_name": account_key,
                    "mapping_key": mapping_key,
                    "display_name": display_name,
                    "display_name_zh": display_name_zh,
                    "category": mappings[mapping_key].get("category", ""),
                    "financial_data": financial_data,
                    "commentary": commentary_text,
                    "clause_reviews": clause_reviews,
                    "summary": _extract_summary(final_content) if final_content else "",
                    # Predominantly-Chinese (>30%), not "contains any CJK
                    # character" -- this flag drives CJK-vs-Latin text
                    # WRAPPING/measurement throughout the packing pipeline
                    # (_calculate_content_lines, _calculate_max_lines_for_
                    # textbox's whole-statement is_chinese_any). An English
                    # commentary that merely names a Chinese counterparty/
                    # person (e.g. "...payable to the related party 维彧")
                    # is still fundamentally Latin-script prose; measuring
                    # it (and, via is_chinese_any, EVERY slot's capacity in
                    # the whole statement) with CJK line-height/spacing/
                    # wrap rules instead of Arial's produced a systematic
                    # believed-vs-actually-rendered fill gap.
                    "is_chinese": contains_predominantly_chinese_text(commentary_text),
                },
            )
        )

    for statement_type in ["BS", "IS"]:
        payloads[statement_type] = [
            item
            for _order, _category, _mapping_key, item in sorted(
                sortable_items[statement_type],
                key=lambda row: (row[0], row[1], row[2]),
            )
        ]
    one_heading_per_category(payloads["IS"])

    return payloads


def one_heading_per_category(items: List[Dict[str, Any]]) -> None:
    """An income statement's accounts stay in the order of the Financials sheet, and a category heading is printed once, as the left table does.

    The order of the sheet interleaves the two categories (营业收入, 营业成本, 税金, 其他利润, 销售费用, ..., 营业外收入, 营业外支出), and the commentary
    reprints a heading on every change of category, so a column read 费用 / 营业收入 / 费用 / 营业收入 / 费用 (2026-12-11, the owner: revenue and
    expense alternating is not acceptable; following the order of the Financials is). An account whose category was opened earlier joins the run
    it comes after. Changed here and not at the three places that print or count a heading, so the page plan and the render read one answer.
    A balance sheet is left alone: its Current and Non-current come twice, once for the assets and once for the liabilities, on purpose."""
    opened: set = set()
    running = ""
    for item in items:
        category = str(item.get("category") or "")
        if not category:
            continue
        if category in opened and category != running:
            item["category"] = running                    # the heading above it stays the one it is under
            continue
        opened.add(category)
        running = category
# --- end pptx/payloads.py ---
