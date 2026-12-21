"""The verifier's two-sided corpus: sentences it must refuse and sentences it must let through, one row each (2026-12-13). Free, synthetic books only.

    python ad-hoc/workbench/test_verifier_corpus.py

Why a table: the verifier was changed by four review rounds in a row (2026-12-09 to 12-11), each a batch of counterexamples, and each fix was a new test method in a
3,000-line file. A fix that refuses one more sentence is how a verifier drifts into refusing everything (the acceptance run that scored 11% precision), so the
sentences it must keep are as much a part of a row as the ones it must refuse. Here a row is one line, and a diff shows what was admitted or refused.

HOW TO ADD ONE. When a reviewer or a real deck shows a sentence the verifier gets wrong, add the row on the side it is wrong (`refused` or `verified`) AND a row
on the other side that looks like it (the right version of the sentence it wrongly refused, or the wrong one next to the one it wrongly passed). A row that
cannot say what its neighbour on the other side is has not been understood yet. Put the fixture in FIXTURES, the sentence's cites in CITES, and name the review
that found it in `source`. The older methods of test_claims.py stay where they are; this is where new ones go.

WHAT A ROW EXPECTS (`want`):
  verified(...)    the verdict is `verified`
  refused(c, ..)   the verdict is not `verified` and every code named is among the failed findings
  not_verified()   the verdict is not `verified`, for whatever reason (a figure that is no one's)
  clear_of(c, ..)  none of the codes is found, at any severity or beside the verdict (`structural`): the sentence is not what that rule is about
  flagged(c, ..)   every code named is among the `review` findings (marked for a person, not refused)
  noticed(c, ..)   the verdict is `verified` and every code named is recorded beside it (verdict["structural"]: R_PERIOD, R_LINE, SWAP_SURVIVES of the
                   third review, 2026-12-20): a wrong sentence the rules pass and the structural rules notice

A row may carry the second model's reading of its sentence (`reading=`, (written, cite spec, period words, line words) per figure): it is bound to the
sentence as the controller binds it (judgement_key, reading_basis), so the row says what the verifier does with that reading held.

`TwoSided` proves the table can fail on both sides: a verifier that lets everything through must fail every row that expects a refusal, and one that refuses
everything must fail every row that expects `verified`.
"""
from __future__ import annotations

import sys
import unittest
from collections import namedtuple
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(HERE))

from fdd_utils.ai import claims as cl  # noqa: E402
from test_claims import P1, P2, build, ref  # noqa: E402  (the fixture helpers only: no test class is taken over)
from fdd_utils.ai import bridge_contract as BC  # noqa: E402
from test_bridge_contract import bridge, interleaved_rows, row  # noqa: E402  (the QoE table of agent.nav_qoe, made by hand)

Case = namedtuple("Case", "id source fixture text cites periods want kind extra")


def case(id, source, fixture, text, cites, periods, want, kind="amount", **extra):
    return Case(id, source, fixture, text, cites, periods, want, kind, extra)


def verified():
    return ("verified", frozenset())


def not_verified():
    return ("not_verified", frozenset())


def refused(*codes):
    return ("refused", frozenset(codes))


def clear_of(*codes):
    return ("clear_of", frozenset(codes))


def flagged(*codes):
    return ("flagged", frozenset(codes))


def noticed(*codes):
    return ("noticed", frozenset(codes))


# ---------------------------------------------------------------------------------------------------------------- fixtures: a book each

P3 = ("2023-12-31", "2024-12-31", "2025-12-31")
T = "2026-03-31"


def _rows(*lines, total):
    return [(n, "detail", v) for n, v in lines] + [("Total", "total", total)]


def _with_moves(c):
    cl.standard_derived(c)
    return c


def _tax():
    q = ("2025-12-31", T)
    rows = [("房产税", "detail", {q[0]: 1066000, q[1]: 1066000}), ("应付土地使用税", "detail", {q[0]: 368000, q[1]: 368000}),
            ("印花税", "detail", {q[0]: 3000, q[1]: 3000}), ("Total", "total", {q[0]: 1437000, q[1]: 1437000})]
    return build(rows, periods=q, account="应交税费", sheet="Tax", notes=None)


def _cash(*lines, account="货币资金"):
    total = {P1: sum(v[P1] for _, v in lines), P2: sum(v[P2] for _, v in lines)}
    return build(_rows(*lines, total=total), notes=[], account=account, sheet="Cash")


def _loan(p1, p2, notes, line="中行"):
    return build([(line, "detail", {P1: p1, P2: p2}), ("Total", "total", {P1: p1, P2: p2})], notes=notes)


def _adj_en():
    rows = [("Bank loan", "detail", {P1: 199_862_079.55, P2: 198_870_238.82}), ("Management adjustment", "detail", {P1: -6_803_815.47, P2: -8_760_803.64}),
            ("Total", "total", {P1: 193_058_264.08, P2: 190_109_435.18})]
    return build(rows, notes=[], account="Long-term loans", sheet="LTL")


def _adj_cn():
    rows = [("中行", "detail", {P1: 199_862_079.55, P2: 198_870_238.82}), ("工行", "detail", {P1: 8_761_000, P2: 0}),
            ("管理层调整", "detail", {P1: -6_803_815.47, P2: -8_760_803.64}), ("Total", "total", {P1: 201_819_264, P2: 190_109_435.18})]
    return build(rows, notes=[], account="长期借款", sheet="LTL")


def _deficit(before, after):
    rows = [("未分配利润", "detail", {P1: before, P2: after}), ("Total", "total", {P1: before, P2: after})]
    return _with_moves(build(rows=rows, notes=[], account="未分配利润"))


def _admin_expenses():
    rows = [("坏账损失", "detail", {P1: -309000, P2: 1000000}), ("办公费", "detail", {P1: 0, P2: 1334000}), ("Total", "total", {P1: -309000, P2: 2334000})]
    return _with_moves(build(rows, statement="IS", periods=(P1, P2), account="管理费用", sheet="GA", notes=None))


def _revenue_three_years():
    rows = [("租金收入", "detail", {P3[0]: 25844700, P3[1]: 16552000, P3[2]: 19300000}), ("物业管理费收入", "detail", {P3[0]: 11076300, P3[1]: 7093600, P3[2]: 8492400}),
            ("Total", "total", {P3[0]: 36921000, P3[1]: 23645600, P3[2]: 27792400})]
    return _with_moves(build(rows, statement="IS", periods=P3, account="营业收入", sheet="Rev", notes=None))


def _qoe_with_a_named_total():
    rows = interleaved_rows()
    next(r for r in rows if r.label == "Total tax exposure").label = "税务风险合计"        # a row whose own name says 合计 (the real table has 成本费用截止性调整合计)
    return rows


def _nav_with_a_listed_premium_and_small_items():
    """The NAV's "other considerations" as the real page has them: a premium that adds, and items that take away, two of them far below 1% of the net assets."""
    rows = [row(4, "Net assets per management", (313468,)), row(5, "Adjustments", (None,), "header"), row(6, "Impairment of receivables", (-4118,)),
            row(7, "Cut-off of taxes", (-216,)), row(8, "Adjusted net assets", (309134,), "subtotal"), row(9, "Other considerations", (None,), "header"),
            row(10, "目标物业的溢价", (278278,)), row(11, "固定资产账面价值", (-0.116,)), row(12, "长期待摊费用", (-962,))]
    return BC.build_bridge_contract(bridge("NAV", rows=rows, periods={"D": "2025-07-31"}), "NAV")


def _nav_whose_lines_are_called_reductions():
    """The same NAV with the lines named as the real databook names them: 调减固定资产账面价值, 调减长期待摊费用 (the page's schedule draws "2. 调减固定资产账面价值")."""
    rows = [row(4, "Net assets per management", (313468,)), row(5, "Adjustments", (None,), "header"), row(6, "Impairment of receivables", (-4118,)),
            row(7, "Cut-off of taxes", (-216,)), row(8, "Adjusted net assets", (309134,), "subtotal"), row(9, "Other considerations", (None,), "header"),
            row(10, "目标物业的溢价", (278278,)), row(11, "调减固定资产账面价值", (-0.116,)), row(12, "调减长期待摊费用", (-962,))]
    return BC.build_bridge_contract(bridge("NAV", rows=rows, periods={"D": "2025-07-31"}), "NAV")


def _qoe_with_two_adjustments_of_one_size_and_opposite_signs():
    """The real QoE's: an impairment of 411.8万元 and the same sum added back, and a cut-off of 43.2万元, so that the amount alone does not say which line a word is on."""
    rows = [row(4, "报告EBITDA", (11117,)), row(5, "调整", (None,), "header"), row(6, "计提应收账款坏账减值", (-4118,)), row(7, "还原无法收回的租户租金及物管费", (4118,)),
            row(8, "税金及附加截止性调整及补计提", (432,)), row(9, "正常化调整后EBITDA", (11549,), "subtotal")]
    return BC.build_bridge_contract(bridge("QoE", rows=rows, periods={"D": "2025-07-31"}), "QoE")


def _qoe_with_a_wrong_ratio():
    rows = interleaved_rows()
    next(r for r in rows if r.label == "Normalised EBITDA margin").values = {"D": 0.2, "E": 0.129, "F": 0.118}     # the cell says 20.0%, the two rows it divides give 10.2%
    return rows


CASH_CN = (("银行存款", {P1: 4_000_000, P2: 4_570_000}), ("其他货币资金", {P1: 3_000_000, P2: 3_331_000}))
CASH_THREE = (("银行存款", {P1: 4_000_000, P2: 4_570_000}), ("其他货币资金", {P1: 3_000_000, P2: 3_000_000}), ("库存现金", {P1: 0, P2: 331_000}))

FIXTURES = {
    "qoe_ratios": lambda: BC.build_bridge_contract(bridge(rows=interleaved_rows()), "QoE"),
    "qoe_named_total": lambda: BC.build_bridge_contract(bridge(rows=_qoe_with_a_named_total()), "QoE"),
    "nav_listed": _nav_with_a_listed_premium_and_small_items,
    "nav_named_reductions": _nav_whose_lines_are_called_reductions,
    "qoe_opposite_twins": _qoe_with_two_adjustments_of_one_size_and_opposite_signs,
    "qoe_ratio_that_is_not_its_inputs": lambda: BC.build_bridge_contract(bridge(rows=_qoe_with_a_wrong_ratio()), "QoE"),
    "tax": _tax,
    "ar_policy_notes": lambda: build(notes=["房屋建筑物按直线法20年折旧，预计净残值率10%；土地使用权按直线法20年摊销，预计净残值率5.75%。", "本公司按预期信用损失模型计提坏账准备"]),
    "ar_plain": lambda: build(notes=[]),
    "ar_moves": lambda: _with_moves(build(notes=[])),
    "rev_two_years": lambda: build([("主营业务收入", "detail", {P1: 1_000_000, P2: 1_300_000}), ("Total", "total", {P1: 1_000_000, P2: 1_300_000})],
                                   notes=[], account="营业收入", statement="IS", sheet="Rev"),
    "cash_two": lambda: _cash(*CASH_CN),
    "cash_three": lambda: _cash(*CASH_THREE),
    "cash_english": lambda: _cash(("Deposits with banks", {P1: 4_000_000, P2: 4_570_000}), ("Other monetary funds", {P1: 3_000_000, P2: 3_331_000})),
    "cash_english_one_line": lambda: _cash(("Deposits with banks", {P1: 7_000_000, P2: 7_901_000}), ("Other monetary funds", {P1: 0, P2: 0})),
    "cash_english_other": lambda: _cash(("Deposits with banks", {P1: 4_000_000, P2: 4_570_000}), ("Other", {P1: 3_000_000, P2: 3_331_000})),
    "loan_yuan_note_in_million": lambda: _loan(199_862_079.55, 198_870_238.82, ["据管理层说明，累计借款205.88million，未还本金约198.87 million，但借款合同尚未提供。"], "中行某支行"),
    "loan_yuan_note_in_yuan": lambda: _loan(100, 198_870_238.82, ["累计借款198.87百万元，未还本金198.87百万元"]),
    "loan_dollar_note": lambda: _loan(100, 1_980_000, ["借款本金$1.98 million"], "借款"),
    "loan_yuan_in_the_other_year": lambda: _loan(198_870_238.82, 100, []),
    "loan_small": lambda: _loan(1_000_000, 1_300_000, [], "甲"),
    "adjustment_cn_line": lambda: build([("押金及保证金调整后余额", "detail", {P1: 0, P2: 800_000}), ("审计调整", "detail", {P1: 800_000, P2: 0}),
                                         ("其他", "detail", {P1: 4_000_000, P2: 4_780_000}), ("Total", "total", {P1: 4_800_000, P2: 5_580_000})],
                                        notes=[], account="其他应付款", sheet="OP"),
    "op_named_after_account": lambda: build([("其他应付款-押金", "detail", {P1: 600_000, P2: 700_000}), ("其他应付款-保证金", "detail", {P1: 400_000, P2: 300_000}),
                                             ("Total", "total", {P1: 1_000_000, P2: 1_000_000})], notes=[], account="其他应付款", sheet="OP"),
    "adjustment_english": _adj_en,
    "adjustment_cn": _adj_cn,
    "deficit_grows": lambda: _deficit(-63_621_000, -70_677_000),
    "deficit_shrinks": lambda: _deficit(-70_677_000, -63_621_000),
    "zero_to_deficit": lambda: _deficit(0, -5_000_000),
    "profit_to_deficit": lambda: _deficit(1_000_000, -5_000_000),
    "deficit_to_profit": lambda: _deficit(-10_000_000, 70_000_000),
    "deficit_both_years": lambda: _deficit(-7_131_000, -5_574_000),
    "admin_expenses": _admin_expenses,
    "revenue_three_years": _revenue_three_years,
}

# how a row names what its sentence cites: a period (the account's total then), (period, line), ("fact", period, line), ("note", i), ("move", from, to), "moves" (every movement derived) or "moves_total"
CITES_TOTAL = P2
TWO_TOTALS = (P1, P2, "moves_total")


def cites_of(c, spec):
    out = []
    for item in spec:
        if item == "moves":
            out += [d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT]
        elif item == "moves_total":
            out += [d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT and not d.get("line")]
        elif isinstance(item, tuple) and item[0] == "note":
            out.append(c.notes[item[1]]["ref"])
        elif isinstance(item, tuple) and item[0] == "move":                 # ("move", from, to): the change of the account total between two periods
            out.append(next(d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT and not d.get("line") and list(d["periods"]) == [item[1], item[2]]))
        elif isinstance(item, tuple) and item[0] == "ratio":                # ("ratio", period, the row's label): a ratio the table states
            out.append(next(d["ref"] for d in c.derived if d.get("kind") == cl.KIND_RATIO and d["period"] == item[1] and d["line"] == item[2]))
        elif isinstance(item, tuple) and item[0] == "fact":                 # ("fact", period, line): a fact of any role (a row under "other considerations" is no component)
            out.append(next(f["ref"] for f in c.facts if f["period"] == item[1] and f["line"] == item[2]))
        elif isinstance(item, tuple):
            out.append(ref(c, item[0], item[1]))
        else:
            out.append(ref(c, item))
    return out


# ---------------------------------------------------------------------------------------------------------------- the rows

R1207 = "app run 2026-12-07"
R59 = "review of 59763de 2026-12-11"
R1F = "review of 1f496ac 2026-12-11"
RE4 = "review of e41892f and the client deck 2026-12-11"
R1209 = "review of the company's run 2026-12-09"
R1210 = "reviews of 2026-12-10"

CASH2_CITES = (P2, (P2, "银行存款"), (P2, "其他货币资金"))
CASH3_CITES = (P2, (P2, "银行存款"), (P2, "其他货币资金"), (P2, "库存现金"))
ENGLISH_CITES = (P2, (P2, "Deposits with banks"), (P2, "Other monetary funds"))
HEAD = "2025年12月31日货币资金余额为790.1万元，"
ADJ_EN_CITES = ((P2, "Bank loan"), (P2, "Management adjustment"), P2)
DEF_CITES = (P1, P2, "moves")
DEF = "截至2025年12月31日，未分配利润为累计亏损{bal}万元，较上年末{word}705.6万元。"
GA = "2025年度管理费用为233.4万元，较上年增加264.3万元"
REV_CITES = (*P3, "moves_total")
REV_LAST_CITES = (*P3, ("move", P3[1], P3[2]))                      # the three years and the one change a sentence about 2025 over 2024 is about

QP23, QP24, QP25 = "2023-12-31", "2024-12-31", "2025-10-31"
MARGIN = "Normalised EBITDA margin"
R_PAGES = "company-machine run of the QoE and NAV pages held against the team's report, 2026-12-15"
R_RATIO = "review of 42dae4e (neon, 2026-12-14): the QoE page's EBITDA% rows"
M23, M24, M25 = ("ratio", QP23, MARGIN), ("ratio", QP24, MARGIN), ("ratio", QP25, MARGIN)
R_BAND_RATIO = "company-machine run of the QoE page, 2026-12-16: the band's margin sentence, periods listed first and the figures after 分别, was refused WRONG_PERIOD"
R3 = "third review of 7490578, 2026-12-20 (P0-1, P0-2, the structural rules of stage 0)"
R3F = "third feedback on 126e613, 2026-12-21"
CASES = [
    # a ratio the table states (agent.nav_qoe): its figure is the cell's, bound by its period; a wrong figure, a wrong period, a wrong direction and a ratio that is not its own inputs are refused
    case("ratio_stated_flat", R_RATIO, "qoe_ratios", "In FY2024 the normalised EBITDA margin was 12.9%.", (M24,), [QP24], verified()),
    case("ratio_two_periods_each_before_its_figure", R_RATIO, "qoe_ratios", "In FY2023 the normalised EBITDA margin was 10.2% and in FY2024 it was 12.9%.", (M23, M24), [QP23, QP24], verified()),
    case("ratio_in_chinese", R_RATIO, "qoe_ratios", "2024年度正常化EBITDA率为12.9%。", (M24,), [QP24], verified()),
    case("ratio_written_as_a_share_of_revenue", R_RATIO, "qoe_ratios", "In FY2024 normalised EBITDA was 12.9% of normalised revenue.", (M24,), [QP24], verified()),
    case("ratio_that_rose_with_the_two_periods_cited", R_RATIO, "qoe_ratios", "In FY2023 the normalised EBITDA margin was 10.2% and in FY2024 it rose to 12.9%.", (M23, M24), [QP23, QP24], verified()),
    case("ratio_up_in_points_english", R_RATIO, "qoe_ratios", "In FY2024 the normalised EBITDA margin was 12.9%, up 2.7 percentage points on FY2023.", (M23, M24), [QP23, QP24], verified()),
    case("ratio_up_in_points_chinese", R_RATIO, "qoe_ratios", "2024年度正常化EBITDA率为12.9%，较2023年度上升2.7个百分点。", (M23, M24), [QP23, QP24], verified()),
    case("ratio_a_wrong_figure", R_RATIO, "qoe_ratios", "In FY2024 the normalised EBITDA margin was 13.9%.", (M24,), [QP24], refused("PERCENT_UNMATCHED")),
    case("ratio_of_the_other_period", R_RATIO, "qoe_ratios", "In FY2023 the normalised EBITDA margin was 12.9%.", (M23, M24), [QP23, QP24], refused("WRONG_PERIOD")),
    case("ratio_that_rose_called_a_fall", R_RATIO, "qoe_ratios", "In FY2023 the normalised EBITDA margin was 10.2% and in FY2024 it fell to 12.9%.", (M23, M24), [QP23, QP24], refused("SIGN_ERROR")),
    case("ratio_up_in_points_that_is_not_the_difference", R_RATIO, "qoe_ratios", "In FY2024 the normalised EBITDA margin was 12.9%, up 3.7 percentage points on FY2023.", (M23, M24), [QP23, QP24], refused("PERCENT_UNMATCHED")),
    case("ratio_down_in_points_chinese_when_it_rose", R_RATIO, "qoe_ratios", "2024年度正常化EBITDA率为12.9%，较2023年度下降2.7个百分点。", (M23, M24), [QP23, QP24], refused("SIGN_ERROR")),
    case("ratio_a_rate_of_growth_is_not_a_ratio", R_RATIO, "qoe_ratios", "In FY2024 the normalised EBITDA margin grew 12.9%.", (M24,), [QP24], refused("DIRECTION_UNSUPPORTED")),
    case("ratio_cited_by_no_one", R_RATIO, "qoe_ratios", "In FY2024 the normalised EBITDA margin was 12.9%.", (QP24,), [QP24], refused("PERCENT_UNMATCHED")),
    case("ratio_the_table_does_not_make_from_its_rows", R_RATIO, "qoe_ratio_that_is_not_its_inputs", "In FY2023 the normalised EBITDA margin was 20.0%.", (M23,), [QP23], refused("DERIVED_NOT_VALID")),
    # "2023年度、2024年度及2025年10月，…率分别为A%、B%及C%": the n-th percentage after 分别 is the n-th period before it, as the n-th amount is; the percentages were read under the
    # last period named and every one refused. The same sentence with the figures the other way round is still refused.
    case("ratio_periods_listed_then_figures_after_fenbie_two_periods", R_BAND_RATIO, "qoe_ratios", "2023年度及2024年度，正常化EBITDA率分别为10.2%及12.9%。", (M23, M24), [QP23, QP24], verified()),
    case("ratio_periods_listed_then_figures_after_fenbie_three_periods", R_BAND_RATIO, "qoe_ratios", "2023年度、2024年度及2025年10月，正常化EBITDA率分别为10.2%、12.9%及11.8%。",
         (M23, M24, M25), [QP23, QP24, QP25], verified()),
    case("ratio_periods_listed_then_figures_after_fenbie_swapped", R_BAND_RATIO, "qoe_ratios", "2023年度及2024年度，正常化EBITDA率分别为12.9%及10.2%。", (M23, M24), [QP23, QP24], refused("WRONG_PERIOD")),
    case("ratio_periods_listed_then_figures_after_fenbie_one_figure_short", R_BAND_RATIO, "qoe_ratios", "2023年度、2024年度及2025年10月，正常化EBITDA率分别为10.2%及12.9%。",
         (M23, M24, M25), [QP23, QP24, QP25], refused("WRONG_PERIOD")),
    # a reason beyond the lines is a cause; the lines that make a balance up are not
    case("tax_lines_are_not_a_cause", R1207, "tax", "主要系应付房产税106.6万元及土地使用税36.8万元。", ((T, "房产税"), (T, "应付土地使用税")), [T], verified()),
    case("tax_a_reason_beyond_the_lines_is_a_cause", R1207, "tax", "主要系房产税106.6万元及土地使用税36.8万元未及时缴纳所致。", ((T, "房产税"), (T, "应付土地使用税")), [T], refused("CAUSE_UNSUPPORTED")),
    case("tax_a_figure_that_is_not_the_lines", R1207, "tax", "主要系房产税116.6万元及土地使用税36.8万元。", ((T, "房产税"), (T, "应付土地使用税")), [T], not_verified()),
    # a policy word is not a forecast; a forecast needs its note
    case("policy_residual_value_is_not_a_forecast", R59, "ar_policy_notes", "房屋建筑物按直线法20年折旧，预计净残值率10%。", (("note", 0),), [P2], clear_of("CAUSE_UNSUPPORTED"), "descriptive"),
    case("policy_credit_loss_model_is_not_a_forecast", R59, "ar_policy_notes", "本公司按预期信用损失模型计提坏账准备。", (("note", 1),), [P2], clear_of("CAUSE_UNSUPPORTED"), "descriptive"),
    case("a_forecast_nothing_cited_says", R59, "ar_policy_notes", "2025年12月31日应收账款余额为130.0万元，预计下季度收回。", (P2,), [P2], refused("CAUSE_UNSUPPORTED")),
    case("a_provision_account_is_not_a_forecast", R1F, "ar_plain", "2025年12月31日预计负债余额为120.0万元。", (P2,), [P2], clear_of("CAUSE_UNSUPPORTED")),
    # "all of it is one line" over a balance that is two
    case("all_is_one_line_when_it_is_two", R59, "cash_two", HEAD + "均为银行存款。", CASH2_CITES, [P2], refused("ALL_IS_ONE_LINE")),
    case("all_is_one_line_both_named", R59, "cash_two", HEAD + "均为银行存款及其他货币资金。", CASH2_CITES, [P2], verified()),
    case("mostly_one_line_is_not_all", R59, "cash_two", HEAD + "主要为银行存款。", CASH2_CITES, [P2], verified()),
    case("all_is_one_line_after_a_change", RE4, "cash_two", HEAD + "较上年末增加90.1万元，均为银行存款。", CASH2_CITES, [P2], refused("ALL_IS_ONE_LINE")),
    case("all_is_one_line_three_lines_named", R1F, "cash_three", HEAD + "均为银行存款、其他货币资金及库存现金。", CASH3_CITES, [P2], clear_of("ALL_IS_ONE_LINE")),
    case("all_is_one_line_rest_is_the_object", R1F, "cash_three", HEAD + "其中银行存款457.0万元，其余333.1万元均为其他货币资金。", CASH3_CITES, [P2], clear_of("ALL_IS_ONE_LINE")),
    case("all_is_one_line_a_part_of_it", R1F, "cash_three", HEAD + "其中活期部分均为银行存款对应的协定存款。", CASH3_CITES, [P2], clear_of("ALL_IS_ONE_LINE")),
    case("all_is_one_line_another_year", R1F, "cash_three", "2025年12月31日货币资金余额为790.1万元（含其他货币资金300.0万元），上年末货币资金700.0万元均为银行存款。", CASH3_CITES, [P2], clear_of("ALL_IS_ONE_LINE")),
    case("all_is_one_line_two_of_three_named", R1F, "cash_three", HEAD + "均为银行存款、库存现金。", CASH3_CITES, [P2], refused("ALL_IS_ONE_LINE")),
    case("all_is_one_line_english_tab_wrong", RE4, "cash_english", HEAD + "均为银行存款。", ENGLISH_CITES, [P2], refused("ALL_IS_ONE_LINE")),
    case("all_is_one_line_english_tab_both_named", RE4, "cash_english", HEAD + "均为银行存款及其他货币资金。", ENGLISH_CITES, [P2], clear_of("ALL_IS_ONE_LINE")),
    case("all_is_one_line_english_tab_it_is_all_deposits", RE4, "cash_english_one_line", HEAD + "均为银行存款。", (P2, (P2, "Deposits with banks")), [P2], clear_of("ALL_IS_ONE_LINE")),
    case("all_is_one_line_a_short_glossary_word_names_no_line", RE4, "cash_english_other", HEAD + "均为其他货币资金。", (P2,), [P2], clear_of("ALL_IS_ONE_LINE")),
    # dollars written over a book held in yuan
    case("dollars_over_a_book_in_yuan", R59, "loan_yuan_note_in_million", "2025年12月31日，累计借款205.88百万美元，未还本金约198.87百万美元。", (("note", 0), P2), [P2], refused("CURRENCY_MISMATCH")),
    case("the_same_sentence_in_yuan", R59, "loan_yuan_note_in_million", "2025年12月31日，累计借款205.88百万元，未还本金约198.87百万元。", (("note", 0), P2), [P2], verified()),
    case("a_dollar_figure_the_book_does_not_hold", R59, "loan_small", "2025年12月31日，另有美元借款150.0万美元。", (P2,), [P2], clear_of("CURRENCY_MISMATCH")),
    case("a_bare_dollar_sign_in_the_note_is_dollars", R1F, "loan_dollar_note", "2025年12月31日，借款本金USD1.98 million。", (("note", 0),), [P2], clear_of("CURRENCY_MISMATCH")),
    case("a_note_that_says_yuan_and_a_sentence_in_dollars", R1F, "loan_yuan_note_in_yuan", "2025年12月31日，累计借款198.87百万美元。", (("note", 0), P2), [P2], refused("CURRENCY_MISMATCH")),
    case("the_yuan_figure_sits_in_another_year", R1F, "loan_yuan_in_the_other_year", "2025年12月31日，借款本金198.87百万美元。", (P2,), [P2], clear_of("CURRENCY_MISMATCH")),
    # an adjustment line quoted as the balance
    case("an_adjusted_balance_line_is_the_balance", R59, "adjustment_cn_line", "2025年12月31日，押金及保证金调整后余额为80.0万元。", ((P2, "押金及保证金调整后余额"),), [P2], verified()),
    case("an_adjustment_quoted_as_the_balance", R59, "adjustment_english", "At 31 December 2025, the adjusted balance of long-term loans was negative CNY8.76 million.", ADJ_EN_CITES, [P2], flagged("ADJUSTMENT_AS_BALANCE")),
    case("an_adjustment_called_an_adjustment", R59, "adjustment_english", "At 31 December 2025, the management adjustment was negative CNY8.76 million.", ADJ_EN_CITES, [P2], clear_of("ADJUSTMENT_AS_BALANCE")),
    case("the_adjusted_balance_is_the_first_figure", R1F, "adjustment_english", "At 31 December 2025, the adjusted balance of CNY190 million included an adjustment of negative CNY8.76 million.", ADJ_EN_CITES, [P2], clear_of("ADJUSTMENT_AS_BALANCE")),
    case("a_line_of_another_year_excuses_nothing", R1F, "adjustment_cn", "2025年12月31日，对中行的借款1.99亿元，管理层调整后余额为负876.1万元。", ((P2, "中行"), (P2, "管理层调整"), P2), [P2], flagged("ADJUSTMENT_AS_BALANCE")),
    # 扩大 / 收窄 of a deficit follow the figures
    case("a_deficit_that_grows_is_kuoda", R1209, "deficit_grows", DEF.format(bal="7,067.7", word="扩大"), DEF_CITES, [P1, P2], verified(), "movement"),
    case("a_deficit_that_grows_is_not_shouzhai", R1209, "deficit_grows", DEF.format(bal="7,067.7", word="收窄"), DEF_CITES, [P1, P2], refused("SIGN_ERROR"), "movement"),
    case("a_deficit_that_shrinks_is_shouzhai", R1209, "deficit_shrinks", DEF.format(bal="6,362.1", word="收窄"), DEF_CITES, [P1, P2], verified(), "movement"),
    case("a_deficit_that_shrinks_is_not_kuoda", R1209, "deficit_shrinks", DEF.format(bal="6,362.1", word="扩大"), DEF_CITES, [P1, P2], refused("SIGN_ERROR"), "movement"),
    case("a_balance_that_turns_negative_grew_a_deficit", R1210, "zero_to_deficit", "未分配利润转为累计亏损，亏损扩大500.0万元。", DEF_CITES, [P1, P2], clear_of("SIGN_ERROR"), "movement"),
    case("a_balance_that_turns_negative_did_not_narrow", R1210, "zero_to_deficit", "未分配利润转为累计亏损，亏损收窄500.0万元。", DEF_CITES, [P1, P2], refused("SIGN_ERROR"), "movement"),
    case("a_profit_that_turns_into_a_deficit_grew_it", R1210, "profit_to_deficit", "未分配利润转为累计亏损，亏损扩大400.0万元。", DEF_CITES, [P1, P2], clear_of("SIGN_ERROR"), "movement"),
    case("a_profit_that_turns_into_a_deficit_did_not_narrow", R1210, "profit_to_deficit", "未分配利润转为累计亏损，亏损收窄400.0万元。", DEF_CITES, [P1, P2], refused("SIGN_ERROR"), "movement"),
    case("a_deficit_that_turns_into_a_profit_narrowed", R1210, "deficit_to_profit", "未分配利润转为累计亏损，亏损收窄1,000.0万元。", DEF_CITES, [P1, P2], clear_of("SIGN_ERROR"), "movement"),
    case("a_word_about_the_business_is_not_about_the_account", R1210, "deficit_both_years", "随着二期业务规模扩大，未分配利润为-557.4万元（上年末为-713.1万元）。", DEF_CITES, [P1, P2], clear_of("SIGN_ERROR"), "movement"),
    # 上年 is the year before; a figure that is neither year is no one's
    case("last_year_in_a_bracket_is_the_year_before", R1210, "admin_expenses", GA + "（上年为负30.9万元）。", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("last_year_after_a_comma_is_the_year_before", R1210, "admin_expenses", GA + "，上年为负30.9万元。", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("last_year_a_figure_that_is_neither_year", R1210, "admin_expenses", GA + "（上年为负50.0万元）。", TWO_TOTALS, [P1, P2], not_verified(), "movement"),
    # three years: each word is read against the movement of the years its clause writes
    case("a_fall_and_a_rise_over_three_years", R1207, "revenue_three_years", "2024年度营业收入2,364.6万元，较2023年度3,692.1万元下降35.96%；2025年度回升至2,779.2万元，增长17.54%。", REV_CITES, list(P3), verified(), "movement"),
    case("a_fall_written_as_a_rise", R1207, "revenue_three_years", "2024年度营业收入2,364.6万元，较2023年度3,692.1万元上升35.96%。", REV_CITES, list(P3), refused("SIGN_ERROR"), "movement"),
    case("a_rise_written_as_a_fall_in_the_next_year", R1207, "revenue_three_years", "2025年度营业收入2,779.2万元，较2024年度下降17.54%。", REV_CITES, list(P3), refused("SIGN_ERROR"), "movement"),
    # the QoE/NAV pages' adjustment lines (company machine, 2026-12-15, neon read the result against the team's report: three of the sentences the writer wrote for the
    # core of the page were left out). A 合计 that is part of a row's own name names that row; a bare 合计 is the sum of what is before it.
    case("a_row_called_total_after_other_amounts", R_PAGES, "qoe_named_total", "2024年度报告EBITDA为120.0万元，增值税6.0万元，税务风险合计8.5万元。",
         (("fact", QP24, "Reported EBITDA"), ("fact", QP24, "增值税"), ("fact", QP24, "税务风险合计")), [QP24], verified()),
    case("a_row_called_total_after_its_own_parts", R_PAGES, "qoe_named_total", "2024年度增值税6.0万元，企业所得税2.5万元，税务风险合计8.5万元。",
         (("fact", QP24, "增值税"), ("fact", QP24, "企业所得税"), ("fact", QP24, "税务风险合计")), [QP24], verified()),
    case("a_row_called_total_with_another_amount", R_PAGES, "qoe_named_total", "2024年度报告EBITDA为120.0万元，增值税6.0万元，税务风险合计9.0万元。",
         (("fact", QP24, "Reported EBITDA"), ("fact", QP24, "增值税"), ("fact", QP24, "税务风险合计")), [QP24], refused("SUM_STATED")),
    case("a_bare_total_of_amounts_that_do_not_make_it", R_PAGES, "qoe_named_total", "2024年度报告EBITDA为120.0万元，增值税6.0万元，合计8.5万元。",
         (("fact", QP24, "Reported EBITDA"), ("fact", QP24, "增值税"), ("fact", QP24, "税务风险合计")), [QP24], refused("SUM_STATED")),
    case("a_bare_total_that_is_wrong", R_PAGES, "qoe_named_total", "2024年度增值税6.0万元，企业所得税2.5万元，合计9.5万元。",
         (("fact", QP24, "增值税"), ("fact", QP24, "企业所得税"), ("fact", QP24, "税务风险合计")), [QP24], refused("SUM_STATED")),
    # the direction of an adjustment is its sign in the table: lines that all fell are 调减, lines that all rose are 调增, lines of both signs back neither word
    case("adjustments_that_all_fell_called_a_reduction", R_PAGES, "qoe_ratios", "2023年度Impairment of receivables 4.0万元，Cut-off accruals 5.0万元，均为调减项。",
         (("fact", QP23, "Impairment of receivables"), ("fact", QP23, "Cut-off accruals")), [QP23], verified()),
    case("adjustments_that_all_fell_called_an_addition", R_PAGES, "qoe_ratios", "2023年度Impairment of receivables 4.0万元，Cut-off accruals 5.0万元，均为调增项。",
         (("fact", QP23, "Impairment of receivables"), ("fact", QP23, "Cut-off accruals")), [QP23], refused("SIGN_ERROR")),
    case("adjustments_that_all_rose_called_an_addition", R_PAGES, "qoe_ratios", "2024年度Impairment of receivables 1.0万元，Cut-off accruals 2.0万元，均为调增项。",
         (("fact", QP24, "Impairment of receivables"), ("fact", QP24, "Cut-off accruals")), [QP24], verified()),
    case("adjustments_that_all_rose_called_a_reduction", R_PAGES, "qoe_ratios", "2024年度Impairment of receivables 1.0万元，Cut-off accruals 2.0万元，均为调减项。",
         (("fact", QP24, "Impairment of receivables"), ("fact", QP24, "Cut-off accruals")), [QP24], refused("SIGN_ERROR")),
    case("adjustments_of_both_signs_called_a_reduction", R_PAGES, "qoe_ratios", "2024年度Impairment of receivables 1.0万元，Other accounting adjustment 0.5万元，均为调减项。",
         (("fact", QP24, "Impairment of receivables"), ("fact", QP24, "Other accounting adjustment")), [QP24], refused("DIRECTION_UNSUPPORTED")),
    # a sentence of both signs is backed word by word (cfd4a05, 2026-12-15: the page's considerations sentence refused in four of five runs, the QoE adjustments in one, all right):
    # each 调增/调减 on the line it names, whose own figure has that sign; one word that does not fit and the whole sentence is checked as before
    case("each_direction_word_on_a_line_of_its_sign_in_the_considerations", R_PAGES, "nav_listed",
         "截至2025年7月31日，表末“其他考虑事项”列示目标物业的溢价27,827.8万元，调减固定资产账面价值116元、调减长期待摊费用96.2万元，不计入合计。",
         (("fact", "2025-07-31", "目标物业的溢价"), ("fact", "2025-07-31", "固定资产账面价值"), ("fact", "2025-07-31", "长期待摊费用")), ["2025-07-31"], verified()),
    case("a_reduction_word_on_a_line_that_adds", R_PAGES, "nav_listed", "截至2025年7月31日，表末“其他考虑事项”列示调减目标物业的溢价27,827.8万元。",
         (("fact", "2025-07-31", "目标物业的溢价"),), ["2025-07-31"], refused("DIRECTION_UNSUPPORTED")),
    case("an_addition_word_on_a_line_that_takes_away", R_PAGES, "nav_listed", "截至2025年7月31日，表末“其他考虑事项”列示调增固定资产账面价值116元。",
         (("fact", "2025-07-31", "固定资产账面价值"),), ["2025-07-31"], refused("DIRECTION_UNSUPPORTED")),
    case("one_word_right_and_one_wrong_backs_neither", R_PAGES, "nav_listed", "截至2025年7月31日，表末“其他考虑事项”列示调减固定资产账面价值116元、调增长期待摊费用96.2万元。",
         (("fact", "2025-07-31", "固定资产账面价值"), ("fact", "2025-07-31", "长期待摊费用")), ["2025-07-31"], refused("DIRECTION_UNSUPPORTED")),
    case("a_reduction_word_with_no_line_named", R_PAGES, "nav_listed", "截至2025年7月31日，表末“其他考虑事项”列示的项目中，调减116元。",
         (("fact", "2025-07-31", "固定资产账面价值"),), ["2025-07-31"], refused("DIRECTION_UNSUPPORTED")),
    # the lines are CALLED 调减固定资产账面价值 and 调减长期待摊费用: a sentence that only lists them by name (the NAV band's third sentence, refused DIRECTION_UNSUPPORTED on the
    # company machine, 2026-12-15, and left out of the page) says no direction; a word that is not the start of a line's own name is a claim and is checked as before
    case("lines_listed_by_names_that_begin_with_a_direction_word", R_PAGES, "nav_named_reductions",
         "截至2025年7月31日，表末“其他考虑事项”包括目标物业的溢价、调减固定资产账面价值、调减长期待摊费用。",
         (("fact", "2025-07-31", "目标物业的溢价"), ("fact", "2025-07-31", "调减固定资产账面价值"), ("fact", "2025-07-31", "调减长期待摊费用")), ["2025-07-31"], verified()),
    case("a_name_whose_direction_word_is_the_other_one", R_PAGES, "nav_named_reductions",
         "截至2025年7月31日，表末“其他考虑事项”包括目标物业的溢价、调增固定资产账面价值、调减长期待摊费用。",
         (("fact", "2025-07-31", "目标物业的溢价"), ("fact", "2025-07-31", "调减固定资产账面价值"), ("fact", "2025-07-31", "调减长期待摊费用")), ["2025-07-31"], refused("DIRECTION_UNSUPPORTED")),
    case("adjustments_of_both_signs_each_word_on_its_line", R_PAGES, "qoe_ratios",
         "2024年度调增Impairment of receivables 1.0万元，调增Cut-off accruals 2.0万元，调减Other accounting adjustment 0.5万元。",
         (("fact", QP24, "Impairment of receivables"), ("fact", QP24, "Cut-off accruals"), ("fact", QP24, "Other accounting adjustment")), [QP24], verified()),
    case("adjustments_of_both_signs_the_words_swapped", R_PAGES, "qoe_ratios", "2024年度调减Impairment of receivables 1.0万元，调增Other accounting adjustment 0.5万元。",
         (("fact", QP24, "Impairment of receivables"), ("fact", QP24, "Other accounting adjustment")), [QP24], refused("DIRECTION_UNSUPPORTED")),
    case("an_impairment_and_its_reversal_of_one_size_each_word_on_its_line", R_PAGES, "qoe_opposite_twins",
         "2025年1-7月，其中调增税金及附加截止性调整及补计提43.2万元，调增还原无法收回的租户租金及物管费411.8万元，调减计提应收账款坏账减值411.8万元。",
         (("fact", "2025-07-31", "税金及附加截止性调整及补计提"), ("fact", "2025-07-31", "还原无法收回的租户租金及物管费"), ("fact", "2025-07-31", "计提应收账款坏账减值")),
         ["2025-07-31"], verified()),
    case("an_impairment_and_its_reversal_with_the_words_swapped", R_PAGES, "qoe_opposite_twins",
         "2025年1-7月，其中调增税金及附加截止性调整及补计提43.2万元，调减还原无法收回的租户租金及物管费411.8万元，调增计提应收账款坏账减值411.8万元。",
         (("fact", "2025-07-31", "税金及附加截止性调整及补计提"), ("fact", "2025-07-31", "还原无法收回的租户租金及物管费"), ("fact", "2025-07-31", "计提应收账款坏账减值")),
         ["2025-07-31"], refused("DIRECTION_UNSUPPORTED")),
    # -- a reading chooses only among the periods the rules admit at the figure, its line words are a line's name; the structural rules beside the verdict --
    case("a_reading_of_a_maturity_date_written_in_a_bracket", R3, "ar_plain", "2024年末应收账款余额（到期日为2025年12月31日）为130.0万元", (P2,), [P1, P2],
         refused("WRONG_PERIOD"), reading=(("130.0万元", P2, "2025年12月31日", ""),)),
    case("a_reading_of_one_character_of_a_lines_name", R3, "ar_plain", "经甲方确认，2025年末乙公司余额70万元", ((P2, "甲公司"), (P2, "乙公司")), [P2],
         refused("WRONG_LINE"), reading=(("70万元", (P2, "甲公司"), "2025年末", "甲"),)),
    case("a_maturity_date_that_is_the_balances_own_period", R3, "ar_plain", "2025年末应收账款余额（到期日为2025年12月31日）为130.0万元", (P2,), [P1, P2],
         verified()),
    case("a_period_named_that_nothing_cited_is_of", R3, "ar_plain", "2024年末应收账款余额，与2025年末相同，为130.0万元", (P2,), [P1, P2], noticed("R_PERIOD")),
    case("each_period_named_is_a_cited_facts", R3, "ar_plain", "2024年末应收账款余额100.0万元，2025年末为130.0万元", (P1, P2), [P1, P2],
         clear_of("R_PERIOD", "R_LINE", "SWAP_SURVIVES")),
    case("a_lines_figure_after_another_lines_name", R3, "ar_plain", "2025年末，除甲公司外，乙公司余额为70万元", ((P2, "甲公司"), (P2, "乙公司")), [P1, P2],
         noticed("R_LINE")),
    case("a_lines_figure_after_its_own_name_past_another", R3, "ar_plain", "2025年末，除甲公司外，乙公司余额为30万元", ((P2, "甲公司"), (P2, "乙公司")), [P1, P2],
         clear_of("R_LINE")),
    case("two_lines_of_a_list_exchanged", R3, "ar_plain", "2025年末甲公司及乙公司余额分别为30万元及70万元", ((P2, "甲公司"), (P2, "乙公司")), [P1, P2],
         noticed("R_LINE"), kind="composition"),
    case("a_list_in_its_own_order", R3, "ar_plain", "2025年末甲公司及乙公司余额分别为70万元及30万元", ((P2, "甲公司"), (P2, "乙公司")), [P1, P2],
         clear_of("R_LINE", "SWAP_SURVIVES"), kind="composition"),
    case("a_balance_and_its_change_exchanged", R3, "ar_plain", "2025年末余额30.0万元，较2024年末增加130.0万元", (P2, P1), [P1, P2], noticed("SWAP_SURVIVES"),
         kind="movement"),
    # a line named after the account is known by its last part (其他应付款-押金 is 押金): the rules skipped such lines until stage 1a
    case("a_figure_under_the_short_name_of_a_line_named_after_the_account", R3, "op_named_after_account", "2025年末，除押金外，保证金余额为70万元",
         ((P2, "其他应付款-押金"), (P2, "其他应付款-保证金")), [P1, P2], noticed("R_LINE")),
    case("a_figure_under_its_own_short_name_past_another", R3, "op_named_after_account", "2025年末，除押金外，保证金余额为30万元",
         ((P2, "其他应付款-押金"), (P2, "其他应付款-保证金")), [P1, P2], clear_of("R_LINE")),
    # -- the third feedback on 126e613 (2026-12-21). T3: a nil is a figure like any other; until now "0元" was read only to count a 分别 series, so a sentence that says
    #    a balance is 0元 over a balance that is 30万 passed
    case("a_nil_balance_stated_for_a_line_that_holds_30", R3F, "ar_plain", "2025年末丙公司余额为0元", ((P2, "丙公司"),), [P2], refused("AMOUNT_ELSEWHERE")),
    case("a_nil_total_stated_for_a_balance_that_holds_130", R3F, "ar_plain", "2025年末应收账款余额为0元", (P2,), [P2], refused("AMOUNT_ELSEWHERE")),
    case("two_nils_for_a_line_that_was_nil_once", R3F, "ar_plain", "2024年末及2025年末丙公司余额分别为0元及0元", ((P1, "丙公司"), (P2, "丙公司")), [P1, P2],
         refused("WRONG_PERIOD")),
    case("a_nil_balance_the_line_holds", R3F, "ar_plain", "2024年末丙公司余额为0元", ((P1, "丙公司"),), [P1], verified()),
    case("a_nil_then_30_in_a_series_in_its_order", R3F, "ar_plain", "2024年末及2025年末丙公司余额分别为0元及30万元", ((P1, "丙公司"), (P2, "丙公司")), [P1, P2], verified()),
    case("30_then_a_nil_in_a_series_out_of_its_order", R3F, "ar_plain", "2024年末及2025年末丙公司余额分别为30万元及0元", ((P1, "丙公司"), (P2, "丙公司")), [P1, P2],
         refused("WRONG_PERIOD")),
    case("a_price_per_area_of_nil_is_no_amount", R3F, "ar_plain", "2025年末丙公司余额为30万元，免租面积的单价为0元/平方米", ((P2, "丙公司"),), [P2], verified()),
    # T4 and T5: a change is the movement that starts where 较 puts its base and ends in the period the sentence writes it under. Until now the movement matched when the
    # sentence named either of its two ends, so 较2025年末增加 held for the change from 2024 to 2025 (a sentence that says the balance grew from where it stands)
    case("a_change_from_the_period_it_ends_in", R3F, "ar_moves", "2025年末应收账款余额130.0万元，较2025年末增加30.0万元", TWO_TOTALS, [P1, P2], refused("WRONG_PERIOD"), "movement"),
    case("a_change_from_the_period_after_its_own_balance", R3F, "ar_moves", "2024年末应收账款余额100.0万元，较2025年末增加30.0万元", TWO_TOTALS, [P1, P2],
         refused("WRONG_PERIOD"), "movement"),
    case("a_change_from_a_year_that_is_neither_end", R3F, "revenue_three_years", "2025年度营业收入2,779.2万元，较2023年度增加414.7万元。", REV_LAST_CITES, list(P3),
         refused("WRONG_PERIOD"), "movement"),
    case("a_change_from_the_period_it_ends_in_with_no_movement_cited", R3F, "ar_plain", "2025年末应收账款余额130.0万元，较2025年末增加30.0万元", (P1, P2), [P1, P2],
         refused("WRONG_PERIOD"), "movement"),
    case("a_reading_of_a_change_from_the_period_it_ends_in", R3F, "ar_moves", "2025年末应收账款余额130.0万元，较2025年末增加30.0万元", TWO_TOTALS, [P1, P2],
         refused("WRONG_PERIOD"), "movement", reading=(("130.0万元", P2, "2025年末", ""), ("30.0万元", "moves_total", "2025年末", ""))),
    case("a_change_from_the_period_it_starts_in", R3F, "ar_moves", "2025年末应收账款余额130.0万元，较2024年末增加30.0万元", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("a_change_from_the_year_it_starts_in", R3F, "revenue_three_years", "2025年度营业收入2,779.2万元，较2024年度增加414.7万元。", REV_LAST_CITES, list(P3), verified(), "movement"),
    case("a_change_from_a_period_with_its_amount_between", R3F, "ar_moves", "2025年末应收账款余额130.0万元，较2024年末的100.0万元增加30.0万元", TWO_TOTALS, [P1, P2],
         verified(), "movement"),
    case("a_change_after_the_balance_of_its_start", R3F, "ar_moves", "2024年末应收账款余额100.0万元，之后增加30.0万元", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("a_change_between_two_periods_written_as_a_range", R3F, "ar_moves", "2024年末至2025年末应收账款余额增加30.0万元", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("a_change_written_under_the_period_it_ends_in", R3F, "ar_moves", "2025年末应收账款余额增加30.0万元", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("a_change_from_last_year_names_no_period", R3F, "ar_moves", "2025年末应收账款余额130.0万元，较上年末增加30.0万元", TWO_TOTALS, [P1, P2], verified(), "movement"),
    # the rows that kept T5's `end` rule out of the verifier (see _verify_claim, "NOT DONE, T5"): each is right, each is a change written from the period it starts in, and each
    # was refused by that rule
    case("a_change_since_a_period_written_with_yilai", R3F, "ar_moves", "应收账款余额自2024年末以来增加30.0万元", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("a_change_since_a_period_written_with_qi", R3F, "ar_moves", "应收账款余额自2024年末起增加30.0万元", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("a_change_written_as_compared_with_a_period", R3F, "ar_moves", "2025年末应收账款余额130.0万元，与2024年末相比增加30.0万元", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("an_english_change_from_the_period_it_starts_in", R3F, "ar_moves", "This was an increase of CNY0.3 million from 31 December 2024.", TWO_TOTALS, [P1, P2], verified(),
         "movement"),
    # T6, the waiver of 至 and 达: the amount after one is the later period's only when another amount stands between the period and it (由2024年末的100万元增至130万元). It was
    # the later period's whenever the word was there, so the 2025 balance written under 2024年末 passed with 达
    case("a_later_balance_written_after_da_under_the_earlier_period", R3F, "ar_plain", "2024年末应收账款余额达130.0万元", (P2,), [P1, P2], refused("WRONG_PERIOD")),
    case("a_later_balance_written_after_zengzhi_under_the_earlier_period", R3F, "ar_plain", "2024年末应收账款余额增至130.0万元", (P1, P2), [P1, P2], refused("WRONG_PERIOD")),
    case("a_later_balance_written_after_dadao_and_a_comma_under_the_earlier_period", R3F, "ar_plain", "2024年末，应收账款余额达到130.0万元", (P2,), [P1, P2], refused("WRONG_PERIOD")),
    case("a_rise_from_the_earlier_balance_to_the_later", R3F, "ar_plain", "应收账款余额由2024年末的100.0万元增至130.0万元", (P1, P2), [P1, P2], verified()),
    case("a_rise_from_the_earlier_balance_to_the_later_each_under_its_period", R3F, "ar_plain", "应收账款余额自2024年末的100.0万元增长至2025年末的130.0万元", (P1, P2), [P1, P2],
         verified()),
    case("an_earlier_balance_then_the_later_after_zhi", R3F, "ar_plain", "2024年末应收账款余额100.0万元，至2025年末达130.0万元", (P1, P2), [P1, P2], verified()),
    case("a_balance_after_da_under_its_own_period", R3F, "ar_plain", "2025年末应收账款余额达130.0万元", (P2,), [P1, P2], verified()),
    case("a_balance_after_zengzhang_zhi_in_a_range_of_periods", R3F, "ar_plain", "2024年末至2025年末，应收账款余额增长至130.0万元", (P1, P2), [P1, P2], verified()),
    case("a_rise_from_a_balance_written_after_jiao", R3F, "ar_plain", "较2024年末的100.0万元增至130.0万元", (P1, P2), [P1, P2], verified()),
    case("a_rise_by_30_from_the_earlier_balance_to_the_later", R3F, "ar_moves", "应收账款余额由2024年末的100.0万元增长30.0万元至130.0万元", TWO_TOTALS, [P1, P2], verified(),
         "movement"),
    case("an_income_statement_rise_from_year_to_year", R3F, "rev_two_years", "营业收入由2024年度的100.0万元增至2025年度的130.0万元", (P1, P2), [P1, P2], verified()),
    case("an_income_statement_rise_from_the_earlier_year_to_the_later", R3F, "rev_two_years", "营业收入由2024年度的100.0万元增至130.0万元", (P1, P2), [P1, P2], verified()),
    case("an_income_statement_year_after_da", R3F, "rev_two_years", "2025年度营业收入达130.0万元", (P2,), [P1, P2], verified()),
    # T6, a period alone in a bracket before the amount, after another period of the account written in the clause, is two periods for the one amount: the rules hold such a
    # sentence for a person (PERIOD_UNBOUND), and a reading does not choose between them
    case("a_period_alone_in_a_bracket_after_another_period", R3F, "ar_plain", "2024年末应收账款余额（2025年12月31日）为130.0万元", (P2,), [P1, P2], flagged("PERIOD_UNBOUND")),
    case("a_year_end_alone_in_a_bracket_after_another_period", R3F, "ar_plain", "2024年末应收账款余额（2025年末）为130.0万元", (P2,), [P1, P2], flagged("PERIOD_UNBOUND")),
    case("a_reading_of_a_period_alone_in_a_bracket_after_another_period", R3F, "ar_plain", "2024年末应收账款余额（2025年12月31日）为130.0万元", (P2,), [P1, P2],
         flagged("PERIOD_UNBOUND"), reading=(("130.0万元", P2, "2025年12月31日", ""),)),
    case("the_same_period_in_a_bracket_after_it", R3F, "ar_plain", "2025年末应收账款余额（2025年12月31日）为130.0万元", (P2,), [P1, P2], verified()),
    case("a_period_in_a_bracket_with_no_other_before_it", R3F, "ar_plain", "应收账款余额（2025年12月31日）为130.0万元", (P2,), [P1, P2], verified()),
    case("a_period_in_a_bracket_after_the_amount_it_names", R3F, "ar_plain", "2025年末应收账款余额130.0万元（2025年12月31日）", (P2,), [P1, P2], verified()),
    case("an_earlier_balance_in_a_bracket_after_the_amount", R3F, "ar_plain", "2025年末应收账款余额为130.0万元（2024年末：100.0万元）", (P2, P1), [P1, P2], verified()),
    case("an_earlier_balance_with_its_amount_in_a_bracket_before_the_amount", R3F, "ar_plain", "2025年末应收账款余额（2024年末：100.0万元）为130.0万元", (P2, P1), [P1, P2], verified()),
    case("the_base_of_a_change_in_a_bracket", R3F, "ar_moves", "2025年末应收账款余额（较2024年末）增加30.0万元", TWO_TOTALS, [P1, P2], verified(), "movement"),
    case("the_same_balance_date_written_twice_before_the_amount", R3F, "ar_plain", "2025年12月31日（2025年末）应收账款余额为130.0万元", (P2,), [P1, P2], verified()),
    case("a_date_explained_in_a_bracket", R3F, "ar_plain", "2025年末（即2025年12月31日）应收账款余额为130.0万元", (P2,), [P1, P2], verified()),
    case("last_year_end_in_a_bracket_after_a_change_from_last_year", R3F, "ar_plain", "2025年末应收账款余额为130.0万元，较上年末（2024年末）增加30.0万元", (P2, P1), [P1, P2], verified()),
    # T7, a fiscal year beside Chinese characters is a period (the boundaries of FY2024 were those of a word, and a Chinese character is one): until now these sentences named no
    # period, were held for a person whichever year they said, and the wrong one below was not refused
    case("a_fiscal_year_before_chinese_words_over_the_other_years_figure", R3F, "rev_two_years", "FY2024营业收入为130.0万元", (P2,), [P1, P2], refused("WRONG_PERIOD")),
    case("a_fiscal_year_after_a_chinese_character_over_the_other_years_figure", R3F, "rev_two_years", "营业收入FY2025为100.0万元", (P1, P2), [P1, P2], refused("WRONG_PERIOD")),
    case("two_fiscal_years_beside_chinese_words_in_their_order", R3F, "rev_two_years", "FY2024营业收入为100.0万元，FY2025为130.0万元", (P1, P2), [P1, P2], verified()),
    case("a_fiscal_year_after_a_chinese_character", R3F, "rev_two_years", "营业收入FY2025为130.0万元", (P2,), [P1, P2], verified()),
    case("a_fiscal_year_and_the_one_before_it_in_a_change", R3F, "rev_two_years", "FY2025营业收入为130.0万元，较FY2024增加30.0万元", (P2, P1), [P1, P2], verified(), "movement"),
    case("two_fiscal_years_of_a_series", R3F, "rev_two_years", "FY2025及FY2024营业收入分别为130.0万元及100.0万元", (P2, P1), [P1, P2], verified()),
    case("a_reading_of_a_change_from_the_period_it_starts_in", R3F, "ar_moves", "2025年末应收账款余额130.0万元，较2024年末增加30.0万元", TWO_TOTALS, [P1, P2],
         verified(), "movement", reading=(("130.0万元", P2, "2025年末", ""), ("30.0万元", "moves_total", "2025年末", ""))),
]


# ---------------------------------------------------------------------------------------------------------------- running a row

def _codes(verdict_, severity=None):
    return {f["code"] for f in verdict_["findings"] if severity is None or f["severity"] == severity}


def _noticed(verdict_):
    return {s.get("code") for s in verdict_.get("structural") or []}


def check(row, verify=cl.verify_claim):
    """None when the row holds, else one line saying what the verifier did instead."""
    c = FIXTURES[row.fixture]()
    extra = dict(row.extra)
    reading = extra.pop("reading", None)
    claim = {"account": c.account, "kind": row.kind, "text": row.text, "periods": list(row.periods), "cites": cites_of(c, row.cites), **extra}
    if reading:
        figures = [{"written": w, "ref": cites_of(c, [spec])[0], "under_period": p, "under_line": line, "role": "balance", "of": ""} for w, spec, p, line in reading]
        claim["judged"] = {"verdict": "faithful", "by": "corpus", "why": "", "figures": figures, "of": cl.judgement_key(claim),
                           "evidence": cl.reading_basis(claim, {c.account: c})}
    v = verify(claim, {c.account: c})
    kind, wanted = row.want
    failed, review, anywhere, beside = _codes(v, "failed"), _codes(v, "review"), _codes(v), _noticed(v)
    ok = {"verified": v["verdict"] == "verified",
          "not_verified": v["verdict"] != "verified",
          "refused": v["verdict"] != "verified" and wanted <= failed,
          "clear_of": not (wanted & (anywhere | beside)),
          "flagged": wanted <= review,
          "noticed": v["verdict"] == "verified" and wanted <= beside}[kind]
    if ok:
        return None
    return (f"{row.id} [{row.source}] expected {kind} {sorted(wanted) or ''}: got verdict {v['verdict']}, failed {sorted(failed)}, review {sorted(review)}, "
            f"noticed {sorted(beside)}\n    {row.text}")


class Corpus(unittest.TestCase):
    """One test per row, so a failure names the row."""


def _make(row):
    def test(self):
        problem = check(row)
        self.assertIsNone(problem, problem)
    test.__doc__ = f"{row.source}: {row.text}"
    return test


for _row in CASES:
    setattr(Corpus, "test_" + _row.id, _make(_row))


LET_EVERYTHING_THROUGH = lambda claim, contracts, **kw: {"verdict": "verified", "findings": []}                                                        # noqa: E731
REFUSE_EVERYTHING = lambda claim, contracts, **kw: {"verdict": "failed", "findings": [{"severity": "failed", "code": "STUB", "dimension": "stub"}]}   # noqa: E731


class ThirdFeedbackRows(unittest.TestCase):
    """The rows the third feedback on 126e613 (2026-12-21) added, one method for each fix, so that a fix can be shown red on the code before it (prove_red.py runs the
    test methods a commit touches, and a row added to CASES touches none). The whole table runs them again in Corpus."""

    def rows(self, *ids):
        found = [row for row in CASES if row.id in ids]
        self.assertEqual(sorted(r.id for r in found), sorted(ids), "a row that is not in the table")
        wrong = [m for m in (check(row) for row in found) if m]
        self.assertEqual(wrong, [], "\n" + "\n".join(wrong))

    def test_a_nil_is_a_figure_like_any_other(self):
        self.rows("a_nil_balance_stated_for_a_line_that_holds_30", "a_nil_total_stated_for_a_balance_that_holds_130", "two_nils_for_a_line_that_was_nil_once",
                  "a_nil_balance_the_line_holds", "a_nil_then_30_in_a_series_in_its_order", "30_then_a_nil_in_a_series_out_of_its_order", "a_price_per_area_of_nil_is_no_amount")

    def test_a_change_is_the_movement_that_starts_at_its_base_and_ends_where_it_is_written(self):
        self.rows("a_change_from_the_period_it_ends_in", "a_change_from_the_period_after_its_own_balance", "a_change_from_a_year_that_is_neither_end",
                  "a_change_from_the_period_it_ends_in_with_no_movement_cited", "a_reading_of_a_change_from_the_period_it_ends_in",
                  "a_change_from_the_period_it_starts_in", "a_change_from_the_year_it_starts_in", "a_change_from_a_period_with_its_amount_between",
                  "a_change_after_the_balance_of_its_start", "a_change_between_two_periods_written_as_a_range", "a_change_written_under_the_period_it_ends_in",
                  "a_change_from_last_year_names_no_period", "a_reading_of_a_change_from_the_period_it_starts_in", "a_change_since_a_period_written_with_yilai",
                  "a_change_since_a_period_written_with_qi", "a_change_written_as_compared_with_a_period", "an_english_change_from_the_period_it_starts_in")

    def test_a_fiscal_year_beside_chinese_characters_is_a_period(self):
        self.rows("a_fiscal_year_before_chinese_words_over_the_other_years_figure", "a_fiscal_year_after_a_chinese_character_over_the_other_years_figure",
                  "two_fiscal_years_beside_chinese_words_in_their_order", "a_fiscal_year_after_a_chinese_character", "a_fiscal_year_and_the_one_before_it_in_a_change",
                  "two_fiscal_years_of_a_series")

    def test_the_amount_after_zhi_or_da_is_the_later_period_only_after_another_amount(self):
        self.rows("a_later_balance_written_after_da_under_the_earlier_period", "a_later_balance_written_after_zengzhi_under_the_earlier_period",
                  "a_later_balance_written_after_dadao_and_a_comma_under_the_earlier_period", "a_rise_from_the_earlier_balance_to_the_later",
                  "a_rise_from_the_earlier_balance_to_the_later_each_under_its_period", "an_earlier_balance_then_the_later_after_zhi", "a_balance_after_da_under_its_own_period",
                  "a_balance_after_zengzhang_zhi_in_a_range_of_periods", "a_rise_from_a_balance_written_after_jiao", "a_rise_by_30_from_the_earlier_balance_to_the_later",
                  "an_income_statement_rise_from_year_to_year", "an_income_statement_rise_from_the_earlier_year_to_the_later", "an_income_statement_year_after_da")

    def test_a_period_alone_in_a_bracket_after_another_period_is_two_periods_for_the_amount(self):
        self.rows("a_period_alone_in_a_bracket_after_another_period", "a_year_end_alone_in_a_bracket_after_another_period",
                  "a_reading_of_a_period_alone_in_a_bracket_after_another_period", "the_same_period_in_a_bracket_after_it", "a_period_in_a_bracket_with_no_other_before_it",
                  "a_period_in_a_bracket_after_the_amount_it_names", "an_earlier_balance_in_a_bracket_after_the_amount",
                  "an_earlier_balance_with_its_amount_in_a_bracket_before_the_amount", "the_base_of_a_change_in_a_bracket", "the_same_balance_date_written_twice_before_the_amount",
                  "a_date_explained_in_a_bracket", "last_year_end_in_a_bracket_after_a_change_from_last_year")


# T5 (a change is written under the period it ENDS in) is not in the verifier: the feedback's trial rule, "unless another amount stands between the period and the change",
# refused two wrong sentences and four right ones, among them the English sentence Python writes itself (_seed_claims dropped it from the paragraph, which the gate showed). The four
# are rows to keep above; the two it was for wait here as the tests that fail. What would let the right ones through is a list of the words that start a change (自/从/由, 以来/起,
# 与…相比, from/since/compared with), and the feedback asked that no list be added: the decision is the owner's. When a rule refuses these two without refusing the four, they
# pass, unittest reports an unexpected success, and the decorator comes off.
WAITING = [
    case("a_change_written_under_the_period_it_starts_in", R3F, "ar_moves", "应收账款2024年末增加30.0万元", TWO_TOTALS, [P1, P2], refused("WRONG_PERIOD"), "movement"),
    case("a_period_that_is_the_base_of_its_own_change", R3F, "ar_moves", "2024年末较2024年末增加30.0万元", TWO_TOTALS, [P1, P2], refused("WRONG_PERIOD"), "movement"),
]


# T6's waiver of 至 and 达 is the feedback's rule too, and refuses two right sentences its exception does not reach: the period written after its own amount and the amount before it
# (从100.0万元（2024年末）增至130.0万元), and a period with no amount near it (自2024年末起增至130.0万元). It is in, because Python's own sentences are not among them and the hole it
# closes is the 2025 balance written under 2024年末; the cost waits here as the tests that fail. Reaching them takes "the period belongs to another amount" in place of "another
# amount stands after it", which loosens the feedback's rule, and the feedback asked that it not be loosened: the decision is the owner's.
WAITING_T6 = [
    case("a_rise_from_an_amount_with_its_period_in_a_bracket_after_it", R3F, "ar_plain", "应收账款余额从100.0万元（2024年末）增至130.0万元", (P1, P2), [P1, P2], verified()),
    case("a_rise_since_a_period_with_no_amount_near_it", R3F, "ar_plain", "应收账款余额自2024年末起增至130.0万元", (P1, P2), [P1, P2], verified()),
]


class WaitingForTheOwner(unittest.TestCase):
    """The two wrong sentences T5 was for (WAITING), and the two right ones T6 refuses (WAITING_T6). Each is expected to fail; when one passes, unittest reports an unexpected
    success and the decorator comes off."""


for _row in WAITING + WAITING_T6:
    setattr(WaitingForTheOwner, "test_" + _row.id, unittest.expectedFailure(_make(_row)))


class TwoSided(unittest.TestCase):
    """The table can fail on both sides. A verifier that has drifted one way is caught by the rows of the other kind."""

    def failing(self, verify):
        return {row.id for row in CASES if check(row, verify)}

    def test_row_ids_are_unique_and_every_fixture_is_used(self):
        ids = [row.id for row in CASES]
        self.assertEqual(len(ids), len(set(ids)), "a duplicated id would hide a row")
        self.assertEqual({row.fixture for row in CASES} - set(FIXTURES), set(), "a row names a fixture that is not there")
        self.assertEqual(set(FIXTURES) - {row.fixture for row in CASES}, set(), "a fixture no row uses")

    def test_a_verifier_that_lets_everything_through_fails_every_row_that_expects_a_refusal(self):
        expects_a_refusal = {row.id for row in CASES if row.want[0] in ("refused", "not_verified", "flagged", "noticed")}
        self.assertEqual(self.failing(LET_EVERYTHING_THROUGH), expects_a_refusal)

    def test_a_verifier_that_refuses_everything_fails_every_row_that_expects_verified(self):
        expects_verified = {row.id for row in CASES if row.want[0] == "verified"}
        failing = self.failing(REFUSE_EVERYTHING)
        self.assertLessEqual(expects_verified, failing)
        self.assertEqual({row.id for row in CASES if row.want[0] == "refused"} - failing, set(), "a refusal row names the code it expects, so a stub's code does not satisfy it")

    def test_taking_a_rule_out_of_the_real_verifier_turns_the_rows_that_name_it_red(self):
        """The two stubs above are the extremes. This is the drift that actually happens: one rule stops firing. Every code the table names must be held by
        at least one row, and every row that names it must go red."""
        named = {}
        for row in CASES:
            if row.want[0] in ("refused", "flagged", "noticed"):
                for code in row.want[1]:
                    named.setdefault(code, set()).add(row.id)
        self.assertGreaterEqual(len(named), 5, sorted(named))
        for code, rows in sorted(named.items()):
            def without(claim, contracts, _code=code, **kw):
                v = cl.verify_claim(claim, contracts, **kw)
                findings = [f for f in v["findings"] if f["code"] != _code]
                still_failed = any(f["severity"] == "failed" for f in findings)
                return {**v, "findings": findings, "structural": [s for s in v.get("structural") or [] if s.get("code") != _code],
                        "verdict": v["verdict"] if still_failed or v["verdict"] == "verified" else "verified"}
            self.assertLessEqual(rows, self.failing(without), f"the rows that name {code} are not all red with {code} taken out")

    def test_each_side_is_a_real_part_of_the_table(self):
        refuse_side = sum(1 for row in CASES if row.want[0] in ("refused", "not_verified", "flagged", "noticed"))
        keep_side = len(CASES) - refuse_side
        self.assertGreaterEqual(refuse_side, 15)
        self.assertGreaterEqual(keep_side, 15)
        self.assertGreaterEqual(min(refuse_side, keep_side) / len(CASES), 0.35, "a table that is almost all one side cannot say the verifier has not drifted that way")


if __name__ == "__main__":
    unittest.main(verbosity=1)
