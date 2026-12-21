"""Claim verification: does the sentence say what the cited facts say? (Phase 3)

Zero tokens, synthetic contracts only:

    python ad-hoc/workbench/test_claims.py

Each case is a way a sentence can be wrong while its numbers look fine -- the
right amount from the wrong period or line, a replaced total quoted as if it were
the tab's, a correct figure carrying an unsupported cause. The last class
contrasts the claim check with the pool search it replaces as the verdict.
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(Path(__file__).resolve().parent))

from fdd_utils.ai import claims as cl  # noqa: E402
from fdd_utils.ai import evidence_contract as ec  # noqa: E402
from fdd_utils.delivery import STATUS_BLOCKED, STATUS_READY, decide_delivery  # noqa: E402
from fdd_utils.workbook.authority import AUTHORITY_KEY  # noqa: E402

P1, P2 = "2024-12-31", "2025-12-31"


def frame(rows, *, sheet="AR", authority=None, periods=(P1, P2), notes=None):
    data = {"Account": [r[0] for r in rows], "__source_row_idx": list(range(4, 4 + len(rows)))}
    for p in periods:
        data[p] = [float(r[2].get(p, 0.0)) for r in rows]
    df = pd.DataFrame(data)
    types = {r[0]: r[1] for r in rows}
    df.attrs.update({"row_types_by_description": dict(types), "source_sheet_name": sheet, "integrity": {"sheet_name": sheet}})
    if notes:
        df.attrs["supporting_notes"] = list(notes)
    analysis = df.copy()
    analysis.attrs.update({"row_types_by_description": dict(types)})
    if authority:
        df.attrs[AUTHORITY_KEY] = authority
        analysis.attrs[AUTHORITY_KEY] = authority
    df.attrs["prompt_analysis_df"] = analysis
    return df


ROWS = [("甲公司", "detail", {P1: 600000, P2: 700000}), ("乙公司", "detail", {P1: 400000, P2: 300000}),
        ("丙公司", "detail", {P1: 0, P2: 300000}), ("Total", "total", {P1: 1000000, P2: 1300000})]
NOTES = ["应收甲公司的租金因装修免租期延迟收取，预计下季度收回"]


def build(rows=ROWS, financials=None, authority=None, notes=NOTES, statement="BS", sheet="AR", periods=(P1, P2), account="应收账款"):
    fin = financials if financials is not None else {p: next(r for r in rows if r[1] == "total")[2][p] for p in periods}
    c = ec.build_contract(account, frame(rows, sheet=sheet, authority=authority, periods=periods, notes=notes),
                          statement_type=statement, financials=fin)
    return c


def ref(c, period, line="", basis=ec.BASIS_ADJUSTED):
    if line:
        return next(f["ref"] for f in c.facts if f["period"] == period and f["line"] == line and f["role"] == "component")
    return next(f["ref"] for f in c.facts if f["period"] == period and f["role"] == "total" and f["basis"] == basis)


def verdict(text, c, cites, periods, kind="amount", **extra):
    claim = {"account": c.account, "kind": kind, "text": text, "periods": periods, "cites": cites, **extra}
    return cl.verify_claim(claim, {c.account: c})


def codes(v):
    return {f["code"] for f in v["findings"] if f["severity"] == "failed"}


class RightSentencesOfABookInTheApp20261207(unittest.TestCase):
    """Four right sentences a book's run in the app (2026-12-07) ended with marked, each next to the wrong one that must stay refused."""

    def test_the_lines_that_make_up_a_balance_after_zhuyaoxi_are_not_a_cause(self):
        rows = [("房产税", "detail", {"2025-12-31": 1066000, "2026-03-31": 1066000}), ("应付土地使用税", "detail", {"2025-12-31": 368000, "2026-03-31": 368000}),
                ("印花税", "detail", {"2025-12-31": 3000, "2026-03-31": 3000}), ("Total", "total", {"2025-12-31": 1437000, "2026-03-31": 1437000})]
        c = build(rows, periods=("2025-12-31", "2026-03-31"), account="应交税费", sheet="Tax", notes=None)
        cites = [ref(c, "2026-03-31", "房产税"), ref(c, "2026-03-31", "应付土地使用税")]
        v = verdict("主要系应付房产税106.6万元及土地使用税36.8万元。", c, cites, ["2026-03-31"])
        self.assertEqual(v["verdict"], "verified", v["findings"])
        self.assertIn("CAUSE_UNSUPPORTED", codes(verdict("主要系房产税106.6万元及土地使用税36.8万元未及时缴纳所致。", c, cites, ["2026-03-31"])),
                      "a reason beyond the lines is still a cause")
        self.assertNotEqual(verdict("主要系房产税116.6万元及土地使用税36.8万元。", c, cites, ["2026-03-31"])["verdict"], "verified", "a figure that is not the line's")

    def test_a_bare_year_joined_to_a_year_end_is_a_year_end_too(self):
        P = ("2023-12-31", "2024-12-31", "2025-12-31")
        rows = [("租户保证金", "detail", {P[0]: 6145000, P[1]: 8269000, P[2]: 10343000}), ("Total", "total", {P[0]: 6145000, P[1]: 8269000, P[2]: 10343000})]
        c = build(rows, periods=P, account="长期应付款", sheet="LTP", notes=None)
        cites = [ref(c, P[0], "租户保证金"), ref(c, P[1], "租户保证金")]
        self.assertEqual(verdict("2023及2024年末租户保证金分别为614.5万元和826.9万元。", c, cites, [P[0], P[1]])["verdict"], "verified")
        self.assertIn("WRONG_PERIOD", codes(verdict("2023及2024年末租户保证金分别为826.9万元和614.5万元。", c, cites, [P[0], P[1]])), "the other way round")
        self.assertEqual([(m["year"], m["month"], m["day"]) for m in cl.period_mentions("2023、2024及2025年末")], [(2023, 12, 31), (2024, 12, 31), (2025, 12, 31)])

    def test_an_annualised_figure_labelled_after_the_years_own_amount_is_the_part_years(self):
        P = ("2024-12-31", "2025-12-31", "2026-03-31")
        rows = [("折旧与摊销", "detail", {P[0]: 29687000, P[1]: 34983000, P[2]: 8749000}), ("其他", "detail", {P[0]: 4002000, P[1]: 5052000, P[2]: 1580000}),
                ("Total", "total", {P[0]: 33689000, P[1]: 40035000, P[2]: 10329000})]
        c = build(rows, statement="IS", periods=P, account="营业成本", sheet="COS", notes=["折旧与摊销 2026-03-31 annualised: 34996000.0"])
        a = cl.derive_annualized(c, P[2])
        kw = dict(inference=True, cause_cites=[c.notes[0]["ref"]])
        v = verdict("2026年1-3月营业成本年化后为4,131.6万元，高于2025年度4,003.5万元，可能主要因折旧摊销年化3,499.6万元。", c, [a["ref"], ref(c, P[1])], [P[1], P[2]], "annualized", **kw)
        self.assertIn(v["verdict"], ("verified", "verified_inference"), v["findings"])
        self.assertIn("WRONG_PERIOD", codes(verdict("2025年度年化营业成本为4,131.6万元。", c, [a["ref"]], [P[1], P[2]], "annualized")),
                      "a part-year's annualised figure written as the year's")

    def test_a_rise_word_about_an_area_is_not_about_the_amount(self):
        P = ("2023-12-31", "2024-12-31")
        rows = [("租金收入", "detail", {P[0]: 25844700, P[1]: 16552200}), ("物业管理费收入", "detail", {P[0]: 11076300, P[1]: 7093800}),
                ("Total", "total", {P[0]: 36921000, P[1]: 23646000})]
        c = build(rows, statement="IS", periods=P, account="营业收入", sheet="Rev",
                  notes=["2023年四季度至2024年末到期租赁面积96,989平方米，同期新增租赁面积53,975平方米，平均出租率下降"])
        mv = cl.derive_movement(c, P[0], P[1])
        text = ("2024年度收入较2023年度下降1,327.5万元，降幅36.0%，主要系2023年四季度至2024年末到期租赁面积96,989平方米，同期新增租赁面积仅53,975平方米，"
                "拉低了平均出租率所致。")
        v = verdict(text, c, [ref(c, P[0]), ref(c, P[1]), mv["ref"]], list(P), "movement", cause_cites=[c.notes[0]["ref"]])
        self.assertNotIn("DIRECTION_UNBOUND", {f["code"] for f in v["findings"]}, v["findings"])
        self.assertEqual([w["word"] for w in cl.direction_words("新增租赁面积53,975平方米，收入新增100.0万元，增加2个百分点")], ["新增", "增加"],
                         "a word about money or about percentage points is still read")
        self.assertIn("SIGN_ERROR", codes(verdict("2024年度收入较2023年度增加1,327.5万元。", c, [ref(c, P[0]), ref(c, P[1]), mv["ref"]], list(P), "movement")))

    def test_a_direction_beside_a_balance_and_a_percentage_takes_the_movement_of_the_years_its_clause_writes(self):
        # the same book's next run on the new version: a fall and a rise over three years, each word beside a balance or a percentage, none
        # beside a movement, all three marked unbound
        P = ("2023-12-31", "2024-12-31", "2025-12-31")
        rows = [("租金收入", "detail", {P[0]: 25844700, P[1]: 16552000, P[2]: 19300000}), ("物业管理费收入", "detail", {P[0]: 11076300, P[1]: 7093600, P[2]: 8492400}),
                ("Total", "total", {P[0]: 36921000, P[1]: 23645600, P[2]: 27792400})]
        c = build(rows, statement="IS", periods=P, account="营业收入", sheet="Rev", notes=None)
        cl.standard_derived(c)
        cites = [ref(c, p) for p in P] + [d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT and not d.get("line")]
        right = "2024年度营业收入2,364.6万元，较2023年度3,692.1万元下降35.96%；2025年度回升至2,779.2万元，增长17.54%。"
        self.assertEqual(verdict(right, c, cites, list(P), "movement")["verdict"], "verified")
        self.assertIn("SIGN_ERROR", codes(verdict("2024年度营业收入2,364.6万元，较2023年度3,692.1万元上升35.96%。", c, cites, list(P), "movement")))
        self.assertIn("SIGN_ERROR", codes(verdict("2025年度营业收入2,779.2万元，较2024年度下降17.54%。", c, cites, list(P), "movement")),
                      "one year written beside the word is in both movements: the sentence's years decide")

    AP_ROWS = [("第三方", 98600), ("水电费", 98600), ("计提", 8673881), ("*甲工程有限公司", 7312705), ("*乙物业管理有限公司", 515442),
               ("*丙企业管理有限公司", 678407), ("*丁消防有限公司", 66309), ("*戊律师事务所", 49500), ("*己工程管理有限公司", 48000),
               ("*庚电子有限公司", 1792), ("*辛科技有限公司", 1726), ("二期EPC总包结算", 7249929), ("一期漏水修复及物业提升合同", 11400),
               ("卸货平台漏水维修", 51376)]
    AP_TEXT = ("其中主要为应付工程尾款，包括应付甲工程有限公司二期项目总承包2.5%质保尾款725.0万元，以及一期漏水修复及物业提升合同3%尾款1.1万元等；"
               "另有应付乙物业管理费51.5万元、关联方丙管理费67.8万元。")

    def test_a_named_company_and_its_own_contracts_are_counted_once_where_the_tab_leaves_its_nesting_unknown(self):
        # the run's next account: 甲 is 7,312,705元 = its three contracts to the yuan, the sentence names two; 第三方 = 水电费 is a parent with
        # one row under it, so the tab's nesting is unknown and the company and its contracts were both counted (1,576.79万 over 877.25万)
        P = "2026-03-31"
        notes = ["二期EPC总包结算：应付总承包甲工程二期项目总承包2.5%质保尾款", "一期漏水修复及物业提升合同：应付总承包甲工程一期项目漏水修复及物业提升合同3%尾款"]
        lines = ("二期EPC总包结算", "一期漏水修复及物业提升合同", "*甲工程有限公司", "*乙物业管理有限公司", "*丙企业管理有限公司")

        def ap(balance=None):
            rows = [(n, "detail", {P: v}) for n, v in self.AP_ROWS] + [("Total", "total", {P: balance or 8772481})]   # the deck's balance
            extra = dict(financials={P: float(balance)}, authority={P: {"tab": 8772481.0, "financials": float(balance)}}) if balance else {}
            c = build(rows, periods=(P,), account="应付账款", sheet="AP", notes=notes, **extra)
            return c, [ref(c, P, x) for x in lines] + [n["ref"] for n in c.notes]

        c, cites = ap()
        self.assertFalse([f for f in c.facts if f.get("nested_in")], "as on the real tab, no line is marked under another")
        self.assertEqual(verdict(self.AP_TEXT, c, cites, [P])["verdict"], "verified")
        c, cites = ap(balance=4000000)
        self.assertIn("COMPOSITION_EXCEEDS_BALANCE", codes(verdict(self.AP_TEXT, c, cites, [P])),
                      "the company counted once is still more than a balance the adjustments took to 400万")

    def test_a_negation_that_one_cited_note_makes_is_no_reversal_of_the_other_notes_cited(self):
        P = ("2023-12-31", "2024-12-31")
        rows = [("押金及保证金", "detail", {P[0]: 3618400, P[1]: 1305700}), ("Total", "total", {P[0]: 3618400, P[1]: 1305700})]
        notes = ["2023和2024年checking不平，是由于管理层未提供这两年长短期押金调整的取数依据",
                 "「2023」Audit ADJ#2：-614.5万元（调减）（对方科目：长期应付款）；调整说明：将大于一年的保证金调整至其他非流动负债",
                 "「2024」Audit ADJ#2：-826.9万元（调减）（对方科目：长期应付款）；调整说明：将大于一年的保证金调整至其他非流动负债"]
        c = build(rows, periods=P, account="其他应付款", sheet="OP", notes=notes)
        n = [x["ref"] for x in c.notes]
        cites = [ref(c, P[0]), ref(c, P[1])] + n
        right = ("2023年和2024年明细与总额核对不平，因管理层未提供长短期押金调整依据；审计调整将到期时间超过一年的保证金重分类至长期应付款，"
                 "2023年调减614.5万元，2024年调减826.9万元。")
        self.assertEqual(verdict(right, c, cites, list(P), cause_cites=n)["verdict"], "verified")
        wrong = right.replace("审计调整将", "审计未将")
        self.assertIn("CAUSE_CONTRADICTS_NOTE", codes(verdict(wrong, c, cites, list(P), cause_cites=n)), "a negation no cited note makes")

    def test_a_notes_figure_is_held_to_the_tab_only_on_the_line_it_is_about(self):
        # "调减0.4万元" from the cited note was sent to 办公家具 (3,100元) as the tab's exact figure; the writer wrote 0.3万 as told and was
        # refused for citing no line of 0.3万. The figure the note gives passes; one a step off is refused and the note's figure named.
        P = ("2025-12-31", "2026-03-31")
        rows = [("资产管理费", "detail", {P[0]: 1191400, P[1]: 395300}), ("办公家具", "detail", {P[0]: 12300, P[1]: 3100}),
                ("Total", "total", {P[0]: 1203700, P[1]: 398400})]
        c = build(rows, statement="IS", periods=P, account="营业成本", sheet="COS",
                  notes=["「3M26」ADJ#1：-0.4万元（调减）（对方科目：毛利）；调整说明：资产管理费截止性调整"])
        cites = [c.notes[0]["ref"], ref(c, P[1], "资产管理费")]
        self.assertEqual(verdict("2026年1-3月存在资产管理费截止性调整调减0.4万元。", c, cites, [P[1]])["verdict"], "verified")
        v = verdict("2026年1-3月存在资产管理费截止性调整调减0.3万元。", c, cites, [P[1]])
        self.assertIn("AMOUNT_UNMATCHED", codes(v))
        self.assertIn("gives (0.4万元)", " ".join(f["message"] for f in v["findings"]), "the message names the note's figure, not 办公家具")
        self.assertIn("NOTE_FIGURE_ROUNDED", codes(verdict("2026年1-3月办公家具调减0.4万元。", c, cites + [ref(c, P[1], "办公家具")], [P[1]])),
                      "a line the sentence names is still held to the tab's figure")


class MovementsOverPeriods(unittest.TestCase):
    """A sentence giving a total's movement over several periods: each direction word is bound by the amount written beside
    it. Refused before as unbound (client file, 2026-11-09), so a correct sentence came out marked for a person."""
    P0 = "2023-12-31"

    def setUp(self):
        rows = [("甲公司", "detail", {self.P0: 1000000, P1: 862000, P2: 929000}),
                ("Total", "total", {self.P0: 1000000, P1: 862000, P2: 929000})]
        self.c = build(rows=rows, periods=(self.P0, P1, P2), notes=[])
        cl.standard_derived(self.c)
        self.moves = [d["ref"] for d in self.c.derived if d.get("kind") == cl.KIND_MOVEMENT]

    def test_each_word_takes_the_movement_written_after_it(self):
        v = verdict("应收账款2024年度减少13.8万元，2025年度增加6.7万元。", self.c, self.moves, [self.P0, P1, P2], kind="movement")
        self.assertEqual(v["verdict"], "verified", v["findings"])
        v = verdict("应收账款2024年度减少13.8万元，降幅13.8%；2025年度增加6.7万元。", self.c, self.moves, [self.P0, P1, P2], kind="movement")
        self.assertNotIn("DIRECTION_UNBOUND", {f["code"] for f in v["findings"]}, v["findings"])

    def test_a_word_bound_to_a_movement_of_the_other_sign_is_a_sign_error(self):
        v = verdict("应收账款2024年度增加13.8万元，2025年度增加6.7万元。", self.c, self.moves, [self.P0, P1, P2], kind="movement")
        self.assertIn("SIGN_ERROR", codes(v))

    def test_from_to_figures_give_the_direction(self):
        cites = [ref(self.c, P1), ref(self.c, P2)] + self.moves[1:]
        v = verdict("应收账款由2024年12月31日的86.2万元增加至2025年12月31日的92.9万元，增加6.7万元。", self.c, cites, [P1, P2],
                    kind="movement")
        self.assertNotIn("DIRECTION_UNBOUND", {f["code"] for f in v["findings"]}, v["findings"])
        self.assertNotIn("SIGN_ERROR", codes(v))

    def test_an_excel_text_prefix_is_not_part_of_a_line_name(self):
        self.assertEqual(cl._bare("'*甲物流科技(中国)有限公司"), "甲物流科技(中国)有限公司")


class UpThenDownByTheSameAmount(unittest.TestCase):
    """2026-11-17, the free pre-flight on four real books: a balance that rose by an amount and fell back by the same one has two
    movements of one size and opposite signs. Each word is bound by the periods written before its amount, not by the size alone."""
    P0 = "2023-12-31"

    def setUp(self):
        rows = [("甲公司", "detail", {self.P0: 1000000, P1: 1240000, P2: 1000000}),
                ("Total", "total", {self.P0: 1000000, P1: 1240000, P2: 1000000})]
        self.c = build(rows=rows, periods=(self.P0, P1, P2), notes=[])
        cl.standard_derived(self.c)
        self.moves = [d["ref"] for d in self.c.derived if d.get("kind") == cl.KIND_MOVEMENT]

    def test_each_word_takes_the_movement_of_the_periods_written_before_its_amount(self):
        for text in ("应收账款2024年度较2023年度增加24.0万元，2025年度较2024年度减少24.0万元。",
                     "应收账款2024年末较2023年末增加24.0万元，2025年末较2024年末减少24.0万元。",
                     "应收账款2024年12月31日较2023年12月31日增加24.0万元，2025年12月31日较2024年12月31日减少24.0万元。"):
            v = verdict(text, self.c, self.moves, [self.P0, P1, P2], kind="movement")
            self.assertEqual(v["verdict"], "verified", (text, v["findings"]))

    def test_the_words_swapped_between_the_two_movements_are_a_sign_error(self):
        v = verdict("应收账款2024年度较2023年度减少24.0万元，2025年度较2024年度增加24.0万元。", self.c, self.moves,
                    [self.P0, P1, P2], kind="movement")
        self.assertIn("SIGN_ERROR", codes(v), v["findings"])


class AReasonThatIsTheMovementOfALine(unittest.TestCase):
    """2026-11-17, six books, third paid run: 主要因预提成本新增4.9万元 names the account's own line and that line's figure. It says which
    line moved, which the databook shows, and was refused three times as a cause with no note (flash kept it each time)."""

    def setUp(self):
        rows = [("预提成本", "detail", {P1: 0, P2: 48600}), ("仓库建造成本", "detail", {P1: 600000, P2: 600000}),
                ("Total", "total", {P1: 600000, P2: 648600})]
        self.c = build(rows=rows, notes=[], account="在建工程")
        cl.standard_derived(self.c)
        self.cites = [ref(self.c, P2, "预提成本"), ref(self.c, P1, "仓库建造成本")] + \
            [d["ref"] for d in self.c.derived if d.get("kind") == cl.KIND_MOVEMENT]

    def check(self, text):
        return verdict(text, self.c, self.cites, [P1, P2], kind="movement")

    def test_the_line_and_its_own_figure_as_the_reason_needs_no_note(self):
        v = self.check("2025年末余额较2024年末增加4.86万元，主要因预提成本新增4.9万元。")
        self.assertNotIn("CAUSE_UNSUPPORTED", codes(v), v["findings"])
        self.assertIn("CAUSE_IS_LINE_MOVEMENT", {f["code"] for f in v["findings"]})

    def test_a_reason_with_more_in_it_than_the_line_and_its_figure_still_needs_a_note(self):
        v = self.check("2025年末余额较2024年末增加4.86万元，主要因预提成本新增4.9万元，系工程款延迟支付。")
        self.assertIn("CAUSE_UNSUPPORTED", codes(v), v["findings"])
        v = self.check("2025年末余额较2024年末增加4.86万元，主要因预提成本新增4.9万元及供应商调整合同价格所致。")
        self.assertIn("CAUSE_UNSUPPORTED", codes(v), v["findings"])

    def test_a_line_that_is_less_than_half_of_the_change_is_not_the_main_reason(self):
        rows = [("预提成本", "detail", {P1: 0, P2: 48600}), ("仓库建造成本", "detail", {P1: 600000, P2: 1500000}),
                ("Total", "total", {P1: 600000, P2: 1548600})]
        c = build(rows=rows, notes=[], account="在建工程")
        cl.standard_derived(c)
        cites = [ref(c, P2, "预提成本")] + [d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT]
        v = verdict("2025年末余额较2024年末增加94.86万元，主要因预提成本新增4.9万元。", c, cites, [P1, P2], kind="movement")
        self.assertIn("CAUSE_UNSUPPORTED", codes(v), v["findings"])


class ARestThatNamesItsLinesInABracket(unittest.TestCase):
    """2026-11-17, fourth paid run: 其余各项（保险费、设施保养费、检测费、维修费）合计23.8万元 is the rest, whose lines the bracket names. It was read as
    the total of the three figures before it (SUM_STATED, AMOUNT_UNMATCHED) and marked red on a right sentence."""

    def setUp(self):
        rows = [("营业成本-折旧成本", "detail", {P2: 5037800}), ("营业成本-物管-能耗费", "detail", {P2: 1234200}),
                ("营业成本-物管-物业费", "detail", {P2: 497900}), ("营业成本-物管-保险费", "detail", {P2: 106200}),
                ("营业成本-物管-设施年度保养费", "detail", {P2: 102700}), ("营业成本-物管-设施年度检测费", "detail", {P2: 4900}),
                ("营业成本-物管-常温仓维修费", "detail", {P2: 24100}), ("Total", "total", {P2: 7007800})]
        self.c = build(rows=rows, notes=[], account="营业成本", periods=(P2,))
        cl.standard_derived(self.c)
        self.cites = [ref(self.c, P2, r[0]) for r in rows[:-1]]

    def check(self, rest):
        return verdict(f"2025年12月31日营业成本其中折旧成本503.8万元，能耗费123.4万元，物业费49.8万元，其余各项（保险费、设施保养费、检测费、"
                       f"维修费）合计{rest}万元。", self.c, self.cites, [P2], kind="composition")

    def test_the_rest_is_the_remainder_of_the_total(self):
        v = self.check("23.8")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_a_rest_that_is_not_the_remainder_is_still_refused(self):
        v = self.check("30.8")
        self.assertIn("REST_NOT_REMAINDER", codes(v), v["findings"])


class ADeckBalanceOfNilStatedWithTheDifference(unittest.TestCase):
    """2026-11-17, three paid runs: the refusal NIL_NOT_PERMITTED says to state the deck's balance and the difference from the tab; a
    sentence that did exactly that ("财务报表口径应付账款余额为0元，底稿明细合计为6.0万元，差异6.0万元") was refused again because 0元 is a nil word.
    It held two decks on the same two accounts in each run."""

    def setUp(self):
        rows = [("甲公司", "detail", {P1: 60000, P2: 70000}), ("Total", "total", {P1: 0, P2: 70000})]
        self.c = build(rows=rows, notes=[], account="应付账款", financials={P1: 0.0, P2: 70000.0},
                       authority={P1: {"tab": 60000.0, "financials": 0.0}})
        cl.standard_derived(self.c)
        self.total = ref(self.c, P1)
        self.diff = next(d["ref"] for d in self.c.derived if d.get("kind") == cl.KIND_DIFFERENCE and P1 in (d.get("periods") or [d.get("period")]))

    def test_the_nil_deck_balance_stated_with_the_difference_is_right(self):
        v = verdict("2024年12月31日财务报表口径应付账款余额为0元，底稿明细合计为6.0万元，差异6.0万元。", self.c, [self.total, self.diff], [P1])
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_calling_it_nil_without_the_difference_is_still_refused(self):
        v = verdict("2024年12月31日应付账款余额为0元。", self.c, [self.total], [P1])
        self.assertIn("NIL_NOT_PERMITTED", codes(v))
        v = verdict("2024年12月31日应付账款余额为0元，差异6.0万元。", self.c, [self.diff], [P1])
        self.assertIn("NIL_NOT_PERMITTED", codes(v), "the deck's balance is not cited")


class ReviewFindings20261109(unittest.TestCase):
    """Three kinds of wrong sentence a sentence-level review of the client file found accepted with no mark (2026-11-09)."""

    def test_a_company_name_the_evidence_does_not_carry_is_held_for_a_person(self):
        rows = [("甲财产保险股份有限公司苏州市分公司", "detail", {P1: 99000, P2: 166000}), ("Total", "total", {P1: 99000, P2: 166000})]
        c = build(rows=rows, notes=[])
        cite = [ref(c, P2, "甲财产保险股份有限公司苏州市分公司")]
        wrong = verdict("2025年12月31日余额主要为预付乙财产保险股份有限公司苏州市分公司的保险费16.6万元", c, cite, [P2], kind="composition")
        self.assertIn("NAME_NOT_IN_EVIDENCE", {f["code"] for f in wrong["findings"]}, wrong["findings"])
        self.assertEqual(wrong["verdict"], "unverified")
        right = verdict("2025年12月31日余额主要为预付甲财产保险股份有限公司苏州市分公司的保险费16.6万元", c, cite, [P2], kind="composition")
        self.assertNotIn("NAME_NOT_IN_EVIDENCE", {f["code"] for f in right["findings"]}, right["findings"])
        generic = verdict("2025年12月31日目标公司应收账款余额130.0万元", build(), [ref(build(), P2)], [P2])
        self.assertNotIn("NAME_NOT_IN_EVIDENCE", {f["code"] for f in generic["findings"]})

    def test_a_movement_into_an_earlier_period_must_name_that_period(self):
        p0 = "2023-12-31"
        rows = [("甲公司", "detail", {p0: 1000000, P1: 862000, P2: 929000}), ("Total", "total", {p0: 1000000, P1: 862000, P2: 929000})]
        c = build(rows=rows, periods=(p0, P1, P2), notes=[])
        cl.standard_derived(c)
        d1 = next(d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT and d["periods"] == [p0, P1])
        bare = verdict("较2023年12月31日减少13.8万元", c, [d1], [p0, P1], kind="movement")
        self.assertIn("MOVEMENT_END_UNSTATED", codes(bare))
        named = verdict("2024年12月31日较2023年12月31日减少13.8万元", c, [d1], [p0, P1], kind="movement")
        self.assertNotIn("MOVEMENT_END_UNSTATED", codes(named), named["findings"])

    def test_an_adjustment_written_the_other_way_from_its_note_fails(self):
        c = build(notes=["「2025」Audit ADJ#4：+45.0万元（调增）（对方科目：投资收益）"], statement="IS")
        note = c.notes[0]["ref"]
        wrong = verdict("2025年度审计调整调减本科目45.0万元", c, [note], [P2], kind="descriptive")
        self.assertTrue({"DIRECTION_UNSUPPORTED", "SIGN_ERROR"} & codes(wrong), wrong["findings"])
        right = verdict("2025年度审计调整调增本科目45.0万元", c, [note], [P2], kind="descriptive")
        self.assertFalse({"DIRECTION_UNSUPPORTED", "SIGN_ERROR"} & codes(right), right["findings"])


class Correct(unittest.TestCase):
    def test_a_cited_amount_in_the_right_period_is_verified(self):
        c = build()
        v = verdict("截至2025年12月31日，应收账款余额130.0万元。", c, [ref(c, P2)], [P2])
        self.assertEqual(v["verdict"], "verified", v["findings"])
        self.assertEqual({k: s for k, s in v["dimensions"].items() if s != "n/a"},
                         {"citations": "ok", "amounts": "ok", "binding": "ok", "coverage": "ok"})
        self.assertEqual((v["dimensions"]["causal"], v["dimensions"]["arithmetic"]), ("n/a", "n/a"))

    def test_rounding_to_the_printed_precision_is_accepted_and_beyond_it_is_not(self):
        c = build()
        self.assertEqual(verdict("2025年12月31日余额130万元", c, [ref(c, P2)], [P2])["verdict"], "verified")
        bad = verdict("2025年12月31日余额130.1万元", c, [ref(c, P2)], [P2])
        self.assertEqual(codes(bad), {"AMOUNT_UNMATCHED"})

    def test_movement_amount_and_percent_come_from_python(self):
        c = build()
        d = cl.derive_movement(c, P1, P2)
        self.assertEqual((d["value"], round(d["pct"], 4), d["direction"], d["valid"]), (300000.0, 0.3, "up", True))
        v = verdict("较2024年末增加30.0万元，增幅30.0%", c, [d["ref"]], [P1, P2], "movement")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_movement_from_two_cited_totals_is_computed_by_the_verifier(self):
        c = build()
        v = verdict("2025年末较2024年末增加30.0万元", c, [ref(c, P1), ref(c, P2)], [P1, P2], "movement")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_naming_lines_requires_citing_them_and_then_the_group_sum_is_allowed(self):
        c = build()
        ok = verdict("2024年末甲公司60.0万元、乙公司40.0万元，合计100.0万元", c,
                     [ref(c, P1, "甲公司"), ref(c, P1, "乙公司")], [P1], "composition")
        self.assertEqual(ok["verdict"], "verified", ok["findings"])


class WrongBinding(unittest.TestCase):
    def test_right_amount_from_the_wrong_period(self):
        c = build()
        v = verdict("2025年12月31日余额100.0万元", c, [ref(c, P2)], [P2])
        self.assertEqual(codes(v), {"AMOUNT_ELSEWHERE"})
        self.assertIn("2024-12-31", v["findings"][0]["message"])      # says where the figure actually is

    def test_text_names_a_period_the_claim_does_not_declare(self):
        c = build()
        v = verdict("2024年末余额130.0万元", c, [ref(c, P2)], [P2])
        self.assertIn("WRONG_PERIOD", codes(v))

    def test_citing_a_fact_from_another_period(self):
        c = build()
        v = verdict("2025年12月31日余额100.0万元", c, [ref(c, P1)], [P2])
        self.assertIn("WRONG_PERIOD", codes(v))

    def test_same_amount_different_line(self):
        c = build()                     # 乙公司 and 丙公司 both 30.0万元 in 2025
        v = verdict("2025年12月31日，其中乙公司30.0万元", c, [ref(c, P2, "丙公司")], [P2], "composition")
        self.assertIn("WRONG_LINE", codes(v))
        self.assertEqual(verdict("2025年12月31日，其中乙公司30.0万元", c, [ref(c, P2, "乙公司")], [P2], "composition")["verdict"],
                         "verified")

    def test_a_line_the_sentence_names_but_never_cites(self):
        c = build()
        # 甲 + 乙 happen to equal the 2024 total, so the amount matches the cited total -- by adjacency, not citation
        v = verdict("2024年末甲公司与乙公司合计100.0万元", c, [ref(c, P1)], [P1], "composition")
        self.assertIn("LINE_NOT_CITED", codes(v))

    def test_unit_slip(self):
        c = build()
        self.assertEqual(codes(verdict("2025年12月31日余额130.0亿元", c, [ref(c, P2)], [P2])), {"UNIT_ERROR"})

    def test_sign_error(self):
        c = build()
        d = cl.derive_movement(c, P1, P2)
        v = verdict("较2024年末减少30.0万元", c, [d["ref"]], [P1, P2], "movement")
        self.assertIn("SIGN_ERROR", codes(v))

    def test_percent_is_checked_against_the_derived_ratio(self):
        c = build()
        d = cl.derive_movement(c, P1, P2)
        self.assertIn("PERCENT_UNMATCHED", codes(verdict("较2024年末增加30.0万元，增幅35.0%", c, [d["ref"]], [P1, P2], "movement")))

    def test_a_percentage_over_a_zero_base_does_not_exist(self):
        rows = [("甲公司", "detail", {P1: 0, P2: 500000}), ("Total", "total", {P1: 0, P2: 500000})]
        c = build(rows)
        d = cl.derive_movement(c, P1, P2)
        self.assertTrue(d["zero_denominator"])
        v = verdict("较2024年末增加50.0万元，增长100.0%", c, [d["ref"]], [P1, P2], "movement")
        self.assertIn("PERCENT_ZERO_DENOMINATOR", codes(v))


class ReplacedTotal(unittest.TestCase):
    """2024: tab total 800k, Financials 1,000k; the deck uses 1,000k; the tab's detail still sums to 800k."""

    def setUp(self):
        rows = [("甲公司", "detail", {P1: 500000, P2: 700000}), ("乙公司", "detail", {P1: 300000, P2: 300000}),
                ("丙公司", "detail", {P1: 0, P2: 300000}), ("Total", "total", {P1: 1000000, P2: 1300000})]
        self.c = build(rows, financials={P1: 1000000.0, P2: 1300000.0},
                       authority={P1: {"tab": 800000.0, "financials": 1000000.0}})

    def test_the_tabs_own_total_is_not_the_deck_figure(self):
        v = verdict("2024年12月31日余额80.0万元", self.c, [ref(self.c, P1, basis=ec.BASIS_RAW)], [P1])
        self.assertIn("WRONG_BASIS", codes(v))
        ok = verdict("2024年12月31日余额100.0万元", self.c, [ref(self.c, P1)], [P1])
        self.assertEqual(ok["verdict"], "verified", ok["findings"])

    def test_the_disagreement_itself_can_be_described(self):
        d = cl.derive_difference(self.c, P1)
        self.assertEqual(d["value"], -200000.0)
        v = verdict("2024年12月31日，账面明细与报表相差20.0万元", self.c, [d["ref"]], [P1], "difference")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_detail_may_not_explain_a_replaced_total(self):
        v = verdict("2024年12月31日余额主要为甲公司50.0万元", self.c, [ref(self.c, P1, "甲公司")], [P1], "composition")
        self.assertIn("DETAIL_NOT_PERMITTED", codes(v))

    def test_a_replaced_period_may_not_be_called_nil(self):
        v = verdict("2024年12月31日该科目无余额", self.c, [ref(self.c, P1)], [P1], "descriptive")
        self.assertIn("NIL_NOT_PERMITTED", codes(v))


class ReplacedTotalStatedAsTheTabs(unittest.TestCase):
    """2026-11-17, a real trial: a sentence quoting the workbook's detail for two replaced years, saying "未含审计调整", was refused
    DETAIL_NOT_PERMITTED while the composition rule told the writer to say exactly that. 2024: the tab sums to 800k and says so;
    Financials, which the deck uses, says 1,000k."""

    def setUp(self):
        rows = [("甲公司", "detail", {P1: 500000, P2: 700000}), ("乙公司", "detail", {P1: 300000, P2: 300000}),
                ("丙公司", "detail", {P1: 0, P2: 300000}), ("Total", "total", {P1: 1000000, P2: 1300000})]
        self.c = build(rows, financials={P1: 1000000.0, P2: 1300000.0}, authority={P1: {"tab": 800000.0, "financials": 1000000.0}})
        self.cites = [ref(self.c, P1, "甲公司"), ref(self.c, P1, "乙公司")]

    def test_detail_that_says_it_is_before_the_adjustments_and_is_the_tabs_own_total_is_not_refused(self):
        for label in ("（未含审计调整）", "（未经调整）", "（调整前）", "（unadjusted）"):
            v = verdict(f"2024年12月31日工作簿明细{label}显示甲公司50.0万元、乙公司30.0万元", self.c, self.cites, [P1])
            self.assertNotIn("DETAIL_NOT_PERMITTED", codes(v), (label, v["findings"]))
            self.assertIn(("DETAIL_BEFORE_ADJUSTMENT", "info"), [(f["code"], f["severity"]) for f in v["findings"]], label)
            self.assertEqual(v["verdict"], "verified", (label, v["findings"]))

    def test_without_that_statement_it_is_still_refused_and_the_refusal_says_what_would_pass(self):
        v = verdict("2024年12月31日工作簿明细显示甲公司50.0万元、乙公司30.0万元", self.c, self.cites, [P1])
        self.assertIn("DETAIL_NOT_PERMITTED", codes(v))
        message = next(f["message"] for f in v["findings"] if f["code"] == "DETAIL_NOT_PERMITTED")
        self.assertIn("未经调整", message)
        self.assertIn("800,000", message)          # the tab's own total the lines add up to, in yuan like the other messages
        self.assertEqual(sum(f["code"] == "DETAIL_NOT_PERMITTED" for f in v["findings"]), 1, "one refusal per period, not one per amount")

    def test_the_statement_does_not_excuse_detail_that_is_not_the_tabs_own_total(self):
        rows = [("甲公司", "detail", {P1: 500000, P2: 700000}), ("乙公司", "detail", {P1: 300000, P2: 300000}),
                ("Total", "total", {P1: 1000000, P2: 1000000})]
        c = build(rows, financials={P1: 1000000.0, P2: 1000000.0}, authority={P1: {"tab": 900000.0, "financials": 1000000.0}})
        v = verdict("2024年12月31日工作簿明细（未经调整）显示甲公司50.0万元、乙公司30.0万元", c,
                    [ref(c, P1, "甲公司"), ref(c, P1, "乙公司")], [P1])
        self.assertIn("DETAIL_NOT_PERMITTED", codes(v), "the lines add up to 80.0万, the tab's total says 90.0万: no basis to call them the tab's")

    def test_the_amounts_are_still_held_to_the_lines(self):
        v = verdict("2024年12月31日工作簿明细（未经调整）显示甲公司55.0万元、乙公司30.0万元", self.c, self.cites, [P1])
        self.assertNotEqual(v["verdict"], "verified")
        v = verdict("2024年12月31日工作簿明细（未经调整）显示甲公司30.0万元、乙公司50.0万元", self.c, self.cites, [P1])
        self.assertNotEqual(v["verdict"], "verified", "the two lines swapped")


class ThreeLinesThreePeriodsOneSentence(unittest.TestCase):
    """The 2026-11-17 trial's sentence: 3 lines x 3 periods, 分别 in two of three clauses, the first two years replaced by Financials
    (the tab's lines kept), the last period tied; every amount is right and the sentence says the lines are before the adjustments.
    Known gap, present before this class and not tested here: a 分别 series that names no line takes its lines by position, and the
    verifier does not check the order (two lines of one period written in each other's places still verify)."""
    Q0, Q1, Q2 = "2024-12-31", "2025-12-31", "2026-06-30"
    SENTENCE = ("工作簿中营业收入明细（未含审计调整）显示：2024年度租赁费363.1万元、物业费160.0万元、能耗收入67.4万元；"
                "2025年度分别为{r25}、{p25}、19.2万元；2026年1-6月分别为{r26}、65.3万元、28.6万元。")

    def setUp(self):
        Q0, Q1, Q2 = self.Q0, self.Q1, self.Q2
        rows = [("租赁费", "detail", {Q0: 3631100, Q1: 2301000, Q2: 1482700}), ("物业费", "detail", {Q0: 1600200, Q1: 1014000, Q2: 653400}),
                ("能耗收入", "detail", {Q0: 673700, Q1: 191700, Q2: 286200}), ("Total", "total", {Q0: 6000000, Q1: 3600000, Q2: 2422300})]
        self.c = build(rows, financials={Q0: 6000000.0, Q1: 3600000.0, Q2: 2422300.0}, periods=(Q0, Q1, Q2), account="营业收入",
                       authority={Q0: {"tab": 5905000.0, "financials": 6000000.0}, Q1: {"tab": 3506700.0, "financials": 3600000.0}})
        self.cites = [ref(self.c, q, line) for q in (Q0, Q1, Q2) for line in ("租赁费", "物业费", "能耗收入")]

    def check(self, text):
        return verdict(text, self.c, self.cites, [self.Q0, self.Q1, self.Q2])

    def test_the_sentence_as_the_writer_wrote_it_is_verified(self):
        v = self.check(self.SENTENCE.format(r25="230.1万元", p25="101.4万元", r26="148.3万元"))
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_the_same_sentence_without_the_statement_of_basis_is_refused_once_per_replaced_period(self):
        v = self.check(self.SENTENCE.format(r25="230.1万元", p25="101.4万元", r26="148.3万元").replace("（未含审计调整）", ""))
        refused = [f["message"] for f in v["findings"] if f["code"] == "DETAIL_NOT_PERMITTED"]
        self.assertEqual(len(refused), 2, refused)
        self.assertTrue(all("800,000" in m or "tab's own" in m for m in refused), refused)

    def test_an_amount_under_the_wrong_year_is_still_refused_with_the_statement_made(self):
        swapped = self.check(self.SENTENCE.format(r25="148.3万元", p25="101.4万元", r26="230.1万元"))
        self.assertIn("WRONG_PERIOD", codes(swapped))
        self.assertNotEqual(swapped["verdict"], "verified")


class TheRestAndTheMakeUp(unittest.TestCase):
    """2026-11-17, four books, 78 accounts. Three right sentences refused as SUM_STATED ("其余2项合计1.7万元" read as the total of the lines
    before it), one wrong one whose rest was a line the total already includes, and three unmarked sentences whose named lines were
    larger than the balance."""
    ROWS = [("甲", "detail", {P1: 5000000, P2: 5000000}), ("乙", "detail", {P1: 3000000, P2: 3000000}),
            ("丙", "detail", {P1: 1500000, P2: 1500000}), ("Total", "total", {P1: 9500000, P2: 9500000})]

    def setUp(self):
        self.c = build(self.ROWS, notes=[])
        self.cites = [ref(self.c, P2, "甲"), ref(self.c, P2, "乙"), ref(self.c, P2, "丙")]

    def check(self, text, c=None, cites=None):
        return verdict(text, c or self.c, cites if cites is not None else self.cites, [P2])

    def test_the_rest_is_what_is_left_of_the_total_after_the_lines_named(self):
        v = self.check("2025年12月31日其中甲500.0万元、乙300.0万元，其余合计150.0万元")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_a_rest_that_is_not_the_remainder_is_refused_with_the_figure_it_should_be(self):
        v = self.check("2025年12月31日其中甲500.0万元、乙300.0万元，其余合计100.0万元")
        self.assertTrue(codes(v) & {"REST_NOT_REMAINDER", "AMOUNT_UNMATCHED", "AMOUNT_ELSEWHERE"}, v["findings"])
        v = verdict("2025年12月31日其中甲500.0万元、乙300.0万元，其余合计300.0万元", self.c, self.cites, [P2])
        self.assertIn("REST_NOT_REMAINDER", codes(v), v["findings"])
        message = next(f["message"] for f in v["findings"] if f["code"] == "REST_NOT_REMAINDER")
        self.assertIn("150.00万元", message)

    def test_lines_in_a_bracket_are_parts_of_a_line_already_named(self):
        # the sentence of the trial: a parent, its parts in a bracket, then the rest
        rows = [("折旧", "detail", {P2: 8000000}), ("物管", "detail", {P2: 700000}), ("物业费", "detail", {P2: 500000}),
                ("保险费", "detail", {P2: 150000}), ("仓储", "detail", {P2: 20000}), ("Total", "total", {P2: 8720000})]
        c = build(rows, notes=[], periods=(P2,))
        cites = [ref(c, P2, x) for x in ("折旧", "物管", "物业费", "保险费", "仓储")]
        v = verdict("2025年12月31日折旧800.0万元，物管70.0万元（其中物业费50.0万元、保险费15.0万元），其余合计2.0万元", c, cites, [P2])
        self.assertNotIn("REST_NOT_REMAINDER", codes(v), v["findings"])
        self.assertNotIn("SUM_STATED", codes(v), v["findings"])

    def test_a_rest_given_as_a_line_the_total_already_includes_is_refused(self):
        # the tab's total is the three lines; an accumulated-depreciation line beside them is inside one of them, not a rest
        rows = [("房屋建筑物", "detail", {P2: 157064800}), ("室外工程", "detail", {P2: 5918000}), ("机械设备", "detail", {P2: 9240900}),
                ("累计折旧-室外工程", "detail", {P2: -1073600}), ("Total", "total", {P2: 172223700})]
        c = build(rows, notes=[], periods=(P2,), account="固定资产")
        cites = [ref(c, P2, x) for x in ("房屋建筑物", "室外工程", "机械设备", "累计折旧-室外工程")]
        v = verdict("2025年12月31日其中房屋建筑物1.57亿元、室外工程591.8万元、机械设备924.1万元，其余合计-107.4万元", c, cites, [P2])
        self.assertIn("REST_NOT_REMAINDER", codes(v), v["findings"])
        self.assertNotIn("SUM_STATED", codes(v), "the rest is not the total of the lines before it")

    def test_a_sentence_that_still_gives_a_total_of_the_lines_before_it_is_checked_as_before(self):
        v = self.check("2025年12月31日甲500.0万元，乙300.0万元，合计900.0万元")
        self.assertIn("SUM_STATED", codes(v), v["findings"])

    def test_named_lines_larger_than_the_balance_are_not_its_make_up(self):
        rows = [("仓库建造成本", "detail", {P2: 248662100}), ("土地价款", "detail", {P2: 58501600}), ("预提成本", "detail", {P2: 48600}),
                ("Total", "total", {P2: 48600})]            # the deck's balance; the tab's own total, before the adjustment, is 307,212,300
        c = build(rows, notes=[], periods=(P2,), account="在建工程", financials={P2: 48600.0},
                  authority={P2: {"tab": 307212300.0, "financials": 48600.0}})
        cites = [ref(c, P2, x) for x in ("仓库建造成本", "土地价款", "预提成本")]
        v = verdict("2025年12月31日余额4.9万元，主要为仓库建造成本24,866.2万元及土地价款5,850.2万元，另有预提成本4.9万元", c, cites + [ref(c, P2)], [P2])
        self.assertIn("COMPOSITION_EXCEEDS_BALANCE", codes(v), v["findings"])

    def test_naming_the_lines_that_offset_them_makes_the_sum_right(self):
        rows = [("正", "detail", {P2: 5700000}), ("负", "detail", {P2: -5300000}), ("小", "detail", {P2: 20000}), ("Total", "total", {P2: 420000})]
        c = build(rows, notes=[], periods=(P2,), account="应付账款")
        cites = [ref(c, P2, x) for x in ("正", "负", "小")]
        wrong = verdict("2025年12月31日余额42.0万元，主要为正570.0万元、小2.0万元", c, [cites[0], cites[2], ref(c, P2)], [P2])
        self.assertIn("COMPOSITION_EXCEEDS_BALANCE", codes(wrong), wrong["findings"])
        right = verdict("2025年12月31日余额42.0万元，主要为正570.0万元、小2.0万元，被负-530.0万元抵销", c, cites + [ref(c, P2)], [P2])
        self.assertNotIn("COMPOSITION_EXCEEDS_BALANCE", codes(right), right["findings"])

    def test_a_parent_and_the_lines_nested_in_it_are_not_counted_twice(self):
        rows = [("父项", "detail", {P2: 1000000}), ("子一", "detail", {P2: 600000}), ("子二", "detail", {P2: 400000}),
                ("乙", "detail", {P2: 500000}), ("Total", "total", {P2: 1500000})]
        c = build(rows, notes=[], periods=(P2,))
        cites = [ref(c, P2, x) for x in ("父项", "子一", "子二", "乙")]
        v = verdict("2025年12月31日余额150.0万元，主要为父项100.0万元（其中子一60.0万元、子二40.0万元）及乙50.0万元", c, cites + [ref(c, P2)], [P2])
        self.assertNotIn("COMPOSITION_EXCEEDS_BALANCE", codes(v), v["findings"])

    def test_lines_that_add_up_to_less_than_the_balance_are_not_refused(self):
        v = self.check("2025年12月31日主要为甲500.0万元、乙300.0万元", cites=self.cites[:2])
        self.assertNotIn("COMPOSITION_EXCEEDS_BALANCE", codes(v), v["findings"])
        self.assertEqual(v["verdict"], "verified", v["findings"])


class RefusalsOfRightSentencesInFourBooks(unittest.TestCase):
    """2026-11-17, the recheck of 78 accounts: sentences refused three rounds running that no rewrite could settle, because the
    verifier was wrong."""

    def test_a_currency_word_of_the_next_clause_is_not_this_amounts_currency(self):
        rows = [("银行存款-人民币户", "detail", {P2: 18203448}), ("银行存款-美元户", "detail", {P2: 0}), ("Total", "total", {P2: 18203448})]
        c = build(rows, notes=[], periods=(P2,), account="货币资金")
        cites = [ref(c, P2, "银行存款-人民币户"), ref(c, P2, "银行存款-美元户")]
        v = verdict("2025年12月31日其中银行存款-人民币户1,820.3万元，美元户无余额。", c, cites, [P2])
        self.assertEqual(v["verdict"], "verified", v["findings"])
        self.assertEqual(cl._currency_at("余额1,000万美元", 2, 8), "USD")
        self.assertEqual(cl._currency_at("折合美元1,000万元", 4, 11), "USD", "a currency word right before the amount is its own")
        self.assertEqual(cl._currency_at("美元户余额，1,000万元", 7, 13), "CNY")

    def test_a_note_figure_far_from_the_tabs_figure_is_not_a_rounding_of_it(self):
        # the note says the adjustment was 1,528.5万; the tab's line holds 1,521.5万 (0.46% away): two different amounts
        rows = [("待认证进项税额", "detail", {P1: -15215348, P2: -15215348}), ("Total", "total", {P1: -15215348, P2: -15215348})]
        notes = ["「2025」Audit ADJ#1：+1,528.5万元（调增）；调整说明：待抵扣进项税重分类；应交税金"]
        c = build(rows, notes=notes, account="应交税费")
        note_ref = next(n["ref"] for n in c.notes)
        v = verdict("2024年及2025年审计调整均涉及待抵扣进项税重分类调增应交税费1,528.5万元", c, [note_ref], [P1, P2])
        self.assertNotIn("NOTE_FIGURE_ROUNDED", codes(v), v["findings"])

    def test_a_note_that_rounded_the_tabs_figure_down_by_one_digit_is_still_caught(self):
        rows = [("在建工程明细", "detail", {P2: 187654321}), ("Total", "total", {P2: 187654321})]
        notes = ["「2025」在建工程余额1.87亿元，其中土地成本较多"]
        c = build(rows, notes=notes, periods=(P2,), account="在建工程")
        note_ref = next(n["ref"] for n in c.notes)
        v = verdict("2025年12月31日在建工程余额1.87亿元", c, [note_ref], [P2])
        self.assertIn("NOTE_FIGURE_ROUNDED", codes(v), v["findings"])

    def test_a_line_named_without_the_prefix_the_tab_gives_it_is_cited_by_its_figure(self):
        rows = [("无形资产-土地使用权-自用资产", "detail", {P2: 14502400}), ("累计摊销-土地使用权-自用资产", "detail", {P2: -1498600}),
                ("土地使用权-自用资产", "detail", {P2: 13003800}), ("Total", "total", {P2: 13003800})]
        c = build(rows, notes=[], periods=(P2,), account="无形资产")
        cites = [ref(c, P2, "无形资产-土地使用权-自用资产"), ref(c, P2, "累计摊销-土地使用权-自用资产")]
        v = verdict("2025年12月31日其中土地使用权-自用资产原值1,450.2万元，累计摊销149.9万元。", c, cites, [P2])
        self.assertNotIn("LINE_NOT_CITED", codes(v), v["findings"])

    def test_a_line_named_with_a_figure_and_not_cited_at_all_is_still_refused(self):
        rows = [("甲", "detail", {P2: 5000000}), ("乙", "detail", {P2: 3000000}), ("Total", "total", {P2: 8000000})]
        c = build(rows, notes=[], periods=(P2,))
        v = verdict("2025年12月31日其中乙300.0万元，甲500.0万元", c, [ref(c, P2, "甲")], [P2])
        self.assertTrue(codes(v), v["findings"])

    def test_lines_the_sentence_names_without_a_figure_count_when_it_cites_them(self):
        rows = [("仓库建造成本", "detail", {P2: 248662100}), ("土地价款", "detail", {P2: 58501600}), ("预提成本", "detail", {P2: 48600}),
                ("Total", "total", {P2: 48600})]
        c = build(rows, notes=[], periods=(P2,), account="在建工程", financials={P2: 48600.0},
                  authority={P2: {"tab": 307212300.0, "financials": 48600.0}})
        cites = [ref(c, P2, x) for x in ("仓库建造成本", "土地价款", "预提成本")] + [ref(c, P2)]
        v = verdict("2025年12月31日余额4.9万元，主要为仓库建造成本及土地相关成本，另有预提成本4.9万元", c, cites, [P2])
        self.assertIn("COMPOSITION_EXCEEDS_BALANCE", codes(v), v["findings"])


class SecondRoundOfTheFourBooks(unittest.TestCase):
    """2026-11-17, the new version on six books: eleven accounts not accepted, nine of them for a refusal the writer could not settle."""

    def test_zeros_written_as_bare_yuan_count_in_a_series_of_periods(self):
        Q = ("2023-12-31", "2024-12-31", "2025-12-31", "2026-06-30")
        rows = [("甲", "detail", {Q[0]: 0, Q[1]: 0, Q[2]: 2810900, Q[3]: 0}), ("Total", "total", {Q[0]: 0, Q[1]: 0, Q[2]: 2810900, Q[3]: 0})]
        c = build(rows, notes=[], periods=Q, account="应付账款")
        cites = [ref(c, q) for q in Q]
        head = "目标公司应付账款余额在2023年12月31日、2024年12月31日、2025年12月31日及2026年6月30日"
        ok = verdict(head + "分别为0元、0元、281.1万元和0元。", c, cites, list(Q))
        self.assertNotIn("WRONG_PERIOD", codes(ok), ok["findings"])
        bad = verdict(head + "分别为281.1万元、0元、0元和0元。", c, cites, list(Q))
        self.assertIn("WRONG_PERIOD", codes(bad), bad["findings"])

    def test_a_figure_a_hair_off_the_change_between_two_cited_lines_is_a_miss_with_the_change_named_not_a_unit_slip(self):
        rows = [("折旧", "detail", {P1: 15039700, P2: 14760300}), ("Total", "total", {P1: 15039700, P2: 14760300})]
        c = build(rows, notes=[], account="营业成本")
        cites = [ref(c, P1, "折旧"), ref(c, P2, "折旧")]
        v = verdict("2025年度折旧成本较2024年度减少28.0万元", c, cites, [P1, P2])
        self.assertIn("AMOUNT_UNMATCHED", codes(v), v["findings"])
        self.assertNotIn("UNIT_ERROR", codes(v))
        self.assertIn("27.94万元", next(f["message"] for f in v["findings"] if f["code"] == "AMOUNT_UNMATCHED"))
        slip = verdict("2025年度折旧成本较2024年度减少279.4万元", c, cites, [P1, P2])
        self.assertIn("UNIT_ERROR", codes(slip), "a real tenfold slip is still one")

    def test_the_rest_a_sentence_writes_needs_no_cited_figure_when_it_is_the_remainder(self):
        rows = [("甲", "detail", {P2: 5000000}), ("乙", "detail", {P2: 3000000}), ("丙", "detail", {P2: 1500000}), ("Total", "total", {P2: 9500000})]
        c = build(rows, notes=[], periods=(P2,))
        cites = [ref(c, P2, "甲"), ref(c, P2, "乙")]
        v = verdict("2025年12月31日其中甲500.0万元、乙300.0万元，其余项目合计150.0万元", c, cites, [P2])
        self.assertEqual(v["verdict"], "verified", v["findings"])
        bad = verdict("2025年12月31日其中甲500.0万元、乙300.0万元，其余项目合计100.0万元", c, cites, [P2])
        self.assertTrue(codes(bad), bad["findings"])

    def test_a_refusal_for_an_uncited_figure_points_at_the_period_the_sentence_is_about_and_at_a_note_that_states_it(self):
        rows = [("甲", "detail", {P1: 3850000, P2: 3850000}), ("乙", "detail", {P1: 150000, P2: 150000}), ("Total", "total", {P1: 4000000, P2: 4000000})]
        c = build(rows, notes=[], account="其他应付款")
        v = verdict("2025年12月31日其中甲385.0万元", c, [ref(c, P2)], [P2])
        message = next(f["message"] for f in v["findings"] if f["code"] == "AMOUNT_ELSEWHERE")
        self.assertIn(ref(c, P2, "甲"), message, "the 2025 line, not the 2024 one with the same figure")
        notes = ["「2024」Audit ADJ#8：-5.1万元（调减）（对方科目：毛利、管理费用）；调整说明：管理服务收入与费用net处理"]
        rows2 = [("管理咨询服务费", "detail", {P1: 51300, P2: 0}), ("租赁费", "detail", {P1: 1000000, P2: 0}), ("Total", "total", {P1: 1051300, P2: 0})]
        c2 = build(rows2, notes=notes, account="营业收入")
        v2 = verdict("2024年12月31日审计调整调减5.1万元", c2, [ref(c2, P1)], [P1])
        m2 = next(f["message"] for f in v2["findings"] if f["code"] == "AMOUNT_ELSEWHERE")
        self.assertIn("note N", m2)
        self.assertIn("cite the one the sentence means", m2)

    def test_a_group_line_named_without_a_figure_is_cited_when_its_accounts_are(self):
        rows = [("银行存款-人民币户", "detail", {P2: 5000000}), ("甲银行0555", "detail", {P2: 3000000}), ("乙银行0016", "detail", {P2: 2000000}),
                ("Total", "total", {P2: 5000000})]
        c = build(rows, notes=[], periods=(P2,), account="货币资金")
        cites = [ref(c, P2, "甲银行0555"), ref(c, P2, "乙银行0016")]
        v = verdict("2025年12月31日主要为银行存款-人民币户，其中甲银行0555账户300.0万元，乙银行0016账户200.0万元", c, cites, [P2])
        self.assertNotIn("LINE_NOT_CITED", codes(v), v["findings"])

    def test_parts_written_in_a_bracket_or_named_under_a_line_in_the_cited_list_are_not_counted_twice(self):
        rows = [("管理费用-行政", "detail", {P2: 155300}), ("管理费用-行政-Leasing", "detail", {P2: 60700}),
                ("管理费用-行政-AMF", "detail", {P2: 49100}), ("管理层调整", "detail", {P2: 142100}), ("Total", "total", {P2: 297400})]
        c = build(rows, notes=[], periods=(P2,), account="管理费用")
        cites = [ref(c, P2, x) for x in ("管理费用-行政", "管理费用-行政-Leasing", "管理费用-行政-AMF", "管理层调整")]
        v = verdict("2025年12月31日主要明细为行政15.5万元（其中Leasing 6.1万元、AMF 4.9万元），另有管理层调整14.2万元", c, cites, [P2])
        self.assertNotIn("COMPOSITION_EXCEEDS_BALANCE", codes(v), v["findings"])

    def test_the_refusal_of_a_make_up_over_an_adjusted_balance_says_what_the_tab_totalled(self):
        rows = [("仓库建造成本", "detail", {P2: 248662100}), ("土地价款", "detail", {P2: 58501600}), ("预提成本", "detail", {P2: 48600}),
                ("Total", "total", {P2: 48600})]
        c = build(rows, notes=[], periods=(P2,), account="在建工程", financials={P2: 48600.0},
                  authority={P2: {"tab": 307212300.0, "financials": 48600.0}})
        cites = [ref(c, P2, x) for x in ("仓库建造成本", "土地价款", "预提成本")] + [ref(c, P2)]
        v = verdict("2025年12月31日余额4.9万元，主要为仓库建造成本及土地相关成本，另有预提成本4.9万元", c, cites, [P2])
        message = next(f["message"] for f in v["findings"] if f["code"] == "COMPOSITION_EXCEEDS_BALANCE")
        self.assertIn("the tab's own total", message)
        self.assertIn("30,721.23万元", message)


class ThirdRoundOfTheSixBooks(unittest.TestCase):
    """2026-11-17, the version after the second fixes, on the same six books: the refusals the writer could not settle again."""
    Q = ("2024-12-31", "2025-12-31", "2026-06-30")

    def test_amounts_in_a_bracket_after_a_series_of_the_periods_are_that_series_again(self):
        Q = self.Q
        rows = [("物管", "detail", {Q[0]: 1791900, Q[1]: 1552600, Q[2]: 738600}), ("物管-物业费", "detail", {Q[0]: 1081100, Q[1]: 1073900, Q[2]: 475500}),
                ("Total", "total", {Q[0]: 1791900, Q[1]: 1552600, Q[2]: 738600})]
        c = build(rows, notes=[], periods=Q, account="营业成本")
        cites = [ref(c, q, x) for x in ("物管", "物管-物业费") for q in Q]
        head = "2024年度、2025年度及2026年1-6月物管成本分别为179.2万元、155.3万元和73.9万元，其中物业费为主要子项"
        ok = verdict(head + "（108.1万元、107.4万元、47.6万元）。", c, cites, list(Q))
        self.assertNotIn("WRONG_PERIOD", codes(ok), ok["findings"])
        swapped = verdict(head + "（47.6万元、107.4万元、108.1万元）。", c, cites, list(Q))
        self.assertIn("WRONG_PERIOD", codes(swapped), swapped["findings"])

    def test_a_period_named_after_the_series_starts_the_next_statement(self):
        rows = [("税金", "detail", {P1: 3042000, P2: 3154600}), ("Total", "total", {P1: 3042000, P2: 3154600})]
        c = build(rows, notes=[], account="税金及附加")
        d = cl.derive_movement(c, P1, P2)
        cites = [ref(c, P1), ref(c, P2), d["ref"]]
        ok = verdict("2024年度和2025年度税金及附加分别为304.2万元和315.5万元，2025年度较上年增加11.3万元。", c, cites, [P1, P2])
        self.assertNotIn("WRONG_PERIOD", codes(ok), ok["findings"])
        swapped = verdict("2024年度和2025年度税金及附加分别为315.5万元和304.2万元，2025年度较上年增加11.3万元。", c, cites, [P1, P2])
        self.assertIn("WRONG_PERIOD", codes(swapped), swapped["findings"])

    def test_an_amount_written_right_after_a_short_form_of_the_cited_lines_name_is_that_lines(self):
        rows = [("仓储服务", "detail", {P2: 503764}), ("C0229华东星河实业有限公司", "detail", {P2: 162800}),
                ("C0301北辰冷链（南方）有限公司", "detail", {P2: 189300}), ("Total", "total", {P2: 503764})]
        c = build(rows, notes=[], periods=(P2,), account="预收款项")
        cites = [ref(c, P2, "仓储服务"), ref(c, P2, "C0229华东星河实业有限公司"), ref(c, P2, "C0301北辰冷链（南方）有限公司")]
        v = verdict("2025年12月31日主要为仓储服务预收，其中华东星河16.3万元、北辰冷链18.9万元。", c, cites, [P2])
        self.assertNotIn("WRONG_LINE", codes(v), v["findings"])
        parent = verdict("2025年12月31日仓储服务16.3万元", c, [ref(c, P2, "仓储服务"), ref(c, P2, "C0229华东星河实业有限公司")], [P2])
        self.assertIn("WRONG_LINE", codes(parent), "a child's figure written under its parent's name is still the parent's WRONG_LINE")

    def test_a_range_of_periods_names_the_period_inside_it(self):
        Q = self.Q
        rows = [("实收资本", "detail", {q: 96537200 for q in Q}), ("Total", "total", {q: 96537200 for q in Q})]
        c = build(rows, notes=[], periods=Q, account="实收资本")
        cl.standard_derived(c)
        cites = [ref(c, q) for q in Q] + [d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT]
        v = verdict("2024年12月31日至2026年6月30日，实收资本各期均为9,653.7万元，无变动。", c, cites, list(Q))
        self.assertNotIn("MOVEMENT_END_UNSTATED", codes(v), v["findings"])
        rows2 = [("甲", "detail", {q: 1000000 + i * 100000 for i, q in enumerate(Q)}), ("Total", "total", {q: 1000000 + i * 100000 for i, q in enumerate(Q)})]
        c2 = build(rows2, notes=[], periods=Q, account="其他应收款")
        cl.standard_derived(c2)
        first = next(d for d in c2.derived if d.get("kind") == cl.KIND_MOVEMENT and d["periods"][-1] == Q[1])
        bad = verdict("较2024年末增加10.0万元", c2, [first["ref"]], list(Q))
        message = next(f["message"] for f in bad["findings"] if f["code"] == "MOVEMENT_END_UNSTATED")
        self.assertIn("2025年末较2024年末", message)

    def test_the_current_period_and_the_change_from_an_earlier_one_are_the_latest_period(self):
        P3 = "2026-06-30"
        rows = [("期初未分配利润", "detail", {P2: 5000000, P3: 5000000}), ("当期净利润", "detail", {P2: 0, P3: -1876000}),
                ("Total", "total", {P2: 5000000, P3: 3124000})]
        c = build(rows, notes=[], periods=(P2, P3), account="未分配利润")
        cl.standard_derived(c)
        d = next(x for x in c.derived if x.get("kind") == cl.KIND_MOVEMENT)
        v = verdict("较2025年末减少187.6万元，主要系当期净利润-187.6万元", c, [d["ref"], ref(c, P3, "当期净利润")], [P2, P3])
        self.assertNotIn("PERIOD_UNBOUND", {f["code"] for f in v["findings"]}, v["findings"])

    def test_a_named_line_without_a_cited_figure_is_refused_with_the_figure_to_cite(self):
        rows = [("银行存款-人民币户", "detail", {P2: 7057600}), ("管理层调整", "detail", {P2: 3366700}), ("Total", "total", {P2: 7057600})]
        c = build(rows, notes=[], periods=(P2,), account="货币资金")
        v = verdict("2025年12月31日主要为银行存款-人民币户，其中含管理层调整336.7万元。", c, [ref(c, P2), ref(c, P2, "管理层调整")], [P2])
        message = next(f["message"] for f in v["findings"] if f["code"] == "LINE_NOT_CITED")
        self.assertIn(ref(c, P2, "银行存款-人民币户"), message)

    def test_a_period_the_claim_does_not_declare_is_refused_with_the_figure_to_cite(self):
        c = build(notes=[])
        v = verdict("2025年12月31日余额130.0万元，高于2024年末", c, [ref(c, P2)], [P2])
        message = next(f["message"] for f in v["findings"] if f["code"] == "WRONG_PERIOD")
        self.assertIn(ref(c, P1), message)
        self.assertIn("periods", message)

    def test_a_movement_between_periods_of_unequal_length_is_refused_with_what_to_write_instead(self):
        d = {"ref": "D9", "kind": cl.KIND_MOVEMENT, "periods": [P1, P2], "invalid_reason": "income-statement periods differ in length"}
        self.assertIn("do not compare a part-year figure with a year", cl._movement_remedy(build(notes=[]), d))


class FourthRoundOfTheSixBooks(unittest.TestCase):
    """2026-11-17, third paid run of the six books: the refusals of right sentences that were left after the second fixes."""
    Q = ("2024-12-31", "2025-12-31", "2026-06-30")

    def periods_of(self, text):
        mentions = cl.period_mentions(text)
        return [(sp["written"], (cl.attached_period(text, sp["start"], sp["end"], mentions) or {}).get("text"))
                for sp in cl.text_amounts(text)]

    def test_the_same_period_is_the_period_of_the_sentence_and_not_a_date_named_on_the_way(self):
        """A client deck was blocked by one right sentence (2026-12-11): 同期 after a clause that gave a start date was read under that date."""
        got = dict(self.periods_of("2026年1月分别为102.8万元和10.3万元，均自2024年3月起计提；同期物业管理费9.6万元。"))
        self.assertEqual((got["102.8万元"], got["10.3万元"], got["9.6万元"]), ("2026年1月", "2026年1月", "2026年1月"))
        again = dict(self.periods_of("2025年度收入为500万元，较2024年度增加20万元；同期成本为300万元。"))
        self.assertEqual(again["300万元"], "2025年", "the period the sentence began with, not the one it compared with")
        last_year = dict(self.periods_of("2025年度费用为233.4万元，较2024年度增加；上年同期为30.9万元。"))
        self.assertNotEqual(last_year["30.9万元"], "2025年度", "上年同期 is the earlier period and was never this rule's")

    def test_the_same_period_is_the_nearest_period_written_and_not_a_date_something_began_on(self):
        """A review of fc289d7: taking the earliest mention read "2024年度…，2025年度…，同期物业管理费103.2万元" under 2024, and a period that names its
        own 同期 ("2024年同期") was read under the first period of the sentence."""
        got = dict(self.periods_of("2024年度营业成本为1,253.3万元，2025年度营业成本为1,529.6万元，同期物业管理费为103.2万元。"))
        self.assertEqual(got["103.2万元"], "2025年")
        own = dict(self.periods_of("2026年1月营业成本为130.1万元，而2024年同期物业管理费为106.2万元。"))
        self.assertEqual(own["106.2万元"], "2024年", "the amount written after a period that says 同期 itself is of that period")
        began = dict(self.periods_of("自2024年3月起计提；2026年1月为102.8万元，同期物业管理费9.6万元。"))
        self.assertEqual(began["9.6万元"], "2026年1月")

    def test_a_year_written_straight_before_its_amount_is_a_period_and_an_unlabelled_bracket_after_three_of_them_repeats_them(self):
        text = "物管成本中，能耗费为主要项目（2024年312.2万元、2025年330.7万元、2026年1-6月115.4万元），物业费（142.7万元、139.1万元、64.3万元）"
        got = dict(self.periods_of(text))
        self.assertEqual(got["312.2万元"], "2024年")
        self.assertEqual(got["330.7万元"], "2025年")
        self.assertEqual([got["142.7万元"], got["139.1万元"], got["64.3万元"]], ["2024年", "2025年", "2026年1-6月"])

    def test_a_range_of_years_before_a_run_of_amounts_gives_a_year_to_each(self):
        text = "2024年示意性调整减少34.77万元；2023-2025年各年调减股东借款利息代扣税金44.2万、45.8万、45.8万元。"
        got = [p for _w, p in self.periods_of(text)]
        self.assertEqual(got[1:], ["2023年", "2024年", "2025年"])

    def test_lines_put_under_another_by_a_marker_are_not_counted_with_it(self):
        P = P2
        rows = [("押金", "detail", {P: 1223400}), ("甲公司", "detail", {P: 415600}), ("乙公司", "detail", {P: 336200}),
                ("其他", "detail", {P: 99100}), ("Total", "total", {P: 1322500})]
        c = build(rows, notes=[], periods=(P,), account="其他应付款")
        cites = [ref(c, P, x) for x in ("押金", "甲公司", "乙公司")]
        ok = verdict("2025年12月31日其中押金122.3万元，主要为甲公司41.6万元、乙公司33.6万元等供应商保证金", c, cites, [P])
        self.assertNotIn("COMPOSITION_EXCEEDS_BALANCE", codes(ok), ok["findings"])
        rows2 = [("押金", "detail", {P: 1223400}), ("甲公司", "detail", {P: 800000}), ("乙公司", "detail", {P: 700000}),
                 ("其他", "detail", {P: 99100}), ("Total", "total", {P: 1322500})]
        c2 = build(rows2, notes=[], periods=(P,), account="其他应付款")
        cites2 = [ref(c2, P, x) for x in ("押金", "甲公司", "乙公司")]
        bad = verdict("2025年12月31日其中押金122.3万元，主要为甲公司80.0万元、乙公司70.0万元", c2, cites2, [P])
        self.assertIn("COMPOSITION_EXCEEDS_BALANCE", codes(bad), bad["findings"])

    def test_the_total_a_bracket_after_it_lists_is_not_the_total_of_the_lines_before_it(self):
        P = P2
        rows = [("房屋", "detail", {P: 50000000}), ("设备", "detail", {P: 10000000}), ("累计折旧-房屋", "detail", {P: -1500000}),
                ("累计折旧-设备", "detail", {P: -300000}), ("Total", "total", {P: 58200000})]
        c = build(rows, notes=[], periods=(P,), account="固定资产")
        cites = [ref(c, P, x) for x in ("房屋", "设备", "累计折旧-房屋", "累计折旧-设备")]
        ok = verdict("2025年12月31日其中房屋5000.0万元、设备1000.0万元，累计折旧合计180.0万元（房屋150.0万元、设备30.0万元）", c, cites, [P])
        self.assertNotIn("SUM_STATED", codes(ok), ok["findings"])
        bad = verdict("2025年12月31日其中房屋5000.0万元、设备1000.0万元，累计折旧合计200.0万元（房屋150.0万元、设备30.0万元）", c, cites, [P])
        self.assertIn("SUM_STATED", codes(bad), bad["findings"])

    def test_a_cited_difference_lets_the_sentence_quote_the_two_totals_it_is_the_difference_of(self):
        rows = [("Total", "total", {P1: 0})]
        c = build(rows, notes=[], periods=(P1,), account="营业成本", financials={P1: -2403667.0})
        d = cl.derive_difference(c, P1)
        v = verdict("2024年度营业成本按财务口径为-240.4万元，与底稿差异240.4万元", c, [d["ref"]], [P1], "difference")
        self.assertNotIn("SIGN_ERROR", codes(v), v["findings"])
        self.assertNotIn("AMOUNT_ELSEWHERE", codes(v), v["findings"])
        rows2 = [("Total", "total", {P1: 0})]
        c2 = build(rows2, notes=[], periods=(P1,), account="实收资本", financials={P1: 96537209.0})
        d2 = cl.derive_difference(c2, P1)
        fin = next(f["ref"] for f in c2.facts if f["period"] == P1 and f["basis"] == ec.BASIS_FINANCIALS)
        v2 = verdict("2024年12月31日实收资本按财务报表为9,653.7万元，与底稿差异为-9,653.7万元", c2, [fin, d2["ref"]], [P1], "difference")
        self.assertNotIn("SIGN_ERROR", codes(v2), v2["findings"])

    def test_a_nil_word_is_about_the_period_written_before_it_and_the_refusal_says_what_the_balance_is(self):
        rows = [("甲公司", "detail", {P1: 500000, P2: 0}), ("乙公司", "detail", {P1: 300000, P2: 0}), ("Total", "total", {P1: 1000000, P2: 0})]
        c = build(rows, notes=[], financials={P1: 1000000.0, P2: 0.0}, authority={P1: {"tab": 800000.0, "financials": 1000000.0}})
        ok = verdict("2025年12月31日该科目无余额，2024年12月31日余额100.0万元", c, [ref(c, P1), ref(c, P2)], [P1, P2])
        self.assertNotIn("NIL_NOT_PERMITTED", codes(ok), ok["findings"])
        bad = verdict("2024年12月31日该科目无余额", c, [ref(c, P1)], [P1])
        message = next(f["message"] for f in bad["findings"] if f["code"] == "NIL_NOT_PERMITTED")
        self.assertIn("100.00万元", message)

    def test_a_figure_a_few_percent_off_a_cited_one_names_it(self):
        rows = [("甲", "detail", {P1: 259212400, P2: 273679700}), ("Total", "total", {P1: 259212400, P2: 273679700})]
        c = build(rows, notes=[], account="固定资产")
        d = cl.derive_movement(c, P1, P2)
        v = verdict("较2024年末的2.59亿元增加0.15亿元", c, [ref(c, P1), d["ref"]], [P1, P2])
        message = next(f["message"] for f in v["findings"] if f["code"] == "AMOUNT_UNMATCHED")
        self.assertIn(d["ref"], message)


class WriterShapes(unittest.TestCase):
    """A book's own figures written in the shapes writers use (claim_shapes.py): every correct sentence must be verified and its twin
    with the figures under the wrong period must not. A new book runs the same generator over its accounts (claim_shapes.py <book>)."""
    Y = ("2022-12-31", "2023-12-31", "2024-12-31", "2025-12-31")
    Q = ("2024-12-31", "2025-12-31", "2026-06-30")

    def contracts(self):
        Y, Q = self.Y, self.Q
        out = {}
        rows = [("银行存款", "detail", dict(zip(Q, (5000000, 5600000, 6100000)))), ("甲行0123账户", "detail", dict(zip(Q, (3000000, 3300000, 3500000)))),
                ("乙行0456账户", "detail", dict(zip(Q, (2000000, 2300000, 2600000)))), ("其他货币资金", "detail", dict(zip(Q, (800000, 900000, 1500000)))),
                ("Total", "total", dict(zip(Q, (5800000, 6500000, 7600000))))]
        out["nested"] = build(rows, notes=[], periods=Q, account="货币资金")
        rows = [("甲", "detail", dict(zip(Q, (4100000, 4300000, 4700000)))), ("乙", "detail", dict(zip(Q, (2200000, 2900000, 2500000)))),
                ("丙", "detail", dict(zip(Q, (900000, 700000, 1100000)))), ("丁", "detail", dict(zip(Q, (300000, 450000, 120000)))),
                ("Total", "total", dict(zip(Q, (7500000, 8350000, 8420000))))]
        out["flat"] = build(rows, notes=[], periods=Q, account="应付账款")
        rows = [("租赁费", "detail", dict(zip(Y, (6400000, 6900000, 7700000, 8100000)))), ("物业费", "detail", dict(zip(Y, (2700000, 2800000, 3400000, 3600000)))),
                ("Total", "total", dict(zip(Y, (9100000, 9700000, 11100000, 11700000))))]
        out["income"] = build(rows, notes=[], periods=Y, account="营业收入", statement="IS")
        rows = [("甲", "detail", dict(zip(Q, (0, 0, 2810900)))), ("Total", "total", dict(zip(Q, (0, 0, 2810900))))]
        out["nil_then_not"] = build(rows, notes=[], periods=Q, account="应付账款")
        rows = [("甲", "detail", dict(zip(Q, (20, 1783, 161)))), ("Total", "total", dict(zip(Q, (20, 1783, 161))))]
        out["small_yuan"] = build(rows, notes=[], periods=Q, account="其他收益")
        rows = [("仓储服务", "detail", dict(zip(Q, (503764, 603764, 703764)))), ("C0229华东星河实业有限公司", "detail", dict(zip(Q, (162800, 172800, 182800)))),
                ("C0301北辰冷链（南方）有限公司", "detail", dict(zip(Q, (189300, 199300, 209300)))), ("Total", "total", dict(zip(Q, (503764, 603764, 703764))))]
        out["counterparties"] = build(rows, notes=[], periods=Q, account="预收款项")
        rows = [("银行存款", "detail", dict(zip(Q, (9000000, 9500000, 9900000)))), ("透支账户", "detail", dict(zip(Q, (-1200000, -1300000, -1100000)))),
                ("Total", "total", dict(zip(Q, (7800000, 8200000, 8800000))))]
        out["negative"] = build(rows, notes=[], periods=Q, account="货币资金")
        rows = [("甲", "detail", dict(zip(Q, (500000, 500000, 700000)))), ("乙", "detail", dict(zip(Q, (300000, 300000, 600000)))),
                ("Total", "total", dict(zip(Q, (800000, 800000, 1300000))))]
        rows = [("房屋建筑物", "detail", dict(zip(Q, (196751500, 201000000, 205500000)))), ("机械设备", "detail", dict(zip(Q, (6835600, 7100000, 7400000)))),
                ("Total", "total", dict(zip(Q, (203587100, 208100000, 212900000))))]
        out["in_yi"] = build(rows, notes=[], periods=Q, account="固定资产")
        out["replaced"] = build(rows, notes=[], periods=Q, account="其他应收款", financials={Q[0]: 1000000.0, Q[1]: 800000.0, Q[2]: 1300000.0},
                                authority={Q[0]: {"tab": 800000.0, "financials": 1000000.0}})
        return out

    def test_every_shape_a_writer_uses_is_verified_when_right_and_refused_when_the_periods_are_swapped(self):
        import claim_shapes
        rows = []
        for key, c in self.contracts().items():
            rows += [dict(r, account=key) for r in claim_shapes.evaluate(c, cl, {c.account: c})]
        lines, faults = claim_shapes.summarise(rows, show=20)
        self.assertGreaterEqual(len({r["shape"] for r in rows}), 9, "the synthetic books must exercise most shapes\n" + "\n".join(lines))
        self.assertEqual(faults, 0, "\n" + "\n".join(lines) + "\n" + "\n".join(
            f"{r['account']}: {r['kind']}:{r['shape']} {r['text']} {r['codes']}" for r in rows if (r["kind"] == "CORRECT") == (not r["ok"])))


class ReadingChecks(unittest.TestCase):
    """The agent reads a sentence the verifier refused for how it read the prose; Python holds that reading to the evidence
    (claims.check_reading) and a reading that holds clears only the refusals about reading (claims.JUDGEABLE)."""
    Q = ("2024-12-31", "2025-12-31", "2026-06-30")

    def setUp(self):
        Q = self.Q
        rows = [("物管", "detail", dict(zip(Q, (1791900, 1552600, 738600)))), ("物管-物业费", "detail", dict(zip(Q, (1081100, 1073900, 475500)))),
                ("Total", "total", dict(zip(Q, (1791900, 1552600, 738600))))]
        self.c = build(rows, notes=[], periods=Q, account="营业成本")
        self.text = "2024年度、2025年度及2026年1-6月物管成本分别为179.2万元、155.3万元和73.9万元，其中物业费为主要项目（108.1万元、107.4万元、47.6万元）"
        self.cites = [ref(self.c, q, x) for x in ("物管", "物管-物业费") for q in Q]
        self.claim = {"account": "营业成本", "text": self.text, "periods": list(Q), "cites": self.cites}

    def reading(self, swap_last=False, line_words="物管"):
        Q, c = self.Q, self.c
        labels = ["2024年度", "2025年度", "2026年1-6月"]
        out = []
        for i, (written, q) in enumerate(zip(("179.2万元", "155.3万元", "73.9万元"), Q)):
            # the line's name as the sentence writes it inside 物管成本 (until the third review of 2026-12-20 the reading's words were 物管成本: line words
            # are now the line's name or a short name the rules know, ReadingsHeldToWhatTheRulesAdmit). The words the sentence writes it under, 物管成本, hold the
            # name again since the third feedback of 2026-12-21 (N3): test_a_reading_that_copies_the_words_the_sentence_writes_a_line_under_holds
            out.append({"written": written, "ref": ref(c, q, "物管"), "under_period": labels[i], "under_line": line_words, "role": "balance", "of": ""})
        for i, (written, q) in enumerate(zip(("108.1万元", "107.4万元", "47.6万元"), Q)):
            out.append({"written": written, "ref": ref(c, q, "物管-物业费"), "under_period": labels[i], "under_line": "物业费", "role": "subpart",
                        "of": ("179.2万元", "155.3万元", "73.9万元")[i]})
        if swap_last:
            out[5]["ref"], out[5]["under_period"] = ref(c, Q[0], "物管-物业费"), labels[0]
        return out

    def test_a_reading_that_holds_clears_and_the_claim_then_verifies_with_the_refusal_kept_as_information(self):
        ok, why = cl.check_reading(self.claim, self.reading(), {"营业成本": self.c})
        self.assertTrue(ok, why)

    def test_a_reading_that_copies_the_words_the_sentence_writes_a_line_under_holds(self):
        """物管成本 is what the sentence writes 物管's figures under (the third review's fixture before it was changed to 物管 to pass, 2026-12-20); a reading that copies it holds."""
        ok, why = cl.check_reading(self.claim, self.reading(line_words="物管成本"), {"营业成本": self.c})
        self.assertTrue(ok, why)

    def test_a_reading_that_puts_a_figure_on_another_fact_or_period_does_not_hold(self):
        ok, why = cl.check_reading(self.claim, self.reading(swap_last=True), {"营业成本": self.c})
        self.assertFalse(ok)
        wrong_value = self.reading()
        wrong_value[0]["ref"] = ref(self.c, self.Q[1], "物管")
        self.assertFalse(cl.check_reading(self.claim, wrong_value, {"营业成本": self.c})[0])

    def test_words_not_in_the_sentence_and_a_figure_nobody_read_do_not_hold(self):
        invented = self.reading()
        invented[0]["under_period"] = "2025年末"
        self.assertFalse(cl.check_reading(self.claim, invented, {"营业成本": self.c})[0])
        short = self.reading()[:-1]
        self.assertIn("47.6万元", cl.check_reading(self.claim, short, {"营业成本": self.c})[1])

    def test_the_arithmetic_of_the_roles_is_Pythons(self):
        Q = self.Q
        rows = [("甲", "detail", {Q[2]: 5000000}), ("乙", "detail", {Q[2]: 3000000}), ("丙", "detail", {Q[2]: 1500000}), ("Total", "total", {Q[2]: 9500000})]
        c = build(rows, notes=[], periods=(Q[2],), account="其他应付款")
        claim = {"account": "其他应付款", "text": "2026年6月30日其中甲500.0万元、乙300.0万元，其余项目合计150.0万元", "periods": [Q[2]],
                 "cites": [ref(c, Q[2], "甲"), ref(c, Q[2], "乙")]}
        read = [{"written": "500.0万元", "ref": ref(c, Q[2], "甲"), "under_period": "2026年6月30日", "under_line": "甲", "role": "part", "of": ""},
                {"written": "300.0万元", "ref": ref(c, Q[2], "乙"), "under_period": "2026年6月30日", "under_line": "乙", "role": "part", "of": ""},
                {"written": "150.0万元", "ref": "rest", "under_period": "2026年6月30日", "under_line": "", "role": "rest", "of": ""}]
        self.assertTrue(cl.check_reading(claim, read, {"其他应付款": c})[0])
        claim_bad = dict(claim, text=claim["text"].replace("150.0万元", "100.0万元"))
        read_bad = [dict(r, written="100.0万元") if r["role"] == "rest" else r for r in read]
        self.assertIn("the rest is", cl.check_reading(claim_bad, read_bad, {"其他应付款": c})[1])

    def test_a_faithful_judgement_clears_only_refusals_about_reading_never_a_figure_no_fact_has(self):
        """A reading clears the rules' misreading only while Python can hold it to the sentence again (2026-12-18): the reading is kept with the
        verdict and checked at every verification. Before, a bare {"verdict": "faithful"} cleared WRONG_PERIOD on a sentence whose year really was wrong."""
        from unittest import mock
        c = build(notes=[])
        good = {"account": c.account, "kind": "amount", "text": "2025年12月31日应收账款余额130.0万元", "periods": [P2], "cites": [ref(c, P2)]}
        reading = [{"written": "130.0万元", "ref": ref(c, P2), "under_period": "2025年12月31日", "under_line": "", "role": "balance", "of": ""}]
        misread = {"kind": "date", "year": 2024, "month": 12, "day": 31, "text": "2024年12月31日", "start": 0, "end": 0}
        with mock.patch.object(cl, "attached_period", return_value=misread):          # the rules put the figure under 2024
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(good, {c.account: c})))
            cleared = cl.verify_claim(dict(good, judged={"verdict": "faithful", "by": "x", "why": "", "figures": reading, "of": cl.judgement_key(good),
                                                         "evidence": cl.reading_basis(good, {c.account: c})}),
                                      {c.account: c})
            self.assertNotIn("WRONG_PERIOD", codes(cleared))
            self.assertIn("BINDING_JUDGED", {f["code"] for f in cleared["findings"]})
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(dict(good, judged={"verdict": "faithful", "by": "x", "why": "", "figures": reading}),
                                                               {c.account: c})),
                          "the same reading with no key binding it to the sentence (AUDIT.md P0) clears nothing")
            bare = dict(good, judged={"verdict": "faithful", "by": "x", "why": ""})
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(bare, {c.account: c})),
                          "a verdict with no reading behind it (a model's own claim JSON, a session saved before readings were kept) clears nothing")
        wrong_period = {"account": c.account, "kind": "amount", "text": "2024年12月31日应收账款余额130.0万元", "periods": [P2], "cites": [ref(c, P2)]}
        self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(wrong_period, {c.account: c})))
        facts_dates = [dict(reading[0], under_period="2024年12月31日")]
        self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(dict(wrong_period, judged={"verdict": "faithful", "by": "x", "why": "", "figures": facts_dates,
                                                                                    "of": cl.judgement_key(wrong_period)}),
                                                           {c.account: c})), "the year really is wrong: no reading holds")
        off = {"account": c.account, "kind": "amount", "text": "2025年12月31日应收账款余额131.0万元", "periods": [P2], "cites": [ref(c, P2)],
               "judged": {"verdict": "faithful", "by": "x", "why": "", "figures": [dict(reading[0], written="131.0万元")]}}
        off["judged"]["of"] = cl.judgement_key(off)
        self.assertIn("AMOUNT_UNMATCHED", codes(cl.verify_claim(off, {c.account: c})), "a figure no cited fact has is never cleared by a reading")


class ReadingHeldToItsPlace(unittest.TestCase):
    """docs/agentic-fdd/PLAN.md B (2026-12-18): a reading clears a refusal only when each figure is read once for each place it is written, under the period
    and line words written at that place, and a sum, a change or a rest is computed again from the cited facts. Each refused reading below held before
    (docs/agentic-fdd/checks/review_cases.py reproduced the swap, the figure written twice and the sum); each is next to a reading that must still hold."""

    def setUp(self):
        self.c = build(notes=[])                                     # 甲公司 60/70, 乙公司 40/30, 丙公司 0/30, total 100/130 (万元) at 2024 and 2025 year-end

    def claim(self, text, cites, periods=(P1, P2)):
        return {"account": self.c.account, "kind": "amount", "text": text, "periods": list(periods), "cites": list(cites)}

    @staticmethod
    def read(written, ref_, period, line="", role="balance", of=""):
        return {"written": written, "ref": ref_, "under_period": period, "under_line": line, "role": role, "of": of}

    def held(self, claim, reading):
        return cl.check_reading(claim, reading, {self.c.account: self.c})

    def test_two_years_swapped_do_not_hold_when_the_reader_copies_the_facts_dates(self):
        c, both = self.c, [ref(self.c, P1), ref(self.c, P2)]
        ok, why = self.held(self.claim("2024年末余额130.0万元，2025年末余额100.0万元", both),
                            [self.read("130.0万元", ref(c, P2), "2025年末"), self.read("100.0万元", ref(c, P1), "2024年末")])
        self.assertFalse(ok)
        self.assertIn("where it stands in the sentence", why)
        self.assertTrue(self.held(self.claim("2024年末余额100.0万元，2025年末余额130.0万元", both),
                                  [self.read("100.0万元", ref(c, P1), "2024年末"), self.read("130.0万元", ref(c, P2), "2025年末")])[0])
        self.assertFalse(self.held(self.claim("2024年末及2025年末余额分别为130.0万元及100.0万元", both),
                                   [self.read("130.0万元", ref(c, P2), "2025年末"), self.read("100.0万元", ref(c, P1), "2024年末")])[0], "分别: the first figure is the first period's")
        self.assertTrue(self.held(self.claim("2024年末及2025年末余额分别为100.0万元及130.0万元", both),
                                  [self.read("100.0万元", ref(c, P1), "2024年末"), self.read("130.0万元", ref(c, P2), "2025年末")])[0])

    def test_two_lines_swapped_do_not_hold(self):
        c = self.c
        lines = [ref(c, P2, "甲公司"), ref(c, P2, "乙公司")]
        swapped = [self.read("30.0万元", ref(c, P2, "乙公司"), "2025年末", "乙公司", "part"), self.read("70.0万元", ref(c, P2, "甲公司"), "2025年末", "甲公司", "part")]
        self.assertFalse(self.held(self.claim("2025年末甲公司30.0万元、乙公司70.0万元", lines, (P2,)), swapped)[0])
        self.assertFalse(self.held(self.claim("2025年末甲公司及乙公司分别为30.0万元及70.0万元", lines, (P2,)), swapped)[0])
        right = [self.read("70.0万元", ref(c, P2, "甲公司"), "2025年末", "甲公司", "part"), self.read("30.0万元", ref(c, P2, "乙公司"), "2025年末", "乙公司", "part")]
        self.assertTrue(self.held(self.claim("2025年末甲公司及乙公司分别为70.0万元及30.0万元", lines, (P2,)), right)[0])

    def test_a_figure_written_twice_is_read_twice(self):
        c = self.c
        claim = self.claim("2025年末余额130.0万元，与2025年末报表数130.0万元一致", [ref(c, P2)], (P2,))
        once = [self.read("130.0万元", ref(c, P2), "2025年末")]
        ok, why = self.held(claim, once)
        self.assertFalse(ok)
        self.assertIn("2. time", why)
        self.assertTrue(self.held(claim, once * 2)[0])

    def test_a_sum_is_the_sum_of_what_it_adds_up(self):
        c = self.c
        lines = [ref(c, P2, "甲公司"), ref(c, P2, "乙公司")]
        parts = [self.read("70.0万元", ref(c, P2, "甲公司"), "2025年末", "甲公司", "part"), self.read("30.0万元", ref(c, P2, "乙公司"), "2025年末", "乙公司", "part")]
        self.assertTrue(self.held(self.claim("2025年末甲公司70.0万元、乙公司30.0万元，合计100.0万元", lines, (P2,)), parts + [self.read("100.0万元", "sum", "2025年末", role="total")])[0])
        ok, why = self.held(self.claim("2025年末甲公司70.0万元、乙公司30.0万元，合计130.0万元", lines, (P2,)), parts + [self.read("130.0万元", "sum", "2025年末", role="total")])
        self.assertFalse(ok)
        self.assertIn("read as a sum", why)
        balances = self.claim("2024年末余额130万元，2025年末余额100万元", [ref(c, P1), ref(c, P2)])
        self.assertFalse(self.held(balances, [self.read("130万元", "sum", "2024年末", role="total"), self.read("100万元", "sum", "2025年末", role="total")])[0],
                         "a balance is not a sum Python never made")

    def test_a_change_is_computed_again_in_the_direction_written(self):
        c, both = self.c, [ref(self.c, P1), ref(self.c, P2)]
        balance = self.read("130.0万元", ref(c, P2), "2025年末")
        for words in ("2025年末", "2024年末"):                        # the end of the change, or the words at its place (较2024年末增加)
            self.assertTrue(self.held(self.claim("2025年末余额130.0万元，较2024年末增加30.0万元", both), [balance, self.read("30.0万元", "movement", words, role="change")])[0], words)
        self.assertFalse(self.held(self.claim("2025年末余额130.0万元，较2024年末减少30.0万元", both), [balance, self.read("30.0万元", "movement", "2024年末", role="change")])[0])
        self.assertFalse(self.held(self.claim("2025年末余额130.0万元，较2024年末增加40.0万元", both), [balance, self.read("40.0万元", "movement", "2025年末", role="change")])[0])
        q = (P1, P2, "2026-06-30")
        t = build([("甲", "detail", dict(zip(q, (1000000, 1300000, 1500000)))), ("Total", "total", dict(zip(q, (1000000, 1300000, 1500000))))], notes=[], periods=q)
        three = {"account": t.account, "text": "2026年6月末余额150.0万元，较2025年末增加30.0万元", "periods": list(q), "cites": [ref(t, p) for p in q]}
        self.assertFalse(cl.check_reading(three, [self.read("150.0万元", ref(t, q[2]), "2026年6月末"), self.read("30.0万元", "movement", "2025年末", role="change")], {t.account: t})[0],
                         "30.0万元 is the change from 2024 to 2025, not the one the sentence names")

    def test_a_negative_figure_is_not_a_positive_fact(self):
        c = self.c
        ok, why = self.held(self.claim("2025年末余额为-130.0万元", [ref(c, P2)], (P2,)), [self.read("-130.0万元", ref(c, P2), "2025年末")])
        self.assertFalse(ok)
        self.assertIn("negative", why)

    def test_a_flow_is_written_under_the_period_it_covers(self):
        q = (P1, P2)
        s = build([("主营业务收入", "detail", dict(zip(q, (1000000, 1300000)))), ("Total", "total", dict(zip(q, (1000000, 1300000))))],
                  notes=[], periods=q, account="营业收入", statement="IS", sheet="Rev")

        def held(text, words):
            claim = {"account": s.account, "kind": "amount", "text": text, "periods": [P2], "cites": [ref(s, P2)]}
            return cl.check_reading(claim, [self.read("130.0万元", ref(s, P2), words)], {s.account: s})
        self.assertTrue(held("2025年度营业收入为130.0万元", "2025年度")[0])
        self.assertTrue(held("截至2025年12月31日止年度营业收入为130.0万元", "2025年12月31日")[0])
        self.assertFalse(held("2025年12月31日营业收入为130.0万元", "2025年12月31日")[0], "a year's revenue at a balance date")


class ReadingProvesEachRefusal(unittest.TestCase):
    """docs/agentic-fdd/review/AUDIT.md P0 (2026-12-18): each refused reading below cleared its sentence before (the earlier ReadingHeldToItsPlace did
    not cover them), each is next to a reading that must still clear. A reading is bound to its sentence, account and cited facts, and it clears a
    refusal only by a proof of that refusal's kind (claims.PROOF_OF)."""

    MISREAD = {"kind": "date", "year": 2024, "month": 12, "day": 31, "text": "2024年12月31日", "start": 0, "end": 0}

    def setUp(self):
        self.c = build(notes=[])                                     # 甲公司 60/70, 乙公司 40/30, 丙公司 0/30, total 100/130 (万元)

    @staticmethod
    def read(written, ref_, period, line="", role="balance", of=""):
        return {"written": written, "ref": ref_, "under_period": period, "under_line": line, "role": role, "of": of}

    def claim(self, text, cites, periods=(P2,), contract=None):
        return {"account": (contract or self.c).account, "kind": "amount", "text": text, "periods": list(periods), "cites": list(cites)}

    def judged(self, claim, figures, contract=None, **extra):
        """The verdict after Python held the reading: bound to the claim, with what it read and what the cited facts said (a verdict without that
        record clears nothing since the second review of 2026-12-18, ReadingProvesTheFigureItIsAbout)."""
        contract = contract or self.c
        held = dict({"verdict": "faithful", "by": "x", "why": "", "figures": figures, "of": cl.judgement_key(claim),
                     "evidence": cl.reading_basis(claim, {contract.account: contract})}, **extra)
        return cl.verify_claim(dict(claim, judged=held), {contract.account: contract})

    def test_the_period_written_at_a_figure_is_read_and_read_whole(self):
        total = ref(self.c, P2)
        wrong_year = self.claim("2024年12月31日应收账款余额130.0万元", [total])
        empty = [self.read("130.0万元", total, "")]
        ok, why = cl.check_reading(wrong_year, empty, {self.c.account: self.c})
        self.assertFalse(ok)
        self.assertIn("names no period", why)
        self.assertEqual(self.judged(wrong_year, empty)["verdict"], "failed", "an empty period is no reading of 2024年12月31日")
        s = build([("主营业务收入", "detail", {P1: 1000000, P2: 1300000}), ("Total", "total", {P1: 1000000, P2: 1300000})], notes=[], account="营业收入",
                  statement="IS", sheet="Rev")
        at_date = self.claim("2025年12月31日营业收入为130万元", [ref(s, P2)], contract=s)
        year_only = [self.read("130万元", ref(s, P2), "2025年")]
        self.assertFalse(cl.check_reading(at_date, year_only, {s.account: s})[0], "'2025年' is a part of the date written, not its reading")
        self.assertIn("FLOW_AS_BALANCE_DATE", codes(self.judged(at_date, year_only, contract=s)))
        over_year = self.claim("2025年度营业收入为130万元", [ref(s, P2)], contract=s)
        self.assertTrue(cl.check_reading(over_year, [self.read("130万元", ref(s, P2), "2025年度")], {s.account: s})[0])
        right = self.claim("2025年12月31日应收账款余额130.0万元", [total])
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):    # the rules put the figure under 2024
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(right, {self.c.account: self.c})))
            self.assertEqual(self.judged(right, [self.read("130.0万元", total, "2025年12月31日")])["verdict"], "verified")

    def test_line_words_name_the_cited_line_and_no_other(self):
        a, b = ref(self.c, P2, "甲公司"), ref(self.c, P2, "乙公司")
        claim = self.claim("2025年末乙公司余额70万元", [a, b])
        self.assertIn("WRONG_LINE", codes(cl.verify_claim(claim, {self.c.account: self.c})))
        generic = [self.read("70万元", a, "2025年末", "公司")]
        ok, why = cl.check_reading(claim, generic, {self.c.account: self.c})
        self.assertFalse(ok)
        # until the third review of 2026-12-20 refused as naming 乙公司 "as closely as" 甲公司; '公司' is now no name of 甲公司 at all, which is checked first
        self.assertIn("not that line's name", why)
        self.assertIn("WRONG_LINE", codes(self.judged(claim, generic)), "'公司' names 甲公司, 乙公司 and 丙公司 alike")
        own = self.claim("2025年末乙公司余额30万元", [a, b])
        self.assertTrue(cl.check_reading(own, [self.read("30万元", b, "2025年末", "乙公司")], {self.c.account: self.c})[0])

    def test_a_figure_after_heji_is_the_sum_of_what_is_written_before_it_whatever_the_reader_calls_it(self):
        c = self.c
        a, b, d, total = ref(c, P2, "甲公司"), ref(c, P2, "乙公司"), ref(c, P2, "丙公司"), ref(c, P2)
        wrong = self.claim("2025年末甲公司70万元、乙公司30万元，合计130万元", [a, b, total])
        as_balance = [self.read("70万元", a, "2025年末", "甲公司", "part"), self.read("30万元", b, "2025年末", "乙公司", "part"),
                      self.read("130万元", total, "2025年末", role="total")]
        self.assertIn("SUM_STATED", codes(cl.verify_claim(wrong, {c.account: c})))
        ok, why = cl.check_reading(wrong, as_balance, {c.account: c})
        self.assertFalse(ok)
        self.assertIn("written as the sum", why)
        self.assertIn("SUM_STATED", codes(self.judged(wrong, as_balance)), "the balance it equals does not make 70 and 30 add up to 130")
        # the rule counts the balance written first as one of the parts (260 against 130): a reading Python computes again clears that
        right = self.claim("2025年末余额130万元，其中甲公司70万元、乙公司30万元、丙公司30万元，合计130万元", [a, b, d, total])
        self.assertIn("SUM_STATED", codes(cl.verify_claim(right, {c.account: c})))
        figures = [self.read("130万元", total, "2025年末"), self.read("70万元", a, "2025年末", "甲公司", "part"),
                   self.read("30万元", b, "2025年末", "乙公司", "part"), self.read("30万元", d, "2025年末", "丙公司", "part"),
                   self.read("130万元", total, "2025年末", role="total")]
        self.assertTrue(cl.check_reading(right, figures, {c.account: c})[0])
        self.assertEqual(self.judged(right, figures)["verdict"], "verified")

    def test_a_change_is_read_as_a_change_not_as_the_balance_it_equals(self):
        c, both = self.c, [ref(self.c, P1), ref(self.c, P2)]
        wrong = self.claim("2025年末余额130万元，较2024年末增加100万元", both, (P1, P2))
        as_balance = [self.read("130万元", ref(c, P2), "2025年末"), self.read("100万元", ref(c, P1), "2024年末")]
        self.assertTrue(codes(cl.verify_claim(wrong, {c.account: c})) & cl.JUDGEABLE)
        ok, why = cl.check_reading(wrong, as_balance, {c.account: c})
        self.assertFalse(ok)
        self.assertIn("written as a change", why)
        self.assertNotIn(self.judged(wrong, as_balance)["verdict"], ("verified", "verified_inference"), "the change is 30万元, not the 2024 balance")
        right = self.claim("2025年末余额130万元，较2024年末增加30万元", both, (P1, P2))
        self.assertTrue(cl.check_reading(right, [self.read("130万元", ref(c, P2), "2025年末"), self.read("30万元", "movement", "2024年末", role="change")],
                                         {c.account: c})[0])

    def test_a_reading_is_bound_to_its_sentence_its_account_and_what_its_facts_say(self):
        c, total = self.c, ref(self.c, P2)
        claim = self.claim("2025年12月31日应收账款余额130.0万元", [total])
        figures = [self.read("130.0万元", total, "2025年12月31日")]
        held = cl.reading_basis(claim, {c.account: c})
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):
            self.assertEqual(self.judged(claim, figures, evidence=held)["verdict"], "verified")
            stale = dict(figures=figures, verdict="faithful", of=cl.judgement_key(dict(claim, text="2025年12月31日余额130.0万元")))
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(dict(claim, judged=stale), {c.account: c})), "a verdict for another sentence")
            elsewhere = dict(stale, of=cl.judgement_key(dict(claim, account="其他应收款")))
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(dict(claim, judged=elsewhere), {c.account: c})), "a verdict for another account")
            moved = build(notes=[])
            next(f for f in moved.facts if f["ref"] == total)["row"] = 99          # the same ref, read again from another row
            self.assertNotEqual(cl.reading_basis(claim, {moved.account: moved}), held)
            self.assertIn("WRONG_PERIOD", codes(self.judged(claim, figures, contract=moved, evidence=held)),
                          "the facts it was held against say something else now")

    def test_each_refusal_is_cleared_only_by_a_proof_of_its_own_kind(self):
        c, total = self.c, ref(self.c, P2)
        claim = self.claim("2025年12月31日乙公司等应收账款余额130.0万元", [total])
        figures = [self.read("130.0万元", total, "2025年12月31日")]
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):
            self.assertEqual(codes(cl.verify_claim(claim, {c.account: c})), {"WRONG_PERIOD", "LINE_NOT_CITED"})
            after = self.judged(claim, figures)
            ok, why = cl.check_reading(claim, figures, {c.account: c})
        self.assertEqual(codes(after), {"LINE_NOT_CITED"}, "the period is proven at its place; nothing in the reading cites 乙公司")
        self.assertIn("BINDING_JUDGED", {f["code"] for f in after["findings"]})
        self.assertFalse(ok)
        self.assertIn("LINE_NOT_CITED", why)


class ReadingProvesTheFigureItIsAbout(unittest.TestCase):
    """The second review of 2026-12-18 (P0): a reading proved its kinds for the whole sentence, so a reading of the amounts alone cleared a refusal of a
    percentage written beside them (a share put on 乙公司, or under 2024年末), and a change read under the period it starts from cleared
    MOVEMENT_END_UNSTATED though the period it ends in is written nowhere. A verdict with no record of what its facts said still cleared, and that record
    left out what a ratio divides by. Each refusal below cleared before; each is next to a reading that must still clear."""

    MISREAD = ReadingProvesEachRefusal.MISREAD
    read = staticmethod(ReadingProvesEachRefusal.read)

    def setUp(self):
        self.c = build(notes=[])                                     # 甲公司 60/70, 乙公司 40/30, 丙公司 0/30, total 100/130 (万元)

    def claim(self, text, cites, periods=(P2,), contract=None):
        return {"account": (contract or self.c).account, "kind": "amount", "text": text, "periods": list(periods), "cites": list(cites)}

    def judged(self, claim, figures, contract=None, **extra):
        return ReadingProvesEachRefusal.judged(self, claim, figures, contract, **extra)

    def test_a_reading_of_the_amounts_clears_nothing_said_of_a_percentage(self):
        c, total = self.c, ref(self.c, P2)
        s1, s2, o2 = (cl.derive_share(c, line, p)["ref"] for line, p in (("甲公司", P1), ("甲公司", P2), ("乙公司", P2)))
        figures = [self.read("130万元", total, "2025年末")]
        right = self.claim("2025年末应收账款余额130万元，甲公司占比53.8%", [total, s2])
        self.assertEqual(cl.verify_claim(right, {c.account: c})["verdict"], "verified")
        self.assertEqual(self.judged(right, figures)["verdict"], "verified")
        on_another_line = self.claim("2025年末应收账款余额130万元，乙公司占比53.8%", [total, s2, o2])
        under_another_year = self.claim("2025年末应收账款余额130万元，2024年末甲公司占比53.8%", [total, s1, s2], (P1, P2))
        for claim, code in ((on_another_line, "WRONG_LINE"), (under_another_year, "WRONG_PERIOD")):
            self.assertIn(code, codes(cl.verify_claim(claim, {c.account: c})))
            self.assertIn(code, codes(self.judged(claim, figures)), f"{claim['text']}: a reading of 130万元 says nothing of 53.8%")
            ok, why = cl.check_reading(claim, figures, {c.account: c})
            self.assertFalse(ok, claim["text"])
            self.assertIn(code, why)
        real = cl.attached_period

        def misread_the_amount(text, start, end, mentions):
            return self.MISREAD if text[start:end].startswith("130") else real(text, start, end, mentions)
        with mock.patch.object(cl, "attached_period", side_effect=misread_the_amount):  # the rules put 130万元, and only it, under 2024
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(right, {c.account: c})))
            self.assertEqual(self.judged(right, figures)["verdict"], "verified", "the amount's own refusal is still cleared by its reading")

    def test_a_change_is_cleared_only_where_the_sentence_names_the_period_it_ends_in(self):
        p0 = "2023-12-31"
        rows = [("甲公司", "detail", {p0: 1000000, P1: 862000, P2: 929000}), ("Total", "total", {p0: 1000000, P1: 862000, P2: 929000})]
        m = build(rows=rows, periods=(p0, P1, P2), notes=[])
        cl.standard_derived(m)
        d1 = next(d["ref"] for d in m.derived if d.get("kind") == cl.KIND_MOVEMENT and d["periods"] == [p0, P1])
        unstated = dict(self.claim("较2023年12月31日减少13.8万元", [d1, ref(m, p0), ref(m, P1)], (p0, P1), contract=m), kind="movement")
        self.assertIn("MOVEMENT_END_UNSTATED", codes(cl.verify_claim(unstated, {m.account: m})))
        for figures in ([self.read("13.8万元", "movement", "2023年12月31日", role="change")], [self.read("13.8万元", d1, "2023年12月31日", role="change")]):
            self.assertIn("MOVEMENT_END_UNSTATED", codes(self.judged(unstated, figures, contract=m)),
                          f"read as {figures[0]['ref']}: the change ends in 2024, written nowhere, and a reader takes it as the change to 2025")
            self.assertFalse(cl.check_reading(unstated, figures, {m.account: m})[0], figures[0]["ref"])
        named = dict(unstated, text="2024年12月31日较2023年12月31日减少13.8万元")
        self.assertEqual(cl.verify_claim(named, {m.account: m})["verdict"], "verified")
        for words in ("2024年12月31日", "2023年12月31日"):
            ok, why = cl.check_reading(named, [self.read("13.8万元", "movement", words, role="change")], {m.account: m})
            self.assertTrue(ok, f"{words}: {why}")

    def test_a_verdict_with_no_record_of_what_its_facts_said_clears_nothing(self):
        c, total = self.c, ref(self.c, P2)
        claim = self.claim("2025年12月31日应收账款余额130.0万元", [total])
        figures = [self.read("130.0万元", total, "2025年12月31日")]
        bare = {"verdict": "faithful", "by": "x", "why": "", "figures": figures, "of": cl.judgement_key(claim)}
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):    # the rules put the figure under 2024
            self.assertEqual(self.judged(claim, figures)["verdict"], "verified")
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(dict(claim, judged=bare), {c.account: c})), "no evidence at all")
            for evidence in (None, ""):
                self.assertIn("WRONG_PERIOD", codes(self.judged(claim, figures, evidence=evidence)), repr(evidence))

    def test_what_a_ratio_divides_by_is_part_of_what_its_reading_was_held_against(self):
        c = self.c
        a, s2 = ref(c, P2, "甲公司"), cl.derive_share(c, "甲公司", P2)
        claim = self.claim("2025年12月31日甲公司余额70.0万元", [a, s2["ref"]])
        figures = [self.read("70.0万元", a, "2025年12月31日", "甲公司")]
        held = cl.reading_basis(claim, {c.account: c})
        rows = [("丙公司", "detail", {P1: 0, P2: 500000}) if r[0] == "丙公司" else ("Total", "total", {P1: 1000000, P2: 1500000}) if r[1] == "total" else r
                for r in ROWS]
        moved = build(rows, notes=[])
        share = cl.derive_share(moved, "甲公司", P2)
        self.assertEqual((share["ref"], share["value"]), (s2["ref"], s2["value"]), "the same ref and the same 70万元 over another total")
        self.assertNotEqual(cl.reading_basis(claim, {moved.account: moved}), held, "70 over 150 is not 70 over 130")
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):
            self.assertEqual(self.judged(claim, figures, evidence=held)["verdict"], "verified")
            self.assertIn("WRONG_PERIOD", codes(self.judged(claim, figures, contract=moved, evidence=held)))

    def test_every_refusal_a_reading_may_clear_says_what_it_is_about(self):
        """A refusal raised with no `at` is cleared by a proof about the whole sentence, the hole this class closes. Only FLOW_AS_BALANCE_DATE is about
        the sentence (a date written against a flow word, whatever figure follows). A new refusal of a JUDGEABLE code says what it is about, or this fails."""
        import ast
        tree = ast.parse(Path(cl.__file__).read_text(encoding="utf-8"))
        sites = [(node.lineno, node.args[0].value, {k.arg for k in node.keywords}) for node in ast.walk(tree)
                 if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in ("fail", "review") and node.args
                 and isinstance(node.args[0], ast.Constant) and node.args[0].value in cl.JUDGEABLE]
        self.assertGreaterEqual(len(sites), 16)
        self.assertEqual([(line, code) for line, code, kw in sites if "at" not in kw and code != "FLOW_AS_BALANCE_DATE"], [])


#: words between a line's name and the figure, long enough that the rules no longer take the name for the figure's (claims: written_own looks 60 characters back)
FAR = "已于报告期内就其全部往来款项向本公司出具书面确认函并经管理层访谈及函证程序复核相关回函均已收回且与账面记录核对一致未发现重大差异"


class ReadingsHeldToWhatTheRulesAdmit(unittest.TestCase):
    """The third review of 7490578 (2026-12-20, P0-1 and P0-2, each reproduced before the change): a reading chose a period the rules had set aside as a
    date something happens on (到期日为2025年12月31日 in a bracket, 于2025年12月31日到期, 2025年末亦同 in a bracket), and line words that are a piece of a line's
    name ('甲', copied from 经甲方确认) cleared WRONG_LINE for a figure written after 乙公司. A sentence a second model's reading cleared is now marked for a
    person (READ_BY_SECOND_MODEL): orange in the deck, a human check in the delivery, and still accepted. Each refused reading is next to one that must clear."""

    MISREAD = ReadingProvesEachRefusal.MISREAD
    read = staticmethod(ReadingProvesEachRefusal.read)

    def setUp(self):
        self.c = build(notes=[])                                     # 甲公司 60/70, 乙公司 40/30, 丙公司 0/30, total 100/130 (万元)
        self.books = {self.c.account: self.c}

    def claim(self, text, cites, periods=(P1, P2)):
        return {"account": self.c.account, "kind": "amount", "text": text, "periods": list(periods), "cites": list(cites)}

    def held(self, claim, figures):
        return dict(claim, judged={"verdict": "faithful", "by": "x", "why": "", "figures": figures, "of": cl.judgement_key(claim),
                                   "evidence": cl.reading_basis(claim, self.books)})

    def judged(self, claim, figures):
        return cl.verify_claim(self.held(claim, figures), self.books)

    def test_a_reading_chooses_among_the_periods_the_rules_admit_at_the_figure(self):
        t2 = ref(self.c, P2)
        for text, words in (("2024年末应收账款余额（到期日为2025年12月31日）为130.0万元", "2025年12月31日"),
                            ("2024年末应收账款余额中于2025年12月31日到期的部分为130.0万元", "2025年12月31日"),
                            ("2024年末应收账款余额（2025年末亦同）为130.0万元", "2025年末")):
            claim = self.claim(text, [t2])
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(claim, self.books)), text)
            figures = [self.read("130.0万元", t2, words)]
            ok, why = cl.check_reading(claim, figures, self.books)
            self.assertFalse(ok, f"{text}: {words} is a date the rules set aside at 130.0万元")
            self.assertIn("WRONG_PERIOD", codes(self.judged(claim, figures)), text)
        # the period the rules misread is still the reader's to correct, when the rules admit it at the figure
        right = self.claim("2025年12月31日应收账款余额130.0万元", [t2], (P2,))
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(right, self.books)))
            self.assertEqual(self.judged(right, [self.read("130.0万元", t2, "2025年12月31日")])["verdict"], "verified")

    def test_a_period_the_sentence_names_that_nothing_it_cites_is_of_is_never_proven(self):
        t1, t2 = ref(self.c, P1), ref(self.c, P2)
        claim = self.claim("2024年末应收账款余额，与2025年末相同，为130.0万元", [t2])
        figures = [self.read("130.0万元", t2, "2025年末")]
        ok, why, proven = cl.reading_proofs(claim, figures, self.books)
        self.assertTrue(ok, why)
        self.assertEqual(sorted(p for p in proven if p.startswith("period")), [], "2024年末 is named and nothing the sentence cites is of 2024")
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):
            self.assertIn("WRONG_PERIOD", codes(self.judged(claim, figures)))
        both = self.claim("2024年末应收账款余额100.0万元，2025年末为130.0万元", [t1, t2])
        read_both = [self.read("100.0万元", t1, "2024年末"), self.read("130.0万元", t2, "2025年末")]
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):
            self.assertIn("WRONG_PERIOD", codes(cl.verify_claim(both, self.books)))
            self.assertEqual(self.judged(both, read_both)["verdict"], "verified", "each period named is a cited fact's")

    def test_line_words_are_the_lines_name_and_the_nearest_line_named_before_the_figure_is_its_own(self):
        a2, b2 = ref(self.c, P2, "甲公司"), ref(self.c, P2, "乙公司")
        piece = self.claim("经甲方确认，2025年末乙公司余额70万元", [a2, b2], (P2,))
        self.assertIn("WRONG_LINE", codes(cl.verify_claim(piece, self.books)))
        figures = [self.read("70万元", a2, "2025年末", "甲")]
        self.assertFalse(cl.check_reading(piece, figures, self.books)[0], "'甲' is a piece of 甲公司's name, written in 甲方")
        self.assertIn("WRONG_LINE", codes(self.judged(piece, figures)))
        far = self.claim("甲公司" + FAR + "，2025年末乙公司余额70万元", [a2, b2], (P2,))
        self.assertIn("WRONG_LINE", codes(cl.verify_claim(far, self.books)), "甲公司 is written too far back for the rules to take it for 70万元")
        figures = [self.read("70万元", a2, "2025年末", "甲公司")]
        ok, why = cl.check_reading(far, figures, self.books)
        self.assertFalse(ok, "the line named nearest before 70万元 is 乙公司")
        self.assertIn("乙公司", why)
        self.assertIn("WRONG_LINE", codes(self.judged(far, figures)))
        # the line's own name, nearest before the figure, still clears a WRONG_LINE the rules raised for a name they took from nowhere
        own = self.claim("乙公司" + FAR + "，2025年末余额30万元", [b2], (P2,))
        with mock.patch.object(cl, "attached_label", return_value="甲公司"):
            self.assertIn("WRONG_LINE", codes(cl.verify_claim(own, self.books)))
            self.assertEqual(self.judged(own, [self.read("30万元", b2, "2025年末", "乙公司")])["verdict"], "verified")

    def test_line_words_copied_from_the_sentence_may_hold_the_lines_name_and_no_other_lines(self):
        """The third feedback on 126e613 (2026-12-21, N3, a regression of the third review's P0-2): the reading is asked for the words the sentence writes a figure under,
        'copied' (controller.py, inquiry.py), and 物管成本 is what 2025年度物管成本为70万元 writes it under; the line's registered name is 物管, and the whole words had to equal
        it, so the right reading was refused. The words may now hold the line's own name when they hold no other line's. Test_claims' ReadingChecks went from 物管成本 to 物管 to
        pass, which hid it. Each refused reading below stays refused: the figure's place in the sentence and the line named nearest before it are still held to the rules."""
        cost = build([("物管", "detail", {P1: 600_000, P2: 700_000}), ("保安", "detail", {P1: 400_000, P2: 300_000}),
                      ("Total", "total", {P1: 1_000_000, P2: 1_000_000})], notes=[], account="营业成本", sheet="COGS")
        books = {cost.account: cost}
        g2, s2 = ref(cost, P2, "物管"), ref(cost, P2, "保安")
        right = {"account": cost.account, "kind": "amount", "text": "2025年度物管成本为70万元", "periods": [P2], "cites": [g2]}
        self.assertEqual(cl.verify_claim(right, books)["verdict"], "verified")
        for words in ("物管成本", "物管"):
            ok, why = cl.check_reading(right, [self.read("70万元", g2, "2025年度", words)], books)
            self.assertTrue(ok, f"{words}: {why}")
        # the figure is 物管's, the sentence writes it under 保安成本: no words clear that, whatever they hold of 物管 (the rules themselves pass this sentence, which is the
        # third feedback's T2 and not this test's: what it holds is that a reading does not prove it)
        wrong = {"account": cost.account, "kind": "amount", "text": "经物管方确认，2025年度保安成本为70万元", "periods": [P2], "cites": [g2, s2]}
        for words in ("物管", "物管方", "物管成本", "保安成本", "物管及保安成本", "保安"):
            self.assertFalse(cl.check_reading(wrong, [self.read("70万元", g2, "2025年度", words)], books)[0], words)
        # words that hold two lines' names do not say which line it is
        both = {"account": cost.account, "kind": "amount", "text": "2025年度物管及保安成本为70万元", "periods": [P2], "cites": [g2, s2]}
        self.assertFalse(cl.check_reading(both, [self.read("70万元", g2, "2025年度", "物管及保安成本")], books)[0])
        # a sentence that writes the figure after another line's name, with the words a piece of the right line's name or the names of both
        a2, b2 = ref(self.c, P2, "甲公司"), ref(self.c, P2, "乙公司")
        text = "经甲方确认，甲公司及乙公司均已回函，2025年末乙公司余额70万元"
        piece = self.claim(text, [a2, b2], (P2,))
        for words in ("甲公司", "甲", "公司", "甲方", "合计", "", " 甲公司 ", "甲 公 司", "甲公司及乙公司", "乙公司", "甲-公司", "甲公司余额"):
            self.assertFalse(cl.check_reading(piece, [self.read("70万元", a2, "2025年末", words)], self.books)[0], repr(words))

    def test_a_sentence_a_second_model_cleared_is_marked_for_a_person_and_still_accepted(self):
        from fdd_utils.agent.export import review_findings
        t2 = ref(self.c, P2)
        right = self.claim("2025年12月31日应收账款余额130.0万元", [t2], (P2,))
        claim = self.held(right, [self.read("130.0万元", t2, "2025年12月31日")])
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):
            outcome = cl.verify_candidate([claim], self.books)
        v = outcome["verdicts"][0]
        self.assertTrue(outcome["ok"], "accepted: the writer is not sent back to rewrite a sentence whose reading Python held")
        self.assertEqual(v["verdict"], "verified")
        self.assertIn("READ_BY_SECOND_MODEL", {f["code"] for f in v["findings"] if f["severity"] == "info"})
        review = cl.to_legacy_result(self.c.account, [claim], outcome)["agent_4_validation"]["clause_reviews"][0]
        self.assertEqual((review["category"], review["supported"], review["code"]), ("reasoning", False, "READ_BY_SECOND_MODEL"))
        plain = cl.verify_candidate([right], self.books)
        self.assertNotIn("READ_BY_SECOND_MODEL", {f["code"] for f in plain["verdicts"][0]["findings"]}, "verified by the rules alone")
        self.assertEqual(cl.to_legacy_result(self.c.account, [right], plain)["agent_4_validation"]["clause_reviews"][0]["category"], "data-backed")
        # the delivery: a person checks it (HUMAN_CHECK, review), as it checks a cause nothing proves
        flags = [{"kind": "read_by_second_model", "claim": 0, "text": right["text"]}]
        session = SimpleNamespace(candidates={self.c.account: SimpleNamespace(review={}, flags=flags)}, contracts={})
        found = review_findings(session, [self.c.account])
        self.assertEqual([(f.code, f.severity) for f in found], [("HUMAN_CHECK", "review")])
        self.assertIn("read by second model", found[0].message)

    def test_a_reading_of_a_change_is_held_to_the_period_the_sentence_measures_it_from(self):
        """The third feedback on 126e613 (2026-12-21, T4, reproduced before the change). 2025年末应收账款余额130.0万元，较2025年末增加30.0万元 measures the change from
        2025年末, and the movement that starts there is not the one the figure is (2024 to 2025). The reader who copies 2025年末 for it (it is written there, and is where the
        movement ends) cleared the refusal, as a reading of the change as the one two cited figures make did."""
        cl.standard_derived(self.c)
        t1, t2 = ref(self.c, P1), ref(self.c, P2)
        move = next(d["ref"] for d in self.c.derived if d.get("kind") == cl.KIND_MOVEMENT and not d.get("line") and list(d["periods"]) == [P1, P2])
        wrong, right = "2025年末应收账款余额130.0万元，较2025年末增加30.0万元", "2025年末应收账款余额130.0万元，较2024年末增加30.0万元"
        for how, change, cites in (("a cited movement", move, [t2, move]), ("the change two cited figures make", "movement", [t1, t2])):
            figures = [self.read("130.0万元", t2, "2025年末"), self.read("30.0万元", change, "2025年末")]
            ok, why = cl.check_reading(self.claim(wrong, cites), figures, self.books)
            self.assertFalse(ok, f"{how}: the sentence measures the change from 2025年末")
            self.assertIn("2025年末", why)
            self.assertIn("WRONG_PERIOD", codes(self.judged(self.claim(wrong, cites), figures)), f"{how}: a reading does not clear what the rules refuse")
            ok, why = cl.check_reading(self.claim(right, cites), figures, self.books)
            self.assertTrue(ok, f"{how}: {why}")
            self.assertNotIn("WRONG_PERIOD", codes(self.judged(self.claim(right, cites), figures)), how)

    def test_a_reading_does_not_choose_between_two_periods_written_for_one_figure(self):
        """The third feedback on 126e613 (2026-12-21, T6, reproduced before the change): 2024年末应收账款余额（2025年12月31日）为130.0万元 writes two periods for the one amount, a
        bracket's and the one before it. The rules hold it for a person (PERIOD_UNBOUND), and the reader who copies the bracket's date, which is written at the figure's place and
        is the balance's own, would have cleared that: a reading does not choose between two periods the sentence writes for a figure. The same period twice is not two."""
        t1, t2 = ref(self.c, P1), ref(self.c, P2)                    # both balances cited: no period the sentence names is left without a fact, so only the two periods are what it lacks
        two = self.claim("2024年末应收账款余额（2025年12月31日）为130.0万元", [t1, t2])
        anywhere = lambda verdict: {f["code"] for f in verdict["findings"]}                                                           # noqa: E731
        self.assertIn("PERIOD_UNBOUND", anywhere(cl.verify_claim(two, self.books)))
        figures = [self.read("130.0万元", t2, "2025年12月31日")]
        ok, why = cl.check_reading(two, figures, self.books)
        self.assertFalse(ok, "a reading chose the bracket's date")
        self.assertIn("two periods", why)
        judged = self.judged(two, figures)
        self.assertIn("PERIOD_UNBOUND", anywhere(judged), "a reading does not clear what the rules hold for a person")
        self.assertNotEqual(judged["verdict"], "verified")
        same = self.claim("2025年末应收账款余额（2025年12月31日）为130.0万元", [t2])
        self.assertTrue(cl.check_reading(same, [self.read("130.0万元", t2, "2025年末")], self.books)[0], "the same period written twice is one period")


class FiscalYearsBesideChineseCharacters(unittest.TestCase):
    """The third feedback on 126e613 (2026-12-21, T7, reproduced before the change): FY2024 was a period only with a non-word character on both sides, and in Python's re a Chinese
    character is a word character. So FY2024营业收入 and 营业收入FY2025为 named no period, the sentence was held for a person (PERIOD_UNBOUND) whichever year it said, and 营业收入FY2025为100.0万元
    over the 2024 figure was not caught. The two boundaries are an ASCII letter or digit before FY (AFY2024 is no fiscal year) and a digit after the year (FY20245 is no year); no
    other form of a fiscal year is read (FY24, 财年 and 2025财年 are not)."""

    def test_a_fiscal_year_is_a_period_beside_chinese_characters_and_not_beside_letters_or_digits(self):
        year = lambda text: [m["year"] for m in cl.period_mentions(text)]                                                              # noqa: E731
        self.assertEqual(year("FY2024营业收入为100.0万元"), [2024])
        self.assertEqual(year("营业收入FY2025为130.0万元"), [2025])
        self.assertEqual(year("FY2024营业收入为100.0万元，FY2025为130.0万元"), [2024, 2025])
        self.assertEqual(year("In FY2025, revenue was CNY1.3 million."), [2025])
        for text in ("AFY2024营业收入", "FY20245营业收入", "FY24营业收入", "2025财年营业收入", "FYI2024营业收入"):
            self.assertEqual(year(text), [], text)
        self.assertEqual(year("FY2025年度营业收入"), [2025], "a year written with 年度 is read once")

    def test_a_figure_under_a_fiscal_year_beside_chinese_characters_is_held_to_it(self):
        c = build([("主营业务收入", "detail", {P1: 1_000_000, P2: 1_300_000}), ("Total", "total", {P1: 1_000_000, P2: 1_300_000})],
                  notes=[], account="营业收入", statement="IS", sheet="Rev")
        t1, t2 = ref(c, P1), ref(c, P2)
        self.assertIn("WRONG_PERIOD", codes(verdict("FY2024营业收入为130.0万元", c, [t2], [P1, P2])))
        self.assertIn("WRONG_PERIOD", codes(verdict("营业收入FY2025为100.0万元", c, [t1, t2], [P1, P2])))
        self.assertEqual(verdict("FY2024营业收入为100.0万元，FY2025为130.0万元", c, [t1, t2], [P1, P2])["verdict"], "verified")


class StructuralRulesNoticeWhatTheVerdictPasses(unittest.TestCase):
    """The third review of 7490578 (2026-12-20, §3.4; stage 0 A.4 and A.5): fourteen wrong sentences the verifier passes. A period the sentence names that no
    fact or figure it cites is of (R_PERIOD); a cited line's figure written under another line's name, the nearest one before it or the one at its place in a
    list (R_LINE); two figures that can change places and still pass (SWAP_SURVIVES). They are recorded beside the verdict (verdict['structural']) and change
    nothing; claims.STRUCTURAL_SEVERITY = "review" is the switch that makes R_PERIOD and R_LINE wait for a person instead."""

    def setUp(self):
        self.c = c = build(notes=[])                                 # 甲公司 60/70, 乙公司 40/30, 丙公司 0/30, total 100/130 (万元)
        self.books = {c.account: c}
        t1, t2 = ref(c, P1), ref(c, P2)
        a2, b2, d2 = (ref(c, P2, x) for x in ("甲公司", "乙公司", "丙公司"))
        self.wrong = [
            ("2024年末应收账款余额自2025年12月31日起计息的部分为130.0万元", [t2], "amount", "R_PERIOD"),
            ("2024年末应收账款余额，与2025年末相同，为130.0万元", [t2], "amount", "R_PERIOD"),
            ("2024年末应收账款余额高于2025年末，为130.0万元", [t2], "amount", "R_PERIOD"),
            ("2024年末应收账款余额在2025年末之前已达130.0万元", [t2], "amount", "R_PERIOD"),
            ("2025年末，除甲公司外，乙公司余额为70万元", [a2, b2], "amount", "R_LINE"),
            ("2025年末甲公司已结清，乙公司余额为70万元", [a2, b2], "amount", "R_LINE"),
            ("2025年末与甲公司不同，乙公司余额为70万元", [a2, b2], "amount", "R_LINE"),
            ("2025年末不含甲公司的乙公司余额为70万元", [a2, b2], "amount", "R_LINE"),
            ("2025年末甲公司的关联方乙公司余额为70万元", [a2, b2], "amount", "R_LINE"),
            ("2025年末甲公司及乙公司余额分别为30万元及70万元", [a2, b2], "composition", "R_LINE"),
            ("2025年末乙公司及甲公司余额分别为70万元及30万元", [a2, b2], "composition", "R_LINE"),
            ("2025年末乙公司、甲公司及丙公司余额分别为70万元、30万元及30万元", [a2, b2, d2], "composition", "R_LINE"),
            ("2025年末余额30.0万元，较2024年末增加130.0万元", [t2, t1], "movement", "SWAP_SURVIVES"),
            ("2025年末应收账款余额为70.0万元，其中甲公司130.0万元、乙公司30.0万元", [t2, a2, b2], "composition", "SWAP_SURVIVES")]
        self.right = [
            ("2025年末应收账款余额为130.0万元", [t2], "amount"),
            ("2025年末甲公司及乙公司余额分别为70万元及30万元", [a2, b2], "composition"),
            ("2025年末，除甲公司外，乙公司余额为30万元", [a2, b2], "amount"),
            ("2025年末余额130.0万元，较2024年末增加30.0万元", [t2, t1], "movement"),
            ("2025年末应收账款余额为130.0万元，其中甲公司70.0万元、乙公司30.0万元", [t2, a2, b2], "composition"),
            ("2025年末乙公司及甲公司余额分别为30万元及70万元", [a2, b2], "composition"),
            ("2024年末应收账款余额100.0万元，2025年末为130.0万元", [t1, t2], "amount"),
            ("2025年末应收账款余额（到期日为2025年12月31日）为130.0万元", [t2], "amount")]

    def verdict(self, text, cites, kind):
        return cl.verify_claim({"account": self.c.account, "kind": kind, "text": text, "periods": [P1, P2], "cites": list(cites)}, self.books)

    @staticmethod
    def noticed(v):
        return {s["code"] for s in v.get("structural") or []}

    def test_wrong_sentences_the_verdict_passes_are_noticed_and_the_verdict_is_as_it_was(self):
        for text, cites, kind, code in self.wrong:
            v = self.verdict(text, cites, kind)
            self.assertEqual(v["verdict"], "verified", text)
            self.assertIn(code, self.noticed(v), text)
            self.assertNotIn(code, {f["code"] for f in v["findings"]}, "beside the findings: the baseline, the colours and the review file are as they were")

    def test_right_sentences_are_not_put_under_another_period_or_line(self):
        swapped = []
        for text, cites, kind in self.right:
            v = self.verdict(text, cites, kind)
            self.assertEqual(v["verdict"], "verified", text)
            self.assertEqual(self.noticed(v) & {"R_PERIOD", "R_LINE"}, set(), text)
            if "SWAP_SURVIVES" in self.noticed(v):
                swapped.append(text)
        # the rules cannot tell these two from the wrong sentences they turn into (the last two of self.wrong): noticed, neither refused
        self.assertEqual(swapped, [self.right[3][0], self.right[4][0]])

    def test_upgraded_to_review_the_two_rules_hold_the_wrong_sentences_for_a_person(self):
        with mock.patch.object(cl, "STRUCTURAL_SEVERITY", "review"):
            for text, cites, kind, code in self.wrong:
                v = self.verdict(text, cites, kind)
                if code == "SWAP_SURVIVES":
                    self.assertEqual(v["verdict"], "verified", f"{text}: an exchange is information only")
                    continue
                self.assertEqual(v["verdict"], "unverified", text)
                self.assertIn(code, {f["code"] for f in v["findings"] if f["severity"] == "review"}, text)
            for text, cites, kind in self.right:
                self.assertEqual(self.verdict(text, cites, kind)["verdict"], "verified", text)

    def test_a_line_whose_name_carries_the_account_s_is_known_by_its_last_part(self):
        """其他应付款-押金 is written 押金 (the verifier's own short name, _line_names). The rules skipped every line whose name holds the account's, so
        R_LINE could not see a figure written under 押金 or 保证金 at all (found by the paper exercise of stage 1a, 2026-12-20)."""
        rows = [("其他应付款-押金", "detail", {P1: 600000, P2: 700000}), ("其他应付款-保证金", "detail", {P1: 400000, P2: 300000}),
                ("Total", "total", {P1: 1000000, P2: 1000000})]
        c = build(rows=rows, notes=[], account="其他应付款")
        books = {c.account: c}
        deposit, bond = ref(c, P2, "其他应付款-押金"), ref(c, P2, "其他应付款-保证金")

        def v(text):
            return cl.verify_claim({"account": c.account, "kind": "amount", "text": text, "periods": [P1, P2], "cites": [deposit, bond]}, books)

        wrong, right = v("2025年末，除押金外，保证金余额为70万元"), v("2025年末，除押金外，保证金余额为30万元")
        self.assertEqual((wrong["verdict"], right["verdict"]), ("verified", "verified"))
        self.assertIn("R_LINE", self.noticed(wrong), "押金's 70万元 written under 保证金")
        self.assertNotIn("R_LINE", self.noticed(right))

    def test_a_reading_held_again_and_a_sentence_already_refused_are_not_exchanged(self):
        t1, t2 = ref(self.c, P1), ref(self.c, P2)
        claim = {"account": self.c.account, "kind": "movement", "text": "2025年末余额130.0万元，较2024年末增加30.0万元", "periods": [P1, P2], "cites": [t2, t1]}
        calls = []
        real = cl._verify_claim

        def counted(*a, **k):
            calls.append(a[0]["text"])
            return real(*a, **k)
        with mock.patch.object(cl, "_verify_claim", side_effect=counted):
            self.assertIn("SWAP_SURVIVES", self.noticed(cl.verify_claim(claim, self.books)))
            self.assertEqual(len(calls), 2, "the sentence and its one exchange, each verified once: an exchange is not exchanged again")
            calls.clear()
            reading = [ReadingProvesEachRefusal.read("130.0万元", t2, "2025年末"), ReadingProvesEachRefusal.read("30.0万元", "movement", "2025年末", role="change")]
            cl.verify_claim(claim, self.books, reading=reading)
            self.assertEqual(len(calls), 1, "check_reading's own verification is not exchanged")
            calls.clear()
            refused = dict(claim, text="2024年末余额130.0万元，较2023年末增加30.0万元")
            self.assertNotEqual(cl.verify_claim(refused, self.books)["verdict"], "verified")
            self.assertEqual(len(calls), 1, "only a verified sentence is exchanged")


class NestedDetail(unittest.TestCase):
    """甲 includes 乙 (a nested layout): the flat sum misses the total and nothing says why."""

    def setUp(self):
        rows = [("甲项目", "detail", {P1: 600000, P2: 700000}), ("乙项目", "detail", {P1: 200000, P2: 300000}),
                ("丙项目", "detail", {P1: 400000, P2: 600000}), ("Total", "total", {P1: 1000000, P2: 1300000})]
        self.c = build(rows)

    def test_composition_on_ambiguous_detail_is_verified_with_a_caveat_not_rejected(self):
        self.assertEqual(self.c.permissions[P2]["detail_basis"], "ambiguous")
        v = verdict("2025年12月31日余额主要包括甲项目70.0万元、丙项目60.0万元", self.c,
                    [ref(self.c, P2, "甲项目"), ref(self.c, P2, "丙项目")], [P2], "composition")
        self.assertEqual(v["verdict"], "verified", v["findings"])
        self.assertEqual(v["caveats"], ["DETAIL_NESTING_UNKNOWN"])

    def test_a_line_share_is_a_ratio_and_still_computable(self):
        d = cl.derive_share(self.c, "甲项目", P2)
        self.assertTrue(d["valid"])
        self.assertAlmostEqual(d["pct"], 700000 / 1300000)
        self.assertTrue(d["conditions"])


class Disagreement(unittest.TestCase):
    def test_neither_figure_is_the_balance_when_tab_and_financials_disagree_and_nothing_chose(self):
        c = build(financials={P1: 1000000.0, P2: 1500000.0})        # 2025: tab 130万, Financials 150万, no authority record
        v = verdict("2025年12月31日余额130.0万元", c, [ref(c, P2)], [P2])
        self.assertIn("TOTAL_NOT_DESCRIBABLE", codes(v))
        d = cl.derive_difference(c, P2)
        self.assertEqual(verdict("2025年12月31日账面明细与报表相差20.0万元", c, [d["ref"]], [P2], "difference")["verdict"], "verified")


class Annualisation(unittest.TestCase):
    def setUp(self):
        periods = (P1, P2, "2026-01-31")
        rows = [("租金", "detail", {p: 120000 for p in periods}), ("Total", "total", {p: 120000 for p in periods})]
        self.c = build(rows, statement="IS", sheet="Rev", periods=periods, account="营业收入", notes=None)

    def test_movement_into_a_stub_period_is_not_computed_for_a_flow(self):
        d = cl.derive_movement(self.c, P2, "2026-01-31")
        self.assertFalse(d["valid"])
        v = verdict("2026年1月31日较上年增加0.0万元", self.c, [d["ref"]], [P2, "2026-01-31"], "movement")
        self.assertIn("MOVEMENT_NOT_PERMITTED", codes(v))

    def test_annualised_figure_must_be_labelled_and_is_not_a_forecast(self):
        a = cl.derive_annualized(self.c, "2026-01-31")
        self.assertEqual((a["valid"], a["value"]), (True, 1440000.0))
        self.assertEqual(verdict("2026年1月31日年化收入144.0万元", self.c, [a["ref"]], ["2026-01-31"], "annualized")["verdict"], "verified")
        self.assertIn("ANNUALIZATION_UNLABELLED", codes(verdict("2026年1月31日全年收入144.0万元", self.c, [a["ref"]], ["2026-01-31"], "annualized")))
        self.assertIn("ANNUALIZED_AS_FORECAST", codes(verdict("2026年1月31日年化收入144.0万元，预计全年收入将达到该水平", self.c,
                                                              [a["ref"]], ["2026-01-31"], "annualized")))
        self.assertIn("ANNUALIZATION_UNSUPPORTED", codes(verdict("2026年1月31日全年收入144.0万元", self.c,
                                                                 [ref(self.c, "2026-01-31")], ["2026-01-31"])))

    def test_a_full_year_is_not_annualised(self):
        self.assertFalse(cl.derive_annualized(self.c, P2)["valid"])


class Cause(unittest.TestCase):
    TEXT = "2025年12月31日应收账款余额130.0万元，主要系租金回款延迟所致"

    def test_correct_number_with_an_unsupported_cause_keeps_the_dimensions_apart(self):
        c = build(notes=None)
        v = verdict(self.TEXT, c, [ref(c, P2)], [P2])
        self.assertEqual(v["verdict"], "failed")
        self.assertEqual(v["dimensions"]["amounts"], "ok")                 # the number is fine
        self.assertEqual(v["dimensions"]["causal"], "failed")              # the cause is not
        self.assertEqual(codes(v), {"CAUSE_UNSUPPORTED"})

    def test_marked_as_inference_it_is_allowed_and_marked(self):
        c = build(notes=None)
        v = verdict(self.TEXT, c, [ref(c, P2)], [P2], inference=True)
        self.assertEqual((v["verdict"], v["dimensions"]["causal"]), ("verified_inference", "inference"))

    def test_a_cited_note_that_says_it_supports_the_cause(self):
        c = build()
        n = c.notes[0]["ref"]
        v = verdict("2025年12月31日应收账款余额130.0万元，主要系甲公司租金延迟收取所致", c, [ref(c, P2)], [P2], cause_cites=[n])
        # related and uncontradicted is as far as word overlap can go: on the record, not marked (36 of 60 needless marks were
        # these in a sentence-level review, 2026-11-09)
        self.assertEqual(v["verdict"], "verified", v["findings"])
        self.assertEqual(v["dimensions"]["causal"], "related_unchecked")
        self.assertEqual(v["dimensions"]["amounts"], "ok")

    def test_a_cited_note_about_something_else_does_not_support_it(self):
        c = build(notes=["应收乙公司的押金已于本期全部退还给客户"])
        v = verdict(self.TEXT, c, [ref(c, P2)], [P2], cause_cites=[c.notes[0]["ref"]])
        self.assertEqual(codes(v), {"CAUSE_NOTE_UNRELATED"})


class Citations(unittest.TestCase):
    def test_an_uncited_figure(self):
        c = build()
        # the figure exists in the contract (the 2025 total) but nothing cites it
        self.assertTrue({"AMOUNT_UNCITED", "AMOUNT_ELSEWHERE"} <= codes(verdict("2025年12月31日余额130.0万元", c, [], [P2])))

    def test_unknown_ref_and_foreign_account(self):
        c = build()
        other = build(account="预付款项", sheet="Prepay")
        self.assertIn("UNKNOWN_REF", codes(verdict("2025年12月31日余额130.0万元", c, ["F9999"], [P2])))
        foreign = other.facts[0]["id"]      # refs are per account; a semantic id names its account
        claim = {"account": c.account, "kind": "amount", "text": "2025年12月31日余额130.0万元", "periods": [P2], "cites": [foreign]}
        v = cl.verify_claim(claim, {c.account: c, other.account: other})
        self.assertIn("WRONG_ACCOUNT", codes(v))

    def test_claim_written_against_an_older_source_version(self):
        c = build()
        v = verdict("2025年12月31日余额130.0万元", c, [ref(c, P2)], [P2], source_version="0000000000000000")
        self.assertIn("STALE_SOURCE", codes(v))

    def test_hidden_sheet_facts_are_not_citable(self):
        hidden = ec.build_contract("应收账款", frame(ROWS), statement_type="BS",
                                   digest={"sheets": {"AR": {"hidden": True}}})
        self.assertEqual(hidden.facts, [])
        v = cl.verify_claim({"account": "应收账款", "text": "2025年12月31日余额130.0万元", "periods": [P2], "cites": ["F1"]},
                            {"应收账款": hidden})
        self.assertIn("UNKNOWN_REF", codes(v))


class AgainstThePoolSearch(unittest.TestCase):
    def test_a_figure_that_exists_somewhere_in_the_workbook_but_is_not_what_was_cited_fails(self):
        # the old verifier searched a pool of every figure in the workbook and called a number "data-backed" if it was in there anywhere;
        # a figure now has to be the one the sentence cites, for the period the sentence puts it under
        c = build()
        v = verdict("2025年12月31日应收账款余额130.0万元", c, [ref(c, P1)], [P2])
        self.assertEqual(v["verdict"], "failed")


class PeriodBinding(unittest.TestCase):
    """Each amount belongs to the period the sentence puts it under, not just to the claim's set of periods."""

    def two_period_verdict(self, text, **extra):
        c = build()
        return c, verdict(text, c, [ref(c, P1), ref(c, P2)], [P1, P2], "amount", **extra)

    def test_amounts_swapped_between_periods_are_not_verified(self):
        c, v = self.two_period_verdict("2024年末余额130万元，2025年末余额100万元")
        self.assertEqual(v["verdict"], "failed", v["findings"])
        self.assertIn("WRONG_PERIOD", codes(v))
        self.assertIn("swapped", " ".join(f["message"] for f in v["findings"]))

    def test_the_same_two_amounts_under_the_right_periods_are_verified(self):
        c, v = self.two_period_verdict("2024年末余额100万元，2025年末余额130万元")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_the_period_may_follow_the_amount(self):
        c = build()
        self.assertEqual(verdict("余额130万元（2025年12月31日）", c, [ref(c, P2)], [P2])["verdict"], "verified")

    def test_a_figure_that_rose_to_a_value_is_bound_to_the_later_period(self):
        c, v = self.two_period_verdict("应收账款由2024年末的100万元增至130万元")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_two_declared_periods_and_an_amount_with_no_period_in_the_sentence_is_left_for_review(self):
        c, v = self.two_period_verdict("应收账款余额130万元，上年为100万元")
        self.assertNotEqual(v["verdict"], "verified")
        self.assertIn("PERIOD_UNBOUND", {f["code"] for f in v["findings"]})
        self.assertEqual(v["dimensions"]["binding"], "unverified")

    def test_a_single_declared_period_binds_an_amount_the_sentence_leaves_unplaced(self):
        c = build()
        self.assertEqual(verdict("应收账款余额130万元", c, [ref(c, P2)], [P2])["verdict"], "verified")

    def test_swapped_lines_within_one_period_still_fail(self):
        c = build()
        v = verdict("2025年12月31日，乙公司70.0万元、甲公司30.0万元", c, [ref(c, P2, "甲公司"), ref(c, P2, "乙公司")], [P2], "composition")
        self.assertIn("WRONG_LINE", codes(v))


class SignAndChangeBinding(unittest.TestCase):
    """Two gaps a source review found (2026-11-06): a fall equal to the prior balance was read as that balance put under the
    wrong period, and a written minus sign was ignored because amounts were compared as magnitudes."""

    GONE = [("甲公司", "detail", {P1: 1000000, P2: 0}), ("Total", "total", {P1: 1000000, P2: 0})]
    NEG = [("A", "detail", {P1: -500000, P2: -700000}), ("Total", "total", {P1: -500000, P2: -700000})]

    def test_a_fall_equal_to_the_prior_balance_is_the_movement_not_a_misdated_balance(self):
        c = build(self.GONE, notes=[])
        v = verdict("2025年末余额较上年减少100.0万元", c, [ref(c, P1), ref(c, P2)], [P1, P2], "movement")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_the_prior_balance_written_as_the_later_balance_still_fails(self):
        c = build(self.GONE, notes=[])
        v = verdict("2025年末余额100.0万元", c, [ref(c, P1), ref(c, P2)], [P1, P2], "amount")
        self.assertEqual(v["verdict"], "failed", v["findings"])
        self.assertIn("WRONG_PERIOD", codes(v))

    def test_the_movement_in_the_wrong_direction_still_fails(self):
        c = build(self.GONE, notes=[])
        v = verdict("2025年末余额较上年增加100.0万元", c, [ref(c, P1), ref(c, P2)], [P1, P2], "movement")
        self.assertEqual(v["verdict"], "failed", v["findings"])

    def test_a_minus_sign_on_a_positive_balance_fails(self):
        c = build()
        for text in ("截至2025年12月31日，应收账款余额-130.0万元。", "截至2025年12月31日，应收账款余额为负130.0万元。"):
            v = verdict(text, c, [ref(c, P2)], [P2])
            self.assertIn("SIGN_ERROR", codes(v), text)

    def test_a_plus_sign_on_a_negative_balance_fails(self):
        c = build(self.NEG, notes=[], account="未分配利润")
        self.assertIn("SIGN_ERROR", codes(verdict("截至2025年12月31日，未分配利润余额+70.0万元。", c, [ref(c, P2)], [P2])))

    def test_a_negative_balance_with_its_sign_or_as_a_magnitude_is_verified(self):
        c = build(self.NEG, notes=[], account="未分配利润")
        for text in ("截至2025年12月31日，未分配利润余额-70.0万元。", "截至2025年12月31日，未分配利润余额70.0万元。"):
            self.assertEqual(verdict(text, c, [ref(c, P2)], [P2])["verdict"], "verified", text)

    def test_a_minus_written_on_a_fall_is_right_and_on_a_rise_is_wrong(self):
        c = build()                                                      # 100 -> 130
        self.assertIn("SIGN_ERROR", codes(verdict("2025年末较2024年末变动-30.0万元", c, [ref(c, P1), ref(c, P2)], [P1, P2], "movement")))
        c = build(self.GONE, notes=[])
        self.assertEqual(verdict("2025年末较2024年末变动-100.0万元", c, [ref(c, P1), ref(c, P2)], [P1, P2], "movement")["verdict"],
                         "verified")

    def test_an_english_amount_is_held_to_the_precision_it_was_written_with(self):
        # "CNY1.3 million" is right for 1,300,000 and for anything that rounds to it; the half-ulp used to be read in yuan for
        # every English scale word, so a rounded English figure could never verify (found 2026-11-07 by the seeded write)
        rows = [("甲公司", "detail", {P1: 1_000_000, P2: 1_296_400}), ("Total", "total", {P1: 1_000_000, P2: 1_296_400})]
        c = build(rows, notes=[])
        for text in ("As at 31 December 2025, the balance was CNY1.3 million.", "As at 31 December 2025, the balance was CNY1.3m.",
                     "As at 31 December 2025, the balance was CNY1,296.4K."):
            self.assertEqual(verdict(text, c, [ref(c, P2)], [P2])["verdict"], "verified", text)
        self.assertIn("AMOUNT_UNMATCHED", codes(verdict("As at 31 December 2025, the balance was CNY1.4 million.", c, [ref(c, P2)], [P2])))
        from fdd_utils.ai.validator import display_half_ulp
        self.assertEqual((display_half_ulp("CNY1.3 million"), display_half_ulp("CNY835.3K"), display_half_ulp("CNY2.15bn"),
                          display_half_ulp("130.0万元")), (50_000.0, 50.0, 5_000_000.0, 500.0))

    def test_an_english_negative_amount_keeps_its_sign_however_it_is_written(self):
        """english_amount shows the writer "-CNY1.30 million" and the rule says 'negative CNY7.07 million'; a space before the dash made it a label
        dash and "a negative balance of CNY7.07 million" had no sign at all, so a sign error on either could not be caught (neon review, 2026-12-11)."""
        got = lambda text: [s["sign"] for s in cl.text_amounts(text)]
        self.assertEqual(got("The balance was -CNY1.30 million at 31 December 2025."), ["-"])
        self.assertEqual(got("a negative balance of CNY7.07 million"), ["-"])
        self.assertEqual(got("negative cash flow of CNY3.1 million"), ["-"])
        self.assertEqual(got("a negative impact of CNY1.2 million"), [""], "an impact is not a balance")
        self.assertEqual(got("应付利息-人民币37.2万元"), [""], "a label, a dash and its currency is no minus")
        self.assertEqual(got("应付利息 - 人民币37.2万元"), [""], "nor with a space on each side of the dash")
        self.assertEqual(got("Interest payable - CNY37.2k"), [""])
        self.assertEqual(got("Management made a negative adjustment of CNY8.76 million."), ["-"])
        rows = [("甲公司", "detail", {P1: 100_000, P2: -1_300_000}), ("Total", "total", {P1: 100_000, P2: -1_300_000})]
        c = build(rows, notes=[])
        self.assertEqual(verdict("As at 31 December 2025, the balance was -CNY1.30 million.", c, [ref(c, P2)], [P2])["verdict"], "verified")
        self.assertIn("SIGN_ERROR", codes(verdict("As at 31 December 2025, the balance was +CNY1.30 million.", c, [ref(c, P2)], [P2])))

    def test_a_dash_after_a_figure_is_a_range_not_a_minus(self):
        self.assertEqual([s["sign"] for s in cl.text_amounts("约100-130万元")], [""])
        self.assertEqual([s["sign"] for s in cl.text_amounts("截至2025-12-31，余额130万元")], [""])


class NotesAndGuards(unittest.TestCase):
    """2026-11-08 ten-case review: note facts could not be stated (so material notes went to unresolved), a nested layout blocked
    every composition, and three meaning problems passed the verifier."""

    NOTES = ["注册资本为5000万美元，已全额实缴，我们已检查至出资入账凭证",
             "2024年5月20日目标公司将注册资本从12000万美元变更为5000万美元",
             "应付二期项目监理的5%工程尾款"]

    def note_ref(self, c, start):
        return next(n["ref"] for n in c.notes if n["text"].startswith(start))

    def test_an_amount_and_a_date_written_in_a_cited_note_can_be_stated_in_its_currency(self):
        c = build(notes=self.NOTES)
        n2 = self.note_ref(c, "2024年5月20日")
        v = verdict("2024年5月20日，注册资本由12,000万美元变更为5,000万美元。", c, [n2], [P1], "descriptive")
        self.assertEqual(v["verdict"], "verified", v["findings"])
        self.assertIn("NOTE_SOURCED_AMOUNT", {f["code"] for f in v["findings"]})
        wrong_currency = verdict("2024年5月20日，注册资本由12,000万元变更为5,000万元。", c, [n2], [P1], "descriptive")
        self.assertIn("AMOUNT_UNMATCHED", codes(wrong_currency), "a dollar amount is not a yuan amount")
        uncited = verdict("2024年5月20日，注册资本由12,000万美元变更为5,000万美元。", c, [ref(c, P1)], [P1], "descriptive")
        self.assertNotEqual(uncited["verdict"], "verified", "a note's figures need that note cited")

    def test_a_figure_written_in_baiwan_is_an_amount_held_to_the_book_and_to_its_currency(self):
        """2026-12-11, a client deck: '未还本金约198.87百万美元' beside a table of 198,870 CNY'000. 百万 was read by no pass, so the figure was no amount, the sentence
        was never held to the book, and a currency label that could not be right (the loan is priced on the LPR) went through."""
        got = cl.text_amounts("累计借款205.88百万美元，未还本金约198.87百万元")
        self.assertEqual([(s["value"], s["tolerance"]) for s in got], [(205_880_000.0, 5000.0), (198_870_000.0, 5000.0)])
        self.assertEqual([cl._currency_at("累计借款205.88百万美元，未还本金约198.87百万元", s["start"], s["end"]) for s in got], ["USD", "CNY"])
        self.assertEqual([s["value"] for s in cl.text_amounts("3百万元，其中2,000万元")], [3_000_000.0, 20_000_000.0], "万 inside 百万 is not read twice")
        rows = [("中行某支行", "detail", {P1: 199_862_079.55, P2: 198_870_238.82}), ("Total", "total", {P1: 199_862_079.55, P2: 198_870_238.82})]
        c = build(rows, notes=[])
        cite = ref(c, P2, "中行某支行")
        ok = verdict("2025年12月31日，对中行某支行的借款余额为198.87百万元。", c, [cite], [P2])
        self.assertEqual(ok["verdict"], "verified", ok["findings"])
        wrong_figure = verdict("2025年12月31日，对中行某支行的借款余额为189.87百万元。", c, [cite], [P2])
        self.assertIn("AMOUNT_UNMATCHED", codes(wrong_figure), "a figure written in 百万 is checked like one written in 万元")
        wrong_currency = verdict("2025年12月31日，对中行某支行的借款余额为198.87百万美元。", c, [cite], [P2])
        self.assertNotEqual(wrong_currency["verdict"], "verified", "a dollar amount is not a yuan amount")
        self.assertIn("CURRENCY_MISMATCH", codes(wrong_currency), "the same number is in the book in yuan: a currency clash, not a figure nothing supports")

    def test_the_adjustment_line_is_not_the_balance_after_the_adjustment(self):
        """The same client deck: '借款1.99亿元，管理层调整后余额为负876.1万元', the 876.1万元 being the line 管理层调整 and the balance after it 1.90亿元."""
        rows = [("银行贷款\\中行某支行", "detail", {P1: 199_862_079.55, P2: 198_870_238.82}), ("管理层调整", "detail", {P1: -6_803_815.47, P2: -8_760_803.64}),
                ("Total", "total", {P1: 193_058_264.08, P2: 190_109_435.18})]
        c = build(rows, notes=[])
        cites = [ref(c, P2, "银行贷款\\中行某支行"), ref(c, P2, "管理层调整"), ref(c, P2)]
        wrong = verdict("2025年12月31日，对中行某支行的借款1.99亿元，管理层调整后余额为负876.1万元。", c, cites, [P2])
        self.assertEqual((wrong["verdict"], [f["code"] for f in wrong["findings"] if f["severity"] == "review"]), ("unverified", ["ADJUSTMENT_AS_BALANCE"]))
        for right in ("2025年12月31日，对中行某支行的借款1.99亿元，管理层调整为负876.1万元。", "2025年12月31日，管理层调整后余额为1.90亿元。"):
            self.assertEqual(verdict(right, c, cites, [P2])["verdict"], "verified", right)

    def test_a_note_that_writes_the_tables_own_number_in_another_currency_is_a_finding_for_a_person(self):
        """The loan note of the same client deck: 198.87百万美元 beside 198,870 CNY'000. Which of the two labels is wrong is for a person; the deck says so."""
        from types import SimpleNamespace
        from fdd_utils.agent.export import review_findings
        rows = [("中行某支行", "detail", {P1: 199_862_079.55, P2: 198_870_238.82}), ("Total", "total", {P1: 199_862_079.55, P2: 198_870_238.82})]
        c = build(rows, notes=["据管理层说明，累计借款205.88百万美元，未还本金约198.87百万美元，但借款合同尚未提供。", "注册资本为5000万美元，已全额实缴"])
        found = cl.currency_conflicts(c)
        self.assertEqual([(f["written"], f["currency"], f["period"]) for f in found], [("198.87百万", "USD", P2)], "205.88 is no figure of the table; 5000万美元 neither")
        said = review_findings(SimpleNamespace(candidates={}, contracts={"AC": c}), ["AC"])
        self.assertEqual([(f.code, f.severity, f.account) for f in said], [("NOTE_CURRENCY_CONFLICT", "review", "AC")])
        self.assertIn("198.87百万 (USD)", said[0].message)
        clean = build(rows, notes=["累计借款205.88百万元，未还本金约198.87百万元"])
        self.assertEqual(cl.currency_conflicts(clean), [], "the same number in yuan is the table's own")
        small = build([("甲", "detail", {P1: 50_000, P2: 38_900}), ("Total", "total", {P1: 50_000, P2: 38_900})], notes=["美元户余额3.89万美元"])
        self.assertEqual(cl.currency_conflicts(small), [], "a small number meets another by chance")

    def test_a_percentage_written_in_a_cited_note_can_be_stated(self):
        c = build(notes=self.NOTES)
        n3 = self.note_ref(c, "应付二期")
        self.assertEqual(verdict("其中包括应付二期项目监理5%的工程尾款。", c, [n3], [P2], "descriptive")["verdict"], "verified")
        self.assertIn("PERCENT_UNMATCHED", codes(verdict("其中包括应付二期项目监理8%的工程尾款。", c, [n3], [P2], "descriptive")))

    def test_a_percentage_change_over_a_negative_base_is_refused_and_the_amounts_are_not(self):
        rows = [("甲", "detail", {P1: -2_049_216, P2: 4_844_347}), ("Total", "total", {P1: -2_049_216, P2: 4_844_347})]
        c = build(rows, notes=[])
        d = cl.derive_movement(c, P1, P2)
        self.assertIn("PERCENT_OVER_SIGN_CHANGE", codes(verdict("2025年较2024年增加689.4万元，增幅336.4%", c, [d["ref"]], [P1, P2], "movement")))
        self.assertEqual(verdict("2025年较2024年增加689.4万元", c, [d["ref"]], [P1, P2], "movement")["verdict"], "verified")

    def test_the_tabs_lines_are_not_the_make_up_of_an_adjusted_balance(self):
        rows = [("甲公司", "detail", {P1: 600000, P2: 700000}), ("乙公司", "detail", {P1: 400000, P2: 600000}),
                ("Total", "total", {P1: 1000000, P2: 1302000})]            # the deck's (adjusted) total; the tab's own is 1,300,000
        c = build(rows, financials={P1: 1000000.0, P2: 1302000.0}, authority={P2: {"tab": 1300000.0, "financials": 1302000.0}})
        cites = [ref(c, P2), ref(c, P2, "甲公司"), ref(c, P2, "乙公司")]
        bad = verdict("2025年12月31日余额130.2万元，由甲公司70.0万元和乙公司60.0万元构成。", c, cites, [P2], "composition")
        self.assertIn("COMPOSITION_BASIS", codes(bad))
        fine = verdict("2025年12月31日余额130.2万元；明细表中甲公司70.0万元、乙公司60.0万元。", c, cites, [P2], "composition")
        self.assertNotIn("COMPOSITION_BASIS", codes(fine))

    def test_internal_names_and_refs_do_not_belong_in_the_text(self):
        c = build()
        for text in ("截至2025年12月31日，应收账款余额130.0万元（F2）。", "截至2025年12月31日，应收账款（authority_adjusted口径）余额130.0万元。"):
            self.assertIn("INTERNAL_TERMS_IN_TEXT", codes(verdict(text, c, [ref(c, P2)], [P2])), text)

    def test_a_month_range_names_the_period_it_ends(self):
        m = cl.period_mentions("2026年1-3月营业成本为1,032.9万元")
        self.assertEqual([(x["kind"], x["year"], x["month"]) for x in m], [("month", 2026, 3)])
        self.assertTrue(cl.mention_matches(m[0], "2026-03-31"))
        self.assertEqual([(x["year"], x["month"]) for x in cl.period_mentions("2026年1至3月")], [(2026, 3)])


class NoteContentRefusals(unittest.TestCase):
    """Refusals from the 2026-11-08 whole-databook run (71 claims): most were the verifier not reading what a cited note says."""

    def note_ref(self, c, start):
        return next(n["ref"] for n in c.notes if n["text"].startswith(start))

    def test_an_adjustments_sign_and_direction_come_from_the_note(self):
        c = build(notes=["「2025」Audit ADJ#4：-50.0万元（对方科目：投资收益）；调整说明：应收借款利息重分类至投资收益"])
        n = self.note_ref(c, "「2025」")
        for text in ("2025年度审计调整-50.0万元，系应收借款利息重分类。", "2025年度审计调整减少50.0万元，系应收借款利息重分类。"):
            v = verdict(text, c, [n], [P2], "descriptive")
            self.assertEqual(v["verdict"], "verified", (text, v["findings"]))
        wrong = verdict("2025年度审计调整增加50.0万元。", c, [n], [P2], "descriptive")
        self.assertNotEqual(wrong["verdict"], "verified", "the note says the adjustment reduced it")

    def test_a_direction_the_note_itself_states_is_backed_by_it(self):
        c = build(notes=["租金 | 出租率先大幅下降后逐渐回升，同期新增租赁面积仅53,975平方米"])
        n = self.note_ref(c, "租金")
        v = verdict("出租率先大幅下降后逐渐回升。", c, [n], [P2], "descriptive")
        self.assertNotIn("DIRECTION_UNSUPPORTED", codes(v), v["findings"])

    def test_a_remarks_period_value_is_a_yuan_figure_of_that_period(self):
        c = build(notes=["租金收入 | 2025-12-31: 3214567.0; Detail 26: 会计角度直线法下形成的应收租金",
                         "房产税 | 2025-12-31 annualised: 5432100.0; Detail 22: 按月计提"])
        n1, n2 = self.note_ref(c, "租金收入"), self.note_ref(c, "房产税")
        v = verdict("2025年12月31日租金收入为321.5万元，系直线法下形成的应收租金。", c, [n1], [P2], "descriptive")
        self.assertEqual(v["verdict"], "verified", v["findings"])
        other = verdict("2024年12月31日租金收入为321.5万元。", c, [n1], [P1], "descriptive")
        self.assertEqual(other["verdict"], "failed", "a remark's value belongs to its own period")
        self.assertTrue(codes(other) & {"AMOUNT_UNMATCHED", "WRONG_PERIOD"}, other["findings"])
        self.assertEqual(verdict("2025年度房产税年化金额为543.2万元。", c, [n2], [P2], "descriptive")["verdict"], "verified")

    def test_a_year_the_note_names_without_the_character_is_still_its_year(self):
        c = build(notes=["*某会计师事务所 | 2023审计费183600和2025Q1审计费40000"])
        n = self.note_ref(c, "*某会计师")
        v = verdict("其中包括2023年审计费。", c, [n], [P2], "descriptive")
        self.assertNotIn("WRONG_PERIOD", codes(v), v["findings"])

    def test_naming_the_line_a_cited_note_is_about_needs_no_line_figure(self):
        rows = [("资产管理费", "detail", {P1: 400000, P2: 500000}), ("折旧", "detail", {P1: 600000, P2: 800000}),
                ("Total", "total", {P1: 1000000, P2: 1300000})]
        c = build(rows, notes=["「2025」ADJ#1：+90.0万元（对方科目：毛利）；调整说明：资产管理费截止性调整"])
        n = self.note_ref(c, "「2025」")
        v = verdict("2025年度包含资产管理费截止性调整增加90.0万元。", c, [n], [P2], "descriptive")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_a_counterparty_line_with_a_star_is_the_line_the_sentence_names(self):
        rows = [("押金及保证金", "detail", {P1: 900000, P2: 900000}), ("*甲公司", "detail", {P1: 600000, P2: 600000}),
                ("*乙公司", "detail", {P1: 300000, P2: 300000}), ("Total", "total", {P1: 900000, P2: 900000})]
        c = build(rows, notes=[])
        cites = [ref(c, P2, "押金及保证金"), ref(c, P2, "*甲公司")]
        v = verdict("2025年12月31日余额主要为押金及保证金90.0万元，其中甲公司60.0万元。", c, cites, [P2], "composition")
        self.assertNotIn("WRONG_LINE", codes(v), v["findings"])
        bad = verdict("2025年12月31日余额主要为押金及保证金90.0万元，其中乙公司60.0万元。", c, cites, [P2], "composition")
        self.assertEqual(bad["verdict"], "failed", "a figure under another line still fails")


class Nesting(unittest.TestCase):
    """A line listed beside its own sub-lines: found when the line equals the sum of the lines right under it, and then the top
    level is what ties to the total. Before, every such account had its composition blocked."""

    ROWS = [("甲工程", "detail", {P1: 600000, P2: 700000}), ("一期尾款", "detail", {P1: 100000, P2: 100000}),
            ("二期尾款", "detail", {P1: 500000, P2: 600000}), ("物管费", "detail", {P1: 400000, P2: 600000}),
            ("Total", "total", {P1: 1000000, P2: 1300000})]

    def test_a_parent_and_its_children_tie_at_the_top_level_and_composition_is_permitted(self):
        c = build(self.ROWS, notes=[])
        self.assertEqual(c.permissions[P2]["detail_basis"], "tied")
        self.assertTrue(c.permissions[P2]["explain_with_detail"])
        check = c.check(P2, ec.CHECK_DETAIL_VS_TOTAL)
        self.assertIn("nested", check.get("note", ""))
        v = verdict("2025年12月31日余额主要为甲工程70.0万元和物管费60.0万元", c, [ref(c, P2, "甲工程"), ref(c, P2, "物管费")], [P2], "composition")
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_without_an_exact_sub_total_the_layout_stays_unknown(self):
        rows = [(n, t, dict(v)) for n, t, v in self.ROWS]
        rows[2] = ("二期尾款", "detail", {P1: 499000, P2: 599000})
        c = build(rows, notes=[])
        self.assertEqual(c.permissions[P2]["detail_basis"], "ambiguous")

    def test_two_levels_category_counterparty_contract_tie_at_the_top_and_each_line_names_its_own_parent(self):
        # 工程款 = 甲公司 + 乙公司; 甲公司 = 一期 + 二期 (category -> counterparty -> contract)
        rows = [("工程款", "detail", {P1: 900000, P2: 1000000}),
                ("甲公司", "detail", {P1: 600000, P2: 700000}),
                ("一期", "detail", {P1: 100000, P2: 100000}),
                ("二期", "detail", {P1: 500000, P2: 600000}),
                ("乙公司", "detail", {P1: 300000, P2: 300000}),
                ("物管费", "detail", {P1: 100000, P2: 300000}),
                ("Total", "total", {P1: 1000000, P2: 1300000})]
        c = build(rows, notes=[])
        self.assertEqual(c.permissions[P2]["detail_basis"], "tied", c.check(P2, ec.CHECK_DETAIL_VS_TOTAL))
        by_line = {f["line"]: f for f in c.facts if f["period"] == P2 and f["role"] == ec.ROLE_COMPONENT}
        self.assertEqual(by_line["一期"]["nested_in"], by_line["甲公司"]["ref"])
        self.assertEqual(by_line["甲公司"]["nested_in"], by_line["工程款"]["ref"])
        self.assertEqual(by_line["乙公司"]["nested_in"], by_line["工程款"]["ref"])
        self.assertNotIn("nested_in", by_line["工程款"])
        self.assertNotIn("nested_in", by_line["物管费"])


class MaterialView(unittest.TestCase):
    """The writer's detail: lines of 1% or more, lines a note names, never fewer than eight, at most thirty; the rest summed as a
    citable D ref. Until 2026-11-09 it was the eight largest per period, and small special items (a retention) never reached it."""

    def rows(self, n_small=40):
        big = [(f"大客户{i}", "detail", {P1: 900000.0, P2: 1000000.0}) for i in range(5)]
        small = [(f"小户{i:02d}", "detail", {P1: 100.0, P2: 200.0}) for i in range(n_small)]
        special = [("质保金甲", "detail", {P1: 50.0, P2: 50.0})]     # smaller than every filler line
        rows = big + small + special
        rows.append(("Total", "total", {p: sum(r[2][p] for r in rows) for p in (P1, P2)}))
        return rows

    def test_material_and_note_named_lines_are_shown_and_the_rest_is_one_citable_sum(self):
        c = build(self.rows(), notes=["质保金甲 为工程质保金，待竣工验收后支付"])
        v = cl.evidence_view(c)
        names = [r["line"] for r in v["components"]["lines"]]
        for i in range(5):
            self.assertIn(f"大客户{i}", names)
        self.assertIn("质保金甲", names)                       # tiny, but a note names it
        self.assertEqual(len(names), 9)                          # five material, three filler, and the retention a note names
        rest = v["components"]["rest"]
        self.assertEqual(rest["lines"], 46 - len(names))
        d = rest["refs"][-1]
        self.assertTrue(d.startswith("D"))
        shown_small = sum(r["wan"][-1] for r in v["components"]["lines"] if r["line"].startswith("小户"))
        self.assertAlmostEqual(rest["wan"][-1], round((40 * 200.0) / 1e4 - shown_small, 2), places=2)
        self.assertEqual(v["material_not_shown"], 0)
        self.assertNotIn(d, {x["ref"] for x in v["derived"]})    # listed once, under rest
        w = verdict(f"其余{rest['lines']}项合计{rest['wan'][-1]:.2f}万元", c, [d], [P2], "composition")
        self.assertNotIn(w["verdict"], ("failed",), w["findings"])

    def test_the_thirty_line_cap_is_what_raises_evidence_cut(self):
        rows = [(f"客户{i:02d}", "detail", {P1: 1000.0, P2: 1000.0}) for i in range(40)]
        rows.append(("Total", "total", {P1: 40000.0, P2: 40000.0}))
        v = cl.evidence_view(build(rows, notes=[]))
        self.assertEqual(len(v["components"]["lines"]), 30)
        self.assertEqual(v["material_not_shown"], 10)           # each is 2.5% of the total


class DeckColours(unittest.TestCase):
    """The pipeline's meaning of the colours: red for a figure the databook contradicts, orange for an inference, an unproven
    cause, and a verified sentence a flag says a person should read."""

    def test_red_only_for_contradicted_figures_and_orange_for_flags_and_causes(self):
        c = build()
        good = {"account": c.account, "kind": "amount", "text": "2025年12月31日余额130.0万元", "periods": [P2], "cites": [ref(c, P2)]}
        wrong = dict(good, text="2025年12月31日余额150.0万元")
        cause = {"account": c.account, "kind": "cause", "text": "增加主要系回款放缓所致", "periods": [P2], "cites": [], "cause_cites": []}
        noted = dict(good, text="2025年12月31日余额130.0万元。")
        claims = [good, wrong, cause, noted]
        outcome = cl.verify_candidate(claims, {c.account: c}, default_account=c.account)
        self.assertEqual([v["verdict"] for v in outcome["verdicts"]][:3], ["verified", "failed", "failed"])
        flags = [{"kind": "lead_left_to_person", "claim": 3, "text": noted["text"]}, {"kind": "deferred_note", "ref": "N1"}]
        reviews = cl.to_legacy_result(c.account, claims, outcome, flags=flags)["agent_4_validation"]["clause_reviews"]
        self.assertEqual([r["category"] for r in reviews], ["data-backed", "hallucination", "reasoning", "reasoning"])
        self.assertEqual(reviews[3]["code"], "LEAD_LEFT_TO_PERSON")
        # an amount taken from a note no longer turns a verified sentence orange (2026-11-09: the review found such marks on
        # right sentences far more often than on wrong ones)
        quiet = [{"kind": "note_amount", "claim": 3, "text": noted["text"]}, {"kind": "detail_caveat", "claim": 3, "text": ""}]
        self.assertEqual(cl.to_legacy_result(c.account, claims, outcome, flags=quiet)["agent_4_validation"]["clause_reviews"][3]["category"],
                         "data-backed")
        self.assertEqual([r["category"] for r in cl.to_legacy_result(c.account, claims, outcome)["agent_4_validation"]["clause_reviews"]][3],
                         "data-backed")


class FalseRejects20261109(unittest.TestCase):
    """Right sentences the verifier refused (and the deck then marked) on the client file, per a sentence-level review."""

    def test_respectively_pairs_periods_and_amounts_in_order(self):
        c = build()
        v = verdict("2024年12月31日和2025年12月31日应收账款余额分别为100.0万元和130.0万元", c, [ref(c, P1), ref(c, P2)], [P1, P2])
        self.assertNotIn("WRONG_PERIOD", codes(v), v["findings"])
        swapped = verdict("2024年12月31日和2025年12月31日应收账款余额分别为130.0万元和100.0万元", c, [ref(c, P1), ref(c, P2)], [P1, P2])
        self.assertIn("WRONG_PERIOD", codes(swapped))

    def test_the_period_after_jiao_is_the_base_of_the_change(self):
        c = build()
        cl.standard_derived(c)
        move = next(d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT)
        v = verdict("2025年12月31日应收账款余额130.0万元，较2024年12月31日增加30.0万元", c, [ref(c, P2), move], [P1, P2], kind="movement")
        self.assertNotIn("WRONG_PERIOD", codes(v), v["findings"])

    def test_a_label_hyphen_before_a_currency_word_is_not_a_minus(self):
        self.assertEqual(cl.text_amounts("应付利息-人民币37.2万元")[0]["sign"], "")
        self.assertEqual(cl.text_amounts("管理层调整-473.2万元")[0]["sign"], "-")

    def test_a_generic_accounting_word_is_not_a_line_to_cite(self):
        rows = [("原值", "detail", {P1: 900000, P2: 1000000}), ("累计折旧", "detail", {P1: -100000, P2: -200000}),
                ("Total", "total", {P1: 800000, P2: 800000})]
        c = build(rows=rows, notes=[])
        v = verdict("2025年12月31日账面净值80.0万元，系原值扣除累计折旧后的金额", c, [ref(c, P2)], [P2])
        self.assertNotIn("LINE_NOT_CITED", codes(v), v["findings"])

    def test_a_name_after_prose_words_is_read_as_the_name(self):
        c = build(notes=["原值为支付给上海甲企业管理有限公司的租赁管理费"])
        self.assertEqual(cl.names_not_in_evidence("原值系支付给上海甲企业管理有限公司的租赁管理费", c), [])
        self.assertEqual(cl.names_not_in_evidence("原值系支付给上海乙企业管理有限公司的租赁管理费", c), ["上海乙企业管理有限公司"])

    def test_words_ending_in_a_word_for_the_target_name_no_company(self):
        # a client file 2026-12-04 and the acceptance run 2026-12-07: '可能反映目标公司' refused as a name the evidence does not carry
        c = build(notes=["原值为支付给上海甲企业管理有限公司的租赁管理费"])
        self.assertEqual(cl.names_not_in_evidence("我方认为，该转回可能反映目标公司将投资性房地产重新分类为固定资产", c), [])
        self.assertEqual(cl.names_not_in_evidence("应付账款集中于单一供应商，可能反映目标公司对主要承包商的依赖", c), [])
        self.assertEqual(cl.names_not_in_evidence("该款项可能涉及关联公司", c), [])
        self.assertEqual(cl.names_not_in_evidence("可能反映目标公司对上海乙企业管理有限公司的依赖", c), ["上海乙企业管理有限公司"],
                         "a name after the word for the target is still read")

    def test_one_unit_after_a_list_of_figures_covers_each(self):
        figures = cl.note_figures({"text": "包括2025年审计费183,600+2026年一季度40,000元", "period": None}, [P1, P2])["amounts"]
        self.assertIn(183600.0, [a["value"] for a in figures])

    def test_an_adjustment_word_answers_to_its_note_not_to_a_movement(self):
        c = build(notes=["「2025」Audit ADJ#2：-4.4万元（调减）（对方科目：应付账款）"], statement="IS")
        cl.standard_derived(c)
        move = next(d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT)     # the total rose
        note = c.notes[0]["ref"]
        right = verdict("2025年度应收账款增加30.0万元，其中审计调整调减4.4万元", c, [move, note], [P1, P2], kind="movement")
        self.assertFalse({"SIGN_ERROR", "DIRECTION_UNBOUND"} & {f["code"] for f in right["findings"]}, right["findings"])
        wrong = verdict("2025年度应收账款增加30.0万元，其中审计调整调增4.4万元", c, [move, note], [P1, P2], kind="movement")
        self.assertIn("SIGN_ERROR", codes(wrong))



class FalseRejectsTrial3(unittest.TestCase):
    """Right sentences still refused after the first round of fixes, read from the third trial's review file (2026-11-09)."""
    P3 = "2026-03-31"

    def test_two_negations_are_no_contradiction_and_a_note_left_out_is_none_either(self):
        note = "注册资本为5000万美元，已全额实缴，我们已检查至出资入账凭证，未发现异常"
        self.assertEqual(cl.cause_conflicts("经检查出资入账凭证无异常", note), [])
        self.assertIn("one of them negates what the other affirms", cl.cause_conflicts("经检查出资入账凭证发现异常", note))
        # 无 does not start a conflict: a note's "无重大异常" next to a shared phrase the sentence quotes without it
        self.assertEqual(cl.cause_conflicts("已核对至增值税申报表", "已核对至增值税申报表，无重大异常发现"), [])
        self.assertEqual(cl.cause_conflicts("已核对至增值税申报表，未发现异常", "已核对至增值税申报表，无重大异常发现"), [])

    def test_a_date_the_cited_note_writes_with_dots_is_not_a_reporting_period(self):
        rows = [("应付利息", "detail", {P2: 250000, self.P3: 240000}), ("Total", "total", {P2: 250000, self.P3: 240000})]
        c = build(rows=rows, notes=["2026年3月31日的应付利息余额的期间是2026.3.21-3.31"], periods=(P2, self.P3), account="其他流动负债")
        n = c.notes[0]["ref"]
        right = verdict("2026年3月31日应付利息余额对应2026年3月21日至31日期间", c, [n], [self.P3], kind="note")
        self.assertNotIn("WRONG_PERIOD", codes(right), right["findings"])
        wrong = verdict("2026年3月31日应付利息余额对应2026年2月21日至28日期间", c, [n], [self.P3], kind="note")
        self.assertIn("WRONG_PERIOD", codes(wrong))

    def test_a_whole_number_with_no_unit_in_a_note_is_yuan_and_a_decimal_is_not_read(self):
        values = [a["value"] for a in cl.note_figures({"text": "2025审计费183600和2026Q1审计费40000", "period": None}, [P2])["amounts"]]
        self.assertEqual(sorted(values), [40000.0, 183600.0])
        self.assertEqual(cl.note_figures({"text": "合计 | Detail 23: 1234.56789012345", "period": None}, [P2])["amounts"], [])
        self.assertEqual(cl.note_figures({"text": "新增租赁面积仅41250平方米", "period": None}, [P2])["amounts"], [])

    def test_a_period_inside_a_bracket_belongs_to_the_amount_written_after_it(self):
        rows = [("甲所", "detail", {P2: 183600, self.P3: 223600}), ("其他", "detail", {P2: 100000, self.P3: 100000}),
                ("Total", "total", {P2: 283600, self.P3: 323600})]
        c = build(rows=rows, notes=["2025审计费183600和2026Q1审计费40000"], periods=(P2, self.P3), account="其他应付款")
        v = verdict("其中甲所22.36万元（含2025年审计费18.36万元和2026年一季度审计费4.00万元）", c,
                    [ref(c, self.P3, "甲所"), c.notes[0]["ref"]], [self.P3])
        self.assertEqual(codes(v), set(), v["findings"])
        # a bracket holding only a period still labels the amount before it
        labelled = verdict("甲所余额18.36万元（2025年12月31日）", c, [ref(c, P2, "甲所"), ref(c, self.P3, "甲所")], [P2, self.P3])
        self.assertNotIn("WRONG_PERIOD", codes(labelled), labelled["findings"])
        swapped = verdict("甲所余额22.36万元（2025年12月31日）", c, [ref(c, P2, "甲所"), ref(c, self.P3, "甲所")], [P2, self.P3])
        self.assertIn("WRONG_PERIOD", codes(swapped))


class ReviewFindingsTrial4(unittest.TestCase):
    """Wrong sentences the fourth trial's sentence-level review found unmarked, and right ones it found marked (2026-11-09)."""
    P0, P3 = "2023-12-31", "2026-03-31"

    def test_the_rest_must_be_the_rest_of_what_the_sentence_did_not_name(self):
        rows = [("会计服务费", "detail", {P2: 75000}), ("审计费", "detail", {P2: 50000}), ("法律咨询费", "detail", {P2: 49000}),
                ("招待费", "detail", {P2: 14000}), ("通讯费", "detail", {P2: 1300}), ("办公费", "detail", {P2: 700}),
                ("Total", "total", {P2: 190000})]
        c = build(rows=rows, notes=[], statement="IS", periods=(P2,), account="管理费用")
        rest = cl.derive_sum(c, [ref(c, P2, "通讯费"), ref(c, P2, "办公费")])["ref"]
        named = [ref(c, P2, line) for line in ("会计服务费", "审计费", "法律咨询费")]
        short = verdict("其中会计服务费7.5万元、审计费5.0万元、法律咨询费4.9万元，其余2项合计0.2万元", c, named + [rest], [P2])
        self.assertIn("REST_INCOMPLETE", codes(short))                     # 招待费 is in neither the named lines nor the rest
        full = verdict("其中会计服务费7.5万元、审计费5.0万元、法律咨询费4.9万元、招待费1.4万元，其余2项合计0.2万元", c,
                       named + [ref(c, P2, "招待费"), rest], [P2])
        self.assertNotIn("REST_INCOMPLETE", codes(full), full["findings"])

    def test_a_notes_rounding_gives_way_to_the_tabs_figure(self):
        rows = [("在建工程", "detail", {self.P0: 187654321, P2: 0}), ("Total", "total", {self.P0: 187654321, P2: 0})]
        c = build(rows=rows, notes=["2023年在建工程余额1.87亿元，系二期项目的开发建设成本"], periods=(self.P0, P2), account="在建工程")
        n = c.notes[0]["ref"]
        v = verdict("2023年12月31日在建工程余额为1.87亿元", c, [n], [self.P0])
        self.assertIn("NOTE_FIGURE_ROUNDED", codes(v))
        v = verdict("2023年12月31日在建工程余额为1.88亿元", c, [ref(c, self.P0), n], [self.P0])
        self.assertEqual(codes(v), set(), v["findings"])

    def test_in_an_expense_account_a_positive_gain_or_loss_line_is_a_loss(self):
        rows = [("利息支出", "detail", {P1: 13000000, P2: 13700000}), ("汇兑损益", "detail", {P1: -3100000, P2: 5300000}),
                ("Total", "total", {P1: 9900000, P2: 19000000})]
        c = build(rows=rows, notes=[], statement="IS", account="财务费用")
        self.assertIn("GAIN_LOSS_REVERSED", codes(verdict("2025年度汇兑损益收益530.0万元", c, [ref(c, P2, "汇兑损益")], [P2])))
        self.assertEqual(codes(verdict("2025年度汇兑净损失530.0万元", c, [ref(c, P2, "汇兑损益")], [P2])), set())
        self.assertIn("GAIN_LOSS_REVERSED", codes(verdict("2024年度汇兑损益收益-310.0万元", c, [ref(c, P1, "汇兑损益")], [P1])))
        self.assertEqual(codes(verdict("2024年度汇兑净收益310.0万元", c, [ref(c, P1, "汇兑损益")], [P1])), set())

    def test_an_adjustment_word_about_the_other_account_of_the_entry(self):
        rows = [("银行借款", "detail", {P2: 25000000}), ("Total", "total", {P2: 25000000})]
        c = build(rows=rows, notes=["「2025」管理层调整：+2,500.0万元（调增）（对方科目：长期借款）"], periods=(P2,),
                  account="一年内到期的非流动负债")
        n = c.notes[0]["ref"]
        v = verdict("2025年管理层调整调增2,500.0万元，相应调减长期借款", c, [n], [P2])
        self.assertNotIn("SIGN_ERROR", codes(v), v["findings"])
        self.assertIn("SIGN_ERROR", codes(verdict("2025年管理层调整调减2,500.0万元", c, [n], [P2])))

    def test_two_of_the_cited_lines_may_be_summed(self):
        rows = [("土地-一期", "detail", {self.P3: 61050256}), ("土地-二期", "detail", {self.P3: 59996924}),
                ("房屋", "detail", {self.P3: 544227700}), ("Total", "total", {self.P3: 665274880})]
        c = build(rows=rows, notes=[], periods=(self.P3,), account="固定资产")
        cites = [ref(c, self.P3, line) for line in ("土地-一期", "土地-二期", "房屋")]
        text = "其中土地使用权净值约{}亿元（一期6105.0万元、二期5999.7万元），房屋净值5.44亿元"
        self.assertEqual(codes(verdict(text.format("1.21"), c, cites, [self.P3])), set())
        self.assertIn("AMOUNT_UNMATCHED", codes(verdict(text.format("1.25"), c, cites, [self.P3])))

    def test_a_balance_sheet_account_named_with_fei_yong_is_not_an_expense(self):
        from fdd_utils.workbook.authority import _is_expense
        self.assertFalse(_is_expense("长期待摊费用"))      # its bridge adjustment was turned: an increase shown as 调减
        self.assertFalse(_is_expense("开发支出"))
        self.assertTrue(_is_expense("管理费用"))
        self.assertTrue(_is_expense("营业外支出"))


class ReviewFindingsTrial5(unittest.TestCase):
    """Refusals read from the fourth and fifth trials' review files (2026-11-09): right sentences marked red or orange."""
    P0, P3 = "2023-12-31", "2026-03-31"

    def test_a_starred_counterparty_is_the_same_line_as_the_prose_name(self):
        rows = [("*甲建设有限公司", "detail", {P2: 700000}), ("二期总包结算", "detail", {P2: 690000}),
                ("Total", "total", {P2: 800000})]
        c = build(rows=rows, notes=["*甲建设有限公司 | 应付工程款"], periods=(P2,), account="应付账款")
        self.assertEqual(cl.cause_conflicts("其中甲建设有限公司的应付工程款70.0万元，包括二期总包结算69.0万元", c.notes[0]["text"], c), [])
        self.assertTrue(cl.cause_conflicts("其中二期总包结算的应付工程款69.0万元", c.notes[0]["text"], c))   # names only the other line

    def test_a_negated_direction_word_is_no_direction(self):
        self.assertEqual(cl.direction_words("2025年度实收资本无变动，无新增投入"), [])
        self.assertEqual([w["word"] for w in cl.direction_words("实收资本未增加，借款减少")], ["减少"])

    def test_bu_answers_a_negation(self):
        note = "该余额的性质并非全部为租金，受限于信息，无法完整明确余额性质"
        self.assertEqual(cl.cause_conflicts("建议关注该余额性质不明确的问题", note), [])

    def test_the_amount_after_you_is_where_the_year_began(self):
        rows = [("Total", "total", {self.P0: 250000000, P1: 480000000})]
        c = build(rows=rows, notes=[], periods=(self.P0, P1), account="固定资产")
        cites = [ref(c, self.P0), ref(c, P1)]
        v = verdict("2024年固定资产由2.50亿元增至4.80亿元", c, cites, [self.P0, P1])
        self.assertNotIn("WRONG_PERIOD", codes(v), v["findings"])
        swapped = verdict("2024年固定资产由4.80亿元降至2.50亿元", c, cites, [self.P0, P1])
        self.assertTrue(codes(swapped), swapped["findings"])                 # the later figure is not where the year began

    def test_a_share_of_a_cited_line_in_a_cited_total(self):
        rows = [("*甲公司", "detail", {P2: 600000}), ("乙公司", "detail", {P2: 150000}), ("Total", "total", {P2: 750000})]
        c = build(rows=rows, notes=[], periods=(P2,), account="应付账款")
        cites = [ref(c, P2, "*甲公司"), ref(c, P2)]
        self.assertNotIn("PERCENT_UNMATCHED", codes(verdict("2025年12月31日应付甲公司60.0万元，占应付账款余额的80.0%", c, cites, [P2])))
        self.assertIn("PERCENT_UNMATCHED", codes(verdict("2025年12月31日应付甲公司60.0万元，占应付账款余额的85.0%", c, cites, [P2])))


class ReviewFindingsTrial6(unittest.TestCase):
    """Wrong sentences the sixth trial's review found unmarked, each one recurring across trials (2026-11-10)."""

    def test_every_line_after_qizhong_is_a_make_up_and_must_say_its_basis(self):
        rows = [("利润分配-未分配利润", "detail", {P1: -500000, P2: -600000}), ("本年利润", "detail", {P1: 0, P2: -90000}),
                ("Total", "total", {P1: -500000, P2: -680000})]                 # the deck's (adjusted) total; the tab's is -690,000
        authority = {P2: {"tab": -690000.0, "financials": -680000.0}}
        c = build(rows=rows, notes=[], authority=authority, financials={P1: -500000, P2: -680000}, account="未分配利润")
        cites = [ref(c, P2, "利润分配-未分配利润"), ref(c, P2, "本年利润")]
        v = verdict("其中利润分配-未分配利润-60.0万元，本年利润-9.0万元", c, cites, [P2])
        self.assertIn("COMPOSITION_BASIS", codes(v), v["findings"])
        v = verdict("其中利润分配-未分配利润-60.0万元，本年利润-9.0万元（未经调整）", c, cites, [P2])
        self.assertNotIn("COMPOSITION_BASIS", codes(v), v["findings"])

    def test_gai_gong_si_is_sent_back_for_a_named_subject(self):
        c = build()
        v = verdict("2025年12月31日余额130.0万元，该公司为主要客户", c, [ref(c, P2)], [P2])
        self.assertIn("AMBIGUOUS_SUBJECT", {f["code"] for f in v["findings"]})
        self.assertNotEqual(v["verdict"], "verified")

    def test_a_spread_keeps_the_notes_sign(self):
        c = build(notes=["一期是5年期LPR减5BP，二期是20BP，每6个月调整一次"])
        n = c.notes[0]["ref"]
        self.assertEqual(codes(verdict("一期利率为5年期LPR减5BP，二期为20BP", c, [n], [P2], kind="note")), set())
        self.assertIn("TERM_NOT_IN_NOTE", codes(verdict("一期利率为5年期LPR减5BP，二期为LPR减20BP", c, [n], [P2], kind="note")))

class MajorErrorsPhaseA(unittest.TestCase):
    """Five major errors a frozen draft carried unmarked (Phase A, 2026-11-10), each confirmed against the team's finished
    report. Each check is for the kind of error; each test also holds a sentence of the same shape that is right."""

    def test_ageing_is_not_written_where_the_note_puts_the_years_on_maturity(self):
        c = build(notes=["系到期时间为1年以上的租户保证金，与其他应付款中账龄小于1年的保证金合计200万元"], account="长期应付款")
        v = verdict("2025年12月31日余额130.0万元，系账龄超1年的保证金", c, [ref(c, P2)], [P2])
        self.assertIn("TERM_NOT_IN_NOTE", codes(v), v["findings"])
        v = verdict("2025年12月31日余额130.0万元，系到期时间超过1年的保证金", c, [ref(c, P2)], [P2])
        self.assertNotIn("TERM_NOT_IN_NOTE", codes(v), v["findings"])
        c = build(notes=["账龄超过1年的保证金已重分类至长期应付款，金额来自账龄分析表"], account="长期应付款")
        v = verdict("2025年12月31日余额130.0万元，系账龄超1年的保证金", c, [ref(c, P2)], [P2])
        self.assertNotIn("TERM_NOT_IN_NOTE", codes(v), "the note itself states the ageing")

    def test_cost_lines_are_not_the_make_up_of_a_net_balance(self):
        rows = [("房屋-原值", "detail", {P1: 5000000, P2: 5000000}), ("房屋-累计折旧", "detail", {P1: -500000, P2: -1000000}),
                ("Total", "total", {P1: 4500000, P2: 4000000})]
        c = build(rows=rows, notes=[], account="固定资产")
        cost = ref(c, P2, "房屋-原值")
        self.assertIn("GROSS_AS_MAKE_UP", codes(verdict("其中，房屋-原值账面余额为500.0万元", c, [cost], [P2])))
        right = verdict("其中，房屋-原值账面余额为500.0万元，累计折旧-100.0万元", c, [cost, ref(c, P2, "房屋-累计折旧")], [P2])
        self.assertNotIn("GROSS_AS_MAKE_UP", codes(right), right["findings"])
        self.assertNotIn("GROSS_AS_MAKE_UP", codes(verdict("房屋-原值账面余额为500.0万元", c, [cost], [P2])), "no make-up is claimed")

    def test_no_adjustment_is_not_said_where_the_databook_records_one(self):
        def with_adjustment(amount):
            c = build(notes=[])
            c.notes.append({"id": "adj", "kind": "adjustment", "period": P2, "sheet": None, "ref": f"N{len(c.notes) + 1}",
                            "text": f"「2025」ADJ#1：{amount}万元（对方科目：毛利）；调整说明：收入截止性调整"})
            return c
        said = "示意性调整后余额与账面一致，2025年12月31日余额130.0万元"
        c = with_adjustment("+3.0")
        self.assertIn("ADJUSTMENT_DENIED", codes(verdict(said, c, [ref(c, P2)], [P2])))
        c = with_adjustment("0.0")
        self.assertNotIn("ADJUSTMENT_DENIED", codes(verdict(said, c, [ref(c, P2)], [P2])), "a nil adjustment changes nothing")
        c = build(notes=[])
        self.assertNotIn("ADJUSTMENT_DENIED", codes(verdict(said, c, [ref(c, P2)], [P2])), "nothing recorded")

    def test_an_item_is_not_put_in_one_period_when_a_note_lists_it_in_another(self):
        said = "2025年12月31日余额130.0万元，为应收2025年10-12月的水电费"
        c = build(notes=["应收2024年3月的水电费，账龄较长，可能存在减值风险"])
        v = verdict(said, c, [ref(c, P2)], [P2])
        self.assertIn("NOTE_SCOPE", {f["code"] for f in v["findings"]}, v["findings"])
        self.assertNotEqual(v["verdict"], "verified")
        c = build(notes=["应收2025年11月的水电费，已于次月开票"])
        v = verdict(said, c, [ref(c, P2)], [P2])
        self.assertNotIn("NOTE_SCOPE", {f["code"] for f in v["findings"]}, "the note's month is inside the range")

    def test_a_movement_explained_with_xi_is_a_cause(self):
        c = build(notes=[])
        mv = cl.derive_movement(c, P1, P2)
        v = verdict("2025年12月31日余额较2024年末增加30.0万元，系新增客户", c, [ref(c, P2), mv], [P1, P2], kind="movement")
        self.assertIn("CAUSE_UNSUPPORTED", {f["code"] for f in v["findings"]}, v["findings"])
        v = verdict("2025年12月31日余额130.0万元，系应收租金", c, [ref(c, P2)], [P2])
        self.assertFalse([f for f in v["findings"] if f["dimension"] == "causal"], "a balance said to be rent is no cause")


class CrossBookKinds(unittest.TestCase):
    """Kinds of major error that recurred unmarked across three portfolio books and both writers (2026-11-10). Each test also
    holds a right sentence of the same shape."""

    def test_the_databook_is_not_described_instead_of_the_company(self):
        c = build()
        self.assertIn("WORKBOOK_META", codes(verdict("该科目明细表为隐藏工作表，无法进一步拆分余额性质", c, [ref(c, P2)], [P2])))
        self.assertIn("WORKBOOK_META", codes(verdict("2025年12月31日余额130.0万元，工作底稿未更新", c, [ref(c, P2)], [P2])))
        self.assertNotIn("WORKBOOK_META", codes(verdict("该科目明细未提供，无法进一步分析构成", c, [ref(c, P2)], [P2])))

    def test_a_stated_total_is_the_sum_of_the_parts_before_it(self):
        c = build()
        cites = [ref(c, P2, "甲公司"), ref(c, P2, "乙公司"), ref(c, P2)]
        self.assertIn("SUM_STATED", codes(verdict("甲公司70.0万元，乙公司30.0万元，合计130.0万元", c, cites, [P2])))
        right = verdict("甲公司70.0万元，乙公司30.0万元，丙公司30.0万元，合计130.0万元", c, cites + [ref(c, P2, "丙公司")], [P2])
        self.assertNotIn("SUM_STATED", codes(right), right["findings"])
        self.assertNotIn("SUM_STATED", codes(verdict("主要为甲公司70.0万元、乙公司30.0万元等，合计130.0万元", c, cites, [P2])),
                         "a list said to be partial")

    def test_a_change_is_not_put_down_to_an_adjustment_larger_than_it(self):
        c = build(notes=[])
        mv = cl.derive_movement(c, P1, P2)                                   # +30.0万元
        v = verdict("较2024年末增加30.0万元，主要系管理层调整调增80.0万元所致", c, [ref(c, P2), mv], [P1, P2], kind="movement")
        self.assertIn("ADJUSTMENT_AS_MOVEMENT", {f["code"] for f in v["findings"]}, v["findings"])
        v = verdict("主要因管理层调整调增80.0万元", c, [ref(c, P2)], [P2])          # the change is the account's own
        self.assertIn("ADJUSTMENT_AS_MOVEMENT", {f["code"] for f in v["findings"]}, v["findings"])
        v = verdict("较2024年末增加30.0万元，主要系管理层调整调增25.0万元所致", c, [ref(c, P2), mv], [P1, P2], kind="movement")
        self.assertNotIn("ADJUSTMENT_AS_MOVEMENT", {f["code"] for f in v["findings"]}, "an adjustment within the change can carry it")
        v = verdict("2025年12月31日余额130.0万元，其中80.0万元系管理层调整调增", c, [ref(c, P2)], [P2])
        self.assertNotIn("ADJUSTMENT_AS_MOVEMENT", {f["code"] for f in v["findings"]}, "a part, not a reason")

    def test_a_range_of_years_takes_one_amount_each_after_fenbie(self):
        p0 = "2023-12-31"
        rows = [("甲公司", "detail", {p0: 1000000, P1: 862000, P2: 929000}), ("Total", "total", {p0: 1000000, P1: 862000, P2: 929000})]
        c = build(rows=rows, periods=(p0, P1, P2), notes=[])
        cites = [ref(c, p) for p in (p0, P1, P2)]
        for text in ("2023年至2025年各年末，余额分别为100.0万元、86.2万元和92.9万元",
                     "2023-2025年各年末余额分别为100.0万元、86.2万元、92.9万元"):
            v = verdict(text, c, cites, [p0, P1, P2])
            self.assertNotIn("WRONG_PERIOD", codes(v), (text, v["findings"]))
        v = verdict("2023年至2025年各年末，余额分别为86.2万元、100.0万元和92.9万元", c, cites, [p0, P1, P2])
        self.assertIn("WRONG_PERIOD", codes(v), "swapped years are still caught")

    def test_a_long_shou_ying_xiang_is_a_cause(self):
        self.assertTrue(cl._CAUSE_RE.search("主要受法律及咨询顾问费、服务费及租赁费等明细增长影响"))


class DeckDelivery20261109(unittest.TestCase):
    """What reaches the slide: the marks a person must see, and figures rounded once from the exact value."""

    def test_a_mark_survives_the_slide_texts_own_rewriting(self):
        from fdd_utils.pptx.helpers import _build_clause_segments
        from fdd_utils.pptx.payloads import _normalize_slide_commentary_text
        good, bad = "余额为130.0万元。", "其中甲公司83.85万元，调整-473.2万元。"
        slide = _normalize_slide_commentary_text(good + bad)
        self.assertNotIn(bad, slide)                                      # the slide rewrote it (rounding, 负)
        segments = _build_clause_segments(slide, [{"clause": good, "category": "data-backed"}, {"clause": bad, "category": "hallucination"}])
        self.assertIn("hallucination", [cat for _t, cat in segments], segments)

    def test_house_rounding_is_half_up_on_the_written_digits(self):
        from fdd_utils.pptx.payloads import round_to_house_precision
        self.assertEqual(round_to_house_precision("1.95万元"), "2.0万元")     # float formatting printed 1.9
        self.assertEqual(round_to_house_precision("83.85万元"), "83.9万元")

    def test_the_writer_is_shown_one_decimal_rounded_from_the_exact_value(self):
        self.assertEqual(cl._wan(123486.75), 12.3)      # shown 12.35 before, which the deck rounded again to 12.4
        self.assertEqual(cl._wan(19500), 2.0)           # an exact half rounds up
        self.assertEqual(cl._wan(1333.18), 0.1333)      # under 1万元: the exact yuan stays readable


class PercentBinding(unittest.TestCase):
    """A percentage is bound to the period, the line and the kind of ratio the sentence says, as an amount is."""

    def setUp(self):
        self.c = build()
        self.s1 = cl.derive_share(self.c, "甲公司", P1)        # 60.0%
        self.s2 = cl.derive_share(self.c, "甲公司", P2)        # 53.8%
        self.o2 = cl.derive_share(self.c, "乙公司", P2)        # 23.1%
        self.mv = cl.derive_movement(self.c, P1, P2)           # +30.0%

    def v(self, text, cites, periods=(P1, P2), kind="share"):
        return verdict(text, self.c, cites, list(periods), kind)

    def test_the_correct_pair_of_shares_is_verified(self):
        v = self.v("2024年末甲公司占比60.0%，2025年末甲公司占比53.8%", [self.s1["ref"], self.s2["ref"]])
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_shares_swapped_between_periods_fail(self):
        v = self.v("2024年末甲公司占比53.8%，2025年末甲公司占比60.0%", [self.s1["ref"], self.s2["ref"]])
        self.assertIn("WRONG_PERIOD", codes(v))
        self.assertIn("swapped", " ".join(f["message"] for f in v["findings"]))

    def test_a_share_written_against_the_wrong_line_fails(self):
        v = self.v("2025年末乙公司占比53.8%", [self.s2["ref"], self.o2["ref"]], periods=(P2,))
        self.assertIn("WRONG_LINE", codes(v))
        self.assertEqual(self.v("2025年末乙公司占比23.1%", [self.s2["ref"], self.o2["ref"]], periods=(P2,))["verdict"], "verified")

    def test_a_share_called_a_growth_rate_and_a_growth_rate_called_a_share_fail(self):
        self.assertIn("WRONG_OPERATION", codes(self.v("2025年末甲公司较2024年末增长53.8%", [self.s2["ref"]], periods=(P1, P2))))
        self.assertIn("WRONG_OPERATION", codes(self.v("2025年末甲公司占比30.0%", [self.mv["ref"], self.s2["ref"]], periods=(P1, P2))))
        self.assertEqual(self.v("2025年末较2024年末增幅30.0%", [self.mv["ref"]], kind="movement")["verdict"], "verified")

    def test_no_period_with_two_declared_and_no_line_named_are_left_for_review(self):
        v = self.v("甲公司占比60.0%，另一期53.8%", [self.s1["ref"], self.s2["ref"]])
        self.assertEqual(v["verdict"], "unverified", v["findings"])
        self.assertIn("PERIOD_UNBOUND", {f["code"] for f in v["findings"]})
        v = self.v("2025年末占比53.8%", [self.s2["ref"]], periods=(P2,))
        self.assertEqual(v["verdict"], "unverified", v["findings"])
        self.assertIn("LINE_UNBOUND", {f["code"] for f in v["findings"]})

    def test_a_share_that_fell_to_a_value_binds_to_the_later_period(self):
        v = self.v("甲公司占比由2024年末的60.0%降至53.8%", [self.s1["ref"], self.s2["ref"]])
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_the_movement_percent_from_two_cited_totals_is_still_computed_by_the_verifier(self):
        v = verdict("较2024年末增加30.0万元，增幅30.0%", self.c, [ref(self.c, P1), ref(self.c, P2)], [P1, P2], "movement")
        self.assertEqual(v["verdict"], "verified", v["findings"])


class DirectionAndSign(unittest.TestCase):
    """A direction word is checked against the quantity it describes (the amount, or the share), and a
    percentage keeps its sign. Fixtures are built so the amount and the share move in OPPOSITE ways:
      UP  甲公司 60.0万 -> 70.0万 (amount up),   share 60.0% -> 53.8% (share down); 乙公司 amount and share both down
      DN  甲公司 60.0万 -> 50.0万 (amount down), share 60.0% -> 62.5% (share up);   total 100.0万 -> 80.0万 (-20.0%)
    """

    DN_ROWS = [("甲公司", "detail", {P1: 600000, P2: 500000}), ("乙公司", "detail", {P1: 400000, P2: 300000}),
               ("Total", "total", {P1: 1000000, P2: 800000})]

    def setUp(self):
        self.up, self.dn = build(), build(self.DN_ROWS)

    def shares(self, c, line="甲公司"):
        return [cl.derive_share(c, line, P1)["ref"], cl.derive_share(c, line, P2)["ref"]]

    def amounts(self, c, line="甲公司"):
        return [ref(c, P1, line), ref(c, P2, line)]

    def check(self, c, text, cites, kind="share", periods=(P1, P2), **extra):
        return verdict(text, c, cites, list(periods), kind, **extra)

    def failed(self, v, code):
        self.assertEqual(v["verdict"], "failed", v["findings"])
        self.assertIn(code, codes(v))

    def verified(self, v):
        self.assertEqual(v["verdict"], "verified", v["findings"])

    # -- the three cases the reviewer reproduced ----------------------------------------------------------
    def test_a_share_that_fell_is_not_verified_as_rising_and_the_correct_wording_is_not_rejected(self):
        s, a = self.shares(self.up), self.amounts(self.up)
        wrong = "甲公司占比由2024年末的60.0%升至2025年末的53.8%"
        right = "甲公司占比由2024年末的60.0%降至2025年末的53.8%"
        for cites in (s, s + a):            # citing the amounts too is what made the right wording fail
            self.failed(self.check(self.up, wrong, cites), "SIGN_ERROR")
            self.verified(self.check(self.up, right, cites))

    def test_the_second_figure_of_an_elliptical_sentence_is_the_share_too(self):
        s = self.shares(self.up)
        self.failed(self.check(self.up, "2024年末甲公司占比60.0%，2025年末升至53.8%", s + self.amounts(self.up)), "SIGN_ERROR")
        self.verified(self.check(self.up, "2024年末甲公司占比60.0%，2025年末降至53.8%", s + self.amounts(self.up)))

    def test_a_negative_sign_on_a_share_is_an_error(self):
        v = self.check(self.up, "2025年末甲公司占比-53.8%", [self.shares(self.up)[1]], periods=(P2,))
        self.failed(v, "SIGN_ERROR")
        self.assertIn("negative", " ".join(f["message"] for f in v["findings"]))
        self.assertIn("SIGN_ERROR", codes(self.check(self.up, "2025年末甲公司占比－53.8%", [self.shares(self.up)[1]], periods=(P2,))))
        self.verified(self.check(self.up, "2025年末甲公司占比53.8%", [self.shares(self.up)[1]], periods=(P2,)))

    def test_the_level_word_after_a_direction_does_not_turn_a_share_into_a_growth_rate(self):
        s = self.shares(self.up)
        self.verified(self.check(self.up, "甲公司占比由2024年末的60.0%下降至2025年末的53.8%", s))
        self.failed(self.check(self.up, "甲公司占比由2024年末的60.0%上升至2025年末的53.8%", s), "SIGN_ERROR")

    # -- amount and share move in opposite ways -------------------------------------------------------------
    def test_amount_up_and_share_down_each_word_goes_to_its_own_quantity(self):
        both = self.shares(self.up) + self.amounts(self.up)
        amount, share = "甲公司余额由2024年末的60.0万元{a}2025年末的70.0万元", "甲公司占比由2024年末的60.0%{s}2025年末的53.8%"
        for joiner in ("，", "但"):
            self.verified(self.check(self.up, amount.format(a="增至") + joiner + share.format(s="降至"), both, kind="composition"))
            self.failed(self.check(self.up, amount.format(a="降至") + joiner + share.format(s="降至"), both, kind="composition"), "SIGN_ERROR")
            self.failed(self.check(self.up, amount.format(a="增至") + joiner + share.format(s="升至"), both, kind="composition"), "SIGN_ERROR")

    def test_amount_down_and_share_up_each_word_goes_to_its_own_quantity(self):
        both = self.shares(self.dn) + self.amounts(self.dn)
        amount, share = "甲公司余额由2024年末的60.0万元{a}2025年末的50.0万元", "甲公司占比由2024年末的60.0%{s}2025年末的62.5%"
        self.verified(self.check(self.dn, amount.format(a="减至") + "，" + share.format(s="升至"), both, kind="composition"))
        self.failed(self.check(self.dn, amount.format(a="增至") + "，" + share.format(s="升至"), both, kind="composition"), "SIGN_ERROR")
        self.failed(self.check(self.dn, amount.format(a="减至") + "，" + share.format(s="降至"), both, kind="composition"), "SIGN_ERROR")

    def test_a_share_is_not_confirmed_by_the_amount_moving_that_way_nor_the_amount_by_the_share(self):
        s_only, a_only = self.shares(self.up), self.amounts(self.up)
        self.failed(self.check(self.up, "甲公司余额增加", s_only, kind="movement"), "DIRECTION_UNSUPPORTED")
        self.failed(self.check(self.up, "甲公司占比上升", a_only), "DIRECTION_UNSUPPORTED")
        self.failed(self.check(self.up, "甲公司占比下降", [self.shares(self.up)[1]]), "DIRECTION_UNSUPPORTED")

    def test_a_direction_the_sentence_does_not_attach_to_a_quantity_waits_for_a_person_when_the_readings_differ(self):
        both = self.shares(self.up) + self.amounts(self.up)
        v = self.check(self.up, "甲公司较上年下降", both)
        self.assertEqual(v["verdict"], "unverified", v["findings"])
        self.assertIn("DIRECTION_UNBOUND", {f["code"] for f in v["findings"]})
        # both readings agree: nothing to guess
        self.verified(self.check(self.up, "乙公司较上年下降", self.shares(self.up, "乙公司") + self.amounts(self.up, "乙公司")))
        # only one quantity is cited: that is the reading the citations support
        self.verified(self.check(self.up, "甲公司较上年下降", self.shares(self.up)))
        self.failed(self.check(self.up, "甲公司较上年上升", self.shares(self.up)), "SIGN_ERROR")

    def test_two_lines_moving_opposite_ways_are_each_checked_against_their_own_figures(self):
        cites = self.amounts(self.up) + self.amounts(self.up, "乙公司")
        line_a, line_b = "甲公司余额由2024年末的60.0万元增至2025年末的70.0万元", "乙公司余额由2024年末的40.0万元{w}2025年末的30.0万元"
        self.verified(self.check(self.up, line_a + "，" + line_b.format(w="减至"), cites, kind="composition"))
        self.failed(self.check(self.up, line_a + "，" + line_b.format(w="增至"), cites, kind="composition"), "SIGN_ERROR")
        # the named line has no movement cited, the total's does not stand in for it
        total = [ref(self.up, P1), ref(self.up, P2)]
        self.failed(self.check(self.up, "其中甲公司较2024年末减少", total, kind="movement"), "DIRECTION_UNSUPPORTED")

    # -- signed percentages -----------------------------------------------------------------------------------
    def test_a_change_percentage_keeps_its_sign_and_a_drop_of_x_is_not_a_negative_ratio_by_accident(self):
        d = cl.derive_movement(self.dn, P1, P2)                       # -20.0%
        c = lambda text, **kw: self.check(self.dn, text, [d["ref"]], kind="movement", **kw)
        self.verified(c("较2024年末减少20.0万元，降幅20.0%"))
        self.verified(c("较2024年末减少20.0万元，变动幅度-20.0%"))
        self.verified(c("较2024年末减少20.0万元，变动幅度20.0%"))      # a magnitude beside a neutral word
        self.failed(c("较2024年末减少20.0万元，增幅20.0%"), "SIGN_ERROR")
        self.failed(c("较2024年末减少20.0万元，变动幅度+20.0%"), "SIGN_ERROR")
        up = cl.derive_movement(self.up, P1, P2)                      # +30.0%
        self.failed(self.check(self.up, "较2024年末增加30.0万元，变动幅度-30.0%", [up["ref"]], kind="movement"), "SIGN_ERROR")
        self.verified(self.check(self.up, "较2024年末增加30.0万元，增幅30.0%", [up["ref"]], kind="movement"))

    def test_an_unsigned_percentage_that_names_neither_a_sign_nor_a_direction_is_left_for_review_when_it_fell(self):
        d, up = cl.derive_movement(self.dn, P1, P2), cl.derive_movement(self.up, P1, P2)
        v = self.check(self.dn, "2025年末同比20.0%", [d["ref"]], kind="movement")
        self.assertEqual(v["verdict"], "unverified", v["findings"])
        self.assertIn("PERCENT_SIGN_UNSTATED", {f["code"] for f in v["findings"]})
        self.verified(self.check(self.up, "2025年末同比30.0%", [up["ref"]], kind="movement"))      # a rise reads as written

    def test_the_sign_is_read_from_the_text_and_a_range_dash_is_not_a_minus_sign(self):
        sign = lambda text: [p["sign"] for p in cl.text_percents(text)]
        self.assertEqual(sign("较上年-40%"), ["-"])
        self.assertEqual(sign("（-40.5%）"), ["-"])
        self.assertEqual(sign("同比−40%"), ["-"])          # U+2212
        self.assertEqual(sign("同比－40%"), ["-"])          # full-width
        self.assertEqual(sign("增长+5%"), ["+"])
        self.assertEqual(sign("占比40%"), [""])
        self.assertEqual(sign("占比在30%-40%之间"), ["", ""])
        self.assertEqual(sign("占比从30% -40%"), ["", ""])
        self.assertEqual(sign("占比-40%至-30%"), ["-", "-"])

    # -- percentage points --------------------------------------------------------------------------------------
    def test_percentage_points_are_the_difference_of_the_two_shares_and_carry_a_direction(self):
        s = self.shares(self.up, "乙公司")                             # 40.0% -> 23.1%
        self.verified(self.check(self.up, "乙公司占比下降16.9个百分点", s))
        self.failed(self.check(self.up, "乙公司占比上升16.9个百分点", s), "SIGN_ERROR")
        self.failed(self.check(self.up, "乙公司占比下降17.9个百分点", s), "PERCENT_UNMATCHED")
        self.assertNotEqual(self.check(self.up, "乙公司占比下降16.9%", s)["verdict"], "verified")     # points are not percent

    def test_a_long_line_name_with_a_period_between_it_and_the_figure_still_binds(self):
        name = "Provision for bad and doubtful debts and amounts due from related parties"           # 73 characters
        long = build([("甲公司", "detail", {P1: 600000, P2: 700000}), (name, "detail", {P1: 400000, P2: 300000}),
                      ("Total", "total", {P1: 1000000, P2: 1000000})])
        s = [cl.derive_share(long, name, P1)["ref"], cl.derive_share(long, name, P2)["ref"]]
        self.verified(self.check(long, f"{name}占比由2024年末的40.0%降至2025年末的30.0%", s))
        self.failed(self.check(long, f"{name}占比由2024年末的40.0%升至2025年末的30.0%", s), "SIGN_ERROR")
        self.failed(self.check(long, f"甲公司占比由2024年末的40.0%降至2025年末的30.0%", s), "WRONG_LINE")

    # -- a deduction line: its share is negative, and the sentence says which way it reads it -----------------------
    def test_a_deduction_lines_share_is_read_as_its_size_unless_the_sentence_writes_a_minus(self):
        contra = build([("甲公司", "detail", {P1: 600000, P2: 700000}), ("坏账准备", "detail", {P1: -100000, P2: -150000}),
                        ("Total", "total", {P1: 500000, P2: 550000})])                  # 坏账准备 -20.0% -> -27.3%
        s = [cl.derive_share(contra, "坏账准备", P1)["ref"], cl.derive_share(contra, "坏账准备", P2)["ref"]]
        ok = lambda text, cites=s, periods=(P1, P2): self.assertEqual(self.check(contra, text, cites, periods=periods)["verdict"], "verified",
                                                                  self.check(contra, text, cites, periods=periods)["findings"])
        ok("坏账准备占比由2024年末的20.0%升至2025年末的27.3%")                       # its size grew
        self.failed(self.check(contra, "坏账准备占比由2024年末的20.0%降至2025年末的27.3%", s), "SIGN_ERROR")
        ok("坏账准备占比由2024年末的-20.0%降至2025年末的-27.3%")                     # written signed: it fell
        self.failed(self.check(contra, "坏账准备占比由2024年末的-20.0%升至2025年末的-27.3%", s), "SIGN_ERROR")
        ok("2025年末坏账准备占比27.3%", [s[1]], (P2,))
        ok("2025年末坏账准备占比-27.3%", [s[1]], (P2,))
        self.failed(self.check(contra, "2025年末坏账准备占比+27.3%", [s[1]], periods=(P2,)), "SIGN_ERROR")

    # -- words that describe a cause are not the account's direction ----------------------------------------------
    def test_a_direction_word_on_the_cause_side_is_left_to_the_cause_check(self):
        d = cl.derive_movement(self.dn, P1, P2)
        for text in ("应收账款余额较2024年末减少20.0万元，主要系甲公司回款增加所致",
                     "由于甲公司回款增加，应收账款余额较2024年末减少20.0万元",
                     "甲公司回款增加导致应收账款余额较2024年末减少20.0万元"):
            v = self.check(self.dn, text, [d["ref"]], kind="movement", inference=True)
            self.assertNotIn("SIGN_ERROR", codes(v), (text, v["findings"]))
            self.assertEqual(v["verdict"], "verified_inference", (text, v["findings"]))
        flipped = self.check(self.dn, "应收账款余额较2024年末增加20.0万元，主要系甲公司回款增加所致", [d["ref"]], kind="movement", inference=True)
        self.assertIn("SIGN_ERROR", codes(flipped))


class KindAndInferenceAreMetadata(unittest.TestCase):
    """`kind`, `inference` and `cross_account` are written by whoever wrote the sentence. None of them may decide
    which checks a sentence needs or whether a known financial error is let through: the text (what it asserts) and
    the cited evidence do. The same sentence is run under every legal kind, with and without inference=true."""

    KINDS = tuple(cl.CLAIM_KINDS) + ("bogus", "", None)         # an unknown kind is read as 'amount'
    SETTINGS = [(kind, inference) for kind in KINDS for inference in (False, True)]

    def setUp(self):
        self.up, self.dn = build(), build(DirectionAndSign.DN_ROWS)
        rows = [("甲公司", "detail", {P1: 500000, P2: 700000}), ("乙公司", "detail", {P1: 300000, P2: 300000}),
                ("丙公司", "detail", {P1: 0, P2: 300000}), ("Total", "total", {P1: 1000000, P2: 1300000})]
        self.repl = build(rows, financials={P1: 1000000.0, P2: 1300000.0}, authority={P1: {"tab": 800000.0, "financials": 1000000.0}})
        self.split = build(financials={P1: 1000000.0, P2: 1500000.0})          # tab and Financials disagree, nothing chose
        stub = "2026-01-31"
        self.ann = build([("租金", "detail", {p: 120000 for p in (P1, P2, stub)}), ("Total", "total", {p: 120000 for p in (P1, P2, stub)})],
                         statement="IS", sheet="Rev", periods=(P1, P2, stub), account="营业收入", notes=None)
        self.stub = stub

    # -- helpers ---------------------------------------------------------------------------------------------
    def shares(self, c, line="甲公司"):
        return [cl.derive_share(c, line, P1)["ref"], cl.derive_share(c, line, P2)["ref"]]

    def run_all(self, c, text, cites, periods, **extra):
        """{(kind, inference): verdict} for the same sentence."""
        out = {}
        for kind, inference in self.SETTINGS:
            claim = {"account": c.account, "text": text, "periods": list(periods), "cites": cites, "inference": inference, **extra}
            if kind is not None:
                claim["kind"] = kind
            out[(kind, inference)] = cl.verify_claim(claim, {c.account: c})
        return out

    @staticmethod
    def raised(v):
        return {f["code"] for f in v["findings"] if f["severity"] in ("failed", "review")}

    def never_verified(self, c, text, cites, periods, code, **extra):
        results = self.run_all(c, text, cites, periods, **extra)
        for (kind, inference), v in results.items():
            self.assertNotIn(v["verdict"], ("verified", "verified_inference"), (kind, inference, text, v["findings"]))
            self.assertIn(code, self.raised(v), (kind, inference, text, self.raised(v)))
        self.same_for_every_kind(results, text)

    def same_for_every_kind(self, results, text):
        for inference in {i for (_k, i) in results}:
            outcomes = {(v["verdict"], tuple(sorted(self.raised(v)))) for (k, i), v in results.items() if i == inference}
            self.assertEqual(len(outcomes), 1, (inference, text, outcomes))

    def always(self, c, text, cites, periods, verdict_expected, inference=False, **extra):
        results = {key: v for key, v in self.run_all(c, text, cites, periods, **extra).items() if key[1] == inference}
        for key, v in results.items():
            self.assertEqual(v["verdict"], verdict_expected, (key, text, v["findings"]))
        self.same_for_every_kind(results, text)

    # -- known errors stay errors under every kind and with inference=true ---------------------------------------
    def test_a_wrong_direction_of_the_amount_is_not_verified_under_any_kind(self):
        up, dn = cl.derive_movement(self.up, P1, P2)["ref"], cl.derive_movement(self.dn, P1, P2)["ref"]
        self.never_verified(self.up, "应收账款余额较2024年末减少30.0万元", [up], (P1, P2), "SIGN_ERROR")
        self.never_verified(self.dn, "应收账款余额较2024年末增加20.0万元", [dn], (P1, P2), "SIGN_ERROR")
        self.never_verified(self.up, "应收账款较2024年末减少", [up], (P1, P2), "SIGN_ERROR")

    def test_a_wrong_result_clause_is_not_hidden_by_a_cause_clause_or_a_cause_kind(self):
        up = cl.derive_movement(self.up, P1, P2)["ref"]
        self.never_verified(self.up, "应收账款余额较2024年末减少30.0万元，主要系租金回款延迟所致", [up], (P1, P2), "SIGN_ERROR")
        self.never_verified(self.up, "应收账款较2024年末下降，主要系回款增加", [up], (P1, P2), "SIGN_ERROR")
        self.never_verified(self.up, "由于回款增加，应收账款余额较2024年末减少30.0万元", [up], (P1, P2), "SIGN_ERROR")

    def test_a_cause_clause_that_states_a_checkable_direction_of_a_named_line_is_checked_too(self):
        cites = [cl.derive_movement(self.up, P1, P2)["ref"], ref(self.up, P1, "甲公司"), ref(self.up, P2, "甲公司")]
        right = "应收账款余额较2024年末增加30.0万元，主要系甲公司余额增加10.0万元所致"
        self.always(self.up, right, cites, (P1, P2), "verified_inference", inference=True)
        self.never_verified(self.up, right.replace("余额增加10.0万元", "余额减少10.0万元"), cites, (P1, P2), "SIGN_ERROR")

    def test_a_direction_nothing_cited_backs_is_not_verified_under_any_kind(self):
        self.never_verified(self.up, "应收账款余额大幅增加", [], (P1, P2), "DIRECTION_UNSUPPORTED")
        self.never_verified(self.up, "甲公司占比下降", [self.shares(self.up)[1]], (P1, P2), "DIRECTION_UNSUPPORTED")
        self.never_verified(self.up, "甲公司占比上升", [ref(self.up, P1, "甲公司"), ref(self.up, P2, "甲公司")], (P1, P2), "DIRECTION_UNSUPPORTED")

    def test_a_share_and_its_sign_are_checked_under_any_kind(self):
        s = self.shares(self.up)
        self.never_verified(self.up, "甲公司占比由2024年末的60.0%升至2025年末的53.8%", s, (P1, P2), "SIGN_ERROR")
        self.never_verified(self.up, "2025年末甲公司占比-53.8%", [s[1]], (P2,), "SIGN_ERROR")
        self.never_verified(self.up, "2024年末甲公司占比53.8%，2025年末甲公司占比60.0%", s, (P1, P2), "WRONG_PERIOD")
        dn = cl.derive_movement(self.dn, P1, P2)["ref"]
        self.never_verified(self.dn, "较2024年末减少20.0万元，增幅20.0%", [dn], (P1, P2), "SIGN_ERROR")
        self.never_verified(self.dn, "较2024年末减少20.0万元，变动幅度+20.0%", [dn], (P1, P2), "SIGN_ERROR")

    def test_amount_period_unit_and_rounding_errors_are_not_verified_under_any_kind(self):
        t1, t2 = ref(self.up, P1), ref(self.up, P2)
        mv = cl.derive_movement(self.up, P1, P2)["ref"]
        self.never_verified(self.up, "2024年末余额130万元，2025年末余额100万元", [t1, t2], (P1, P2), "WRONG_PERIOD")
        self.never_verified(self.up, "2025年12月31日余额100.0万元", [t2], (P2,), "AMOUNT_ELSEWHERE")
        self.never_verified(self.up, "2025年12月31日余额130.0亿元", [t2], (P2,), "UNIT_ERROR")
        self.never_verified(self.up, "2025年12月31日余额130.1万元", [t2], (P2,), "AMOUNT_UNMATCHED")
        self.never_verified(self.up, "较2024年末增加30.0万元，增幅35.0%", [mv], (P1, P2), "PERCENT_UNMATCHED")

    def test_lines_and_details_are_checked_under_any_kind(self):
        self.never_verified(self.up, "2024年末甲公司与乙公司合计100.0万元", [ref(self.up, P1)], (P1,), "LINE_NOT_CITED")
        self.never_verified(self.up, "2025年末其中乙公司30.0万元，甲公司为主要客户", [ref(self.up, P2, "乙公司")], (P2,), "LINE_NOT_CITED")
        self.never_verified(self.up, "2025年12月31日，其中乙公司30.0万元", [ref(self.up, P2, "丙公司")], (P2,), "WRONG_LINE")
        self.never_verified(self.repl, "2024年12月31日余额主要为甲公司50.0万元", [ref(self.repl, P1, "甲公司")], (P1,), "DETAIL_NOT_PERMITTED")
        self.never_verified(self.repl, "2024年12月31日该科目无余额", [ref(self.repl, P1)], (P1,), "NIL_NOT_PERMITTED")

    def test_a_replaced_or_disputed_total_cannot_be_quoted_as_the_balance_by_calling_the_claim_a_difference(self):
        self.never_verified(self.repl, "2024年12月31日余额80.0万元", [ref(self.repl, P1, basis=ec.BASIS_RAW)], (P1,), "WRONG_BASIS")
        self.never_verified(self.split, "2025年12月31日余额130.0万元", [ref(self.split, P2)], (P2,), "TOTAL_NOT_DESCRIBABLE")

    def test_annualisation_rules_hold_under_any_kind_and_inference_never_excuses_the_figure(self):
        a = cl.derive_annualized(self.ann, self.stub)["ref"]
        self.never_verified(self.ann, "2026年1月31日全年收入144.0万元", [a], (self.stub,), "ANNUALIZATION_UNLABELLED")
        self.never_verified(self.ann, "2026年1月31日年化收入150.0万元，预计全年收入将达到该水平", [a], (self.stub,), "AMOUNT_UNMATCHED")
        self.never_verified(self.ann, "2026年1月31日年化收入14.4万元", [a], (self.stub,), "UNIT_ERROR")
        # what inference does waive: a linear annualisation worded as a forecast, with the figure itself still checked
        text = "2026年1月31日年化收入144.0万元，预计全年收入将达到该水平"
        self.assertIn("ANNUALIZED_AS_FORECAST", self.raised(self.run_all(self.ann, text, [a], (self.stub,))[("amount", False)]))
        self.assertNotIn("ANNUALIZED_AS_FORECAST", self.raised(self.run_all(self.ann, text, [a], (self.stub,))[("amount", True)]))

    def test_the_disagreement_itself_can_be_described_under_any_kind(self):
        d = cl.derive_difference(self.repl, P1)["ref"]
        self.always(self.repl, "2024年12月31日，账面明细与报表相差20.0万元", [d], (P1,), "verified")
        d2 = cl.derive_difference(self.split, P2)["ref"]
        self.always(self.split, "2025年12月31日账面明细与报表相差20.0万元", [d2], (P2,), "verified")

    def test_a_cause_with_no_note_needs_inference_to_be_marked_not_to_be_checked(self):
        c = build(notes=None)
        text = "2025年12月31日应收账款余额130.0万元，主要系租金回款延迟所致"
        self.always(c, text, [ref(c, P2)], (P2,), "failed")
        self.always(c, text, [ref(c, P2)], (P2,), "verified_inference", inference=True)
        # but the number under the marked cause is still the number
        self.never_verified(c, text.replace("130.0万元", "100.0万元"), [ref(c, P2)], (P2,), "AMOUNT_ELSEWHERE")
        self.never_verified(c, text.replace("130.0万元", "130.0亿元"), [ref(c, P2)], (P2,), "UNIT_ERROR")

    def test_a_cited_note_makes_the_check_not_the_declared_kind(self):
        note = self.up.notes[0]["ref"]
        text = "2025年12月31日应收账款余额130.0万元，主要系甲公司租金延迟收取所致"
        self.always(self.up, text, [ref(self.up, P2)], (P2,), "verified", cause_cites=[note])
        self.never_verified(self.up, text.replace("130.0万元", "100.0万元"), [ref(self.up, P2)], (P2,), "AMOUNT_ELSEWHERE", cause_cites=[note])

    # -- a correct sentence stays correct whatever it is labelled ----------------------------------------------
    def test_correct_sentences_are_verified_under_every_kind(self):
        s, a = self.shares(self.up), [ref(self.up, P1, "甲公司"), ref(self.up, P2, "甲公司")]
        dn = cl.derive_movement(self.dn, P1, P2)["ref"]
        self.always(self.up, "2025年12月31日，应收账款余额130.0万元", [ref(self.up, P2)], (P2,), "verified")
        self.always(self.up, "甲公司占比由2024年末的60.0%降至2025年末的53.8%", s, (P1, P2), "verified")
        self.always(self.up, "甲公司余额由2024年末的60.0万元增至2025年末的70.0万元，甲公司占比由2024年末的60.0%降至2025年末的53.8%",
                    s + a, (P1, P2), "verified")
        self.always(self.dn, "较2024年末减少20.0万元，变动幅度-20.0%", [dn], (P1, P2), "verified")
        self.always(self.dn, "应收账款余额较2024年末减少20.0万元，降幅20.0%", [dn], (P1, P2), "verified")

    def test_correct_cause_sentences_stay_correct_whatever_the_kind(self):
        """The result clause is checked against the movement, the cause clause is left to the cause check."""
        dn, up = cl.derive_movement(self.dn, P1, P2)["ref"], cl.derive_movement(self.up, P1, P2)["ref"]
        for text in ("应收账款余额较2024年末减少20.0万元，主要系甲公司回款增加所致",
                     "由于甲公司回款增加，应收账款余额较2024年末减少20.0万元",
                     "甲公司回款增加导致应收账款余额较2024年末减少20.0万元"):
            self.always(self.dn, text, [dn], (P1, P2), "verified_inference", inference=True)
            self.always(self.dn, text, [dn], (P1, P2), "failed")                        # no note, not marked
        self.always(self.up, "应收账款余额较2024年末增加30.0万元，主要系租金回款延迟所致", [up], (P1, P2), "verified_inference", inference=True)

    def test_a_direction_that_cannot_be_placed_on_either_side_of_a_cause_waits_for_a_person(self):
        dn = cl.derive_movement(self.dn, P1, P2)["ref"]
        for text in ("应收账款余额较2024年末减少20.0万元，主要系甲公司回款增加，坏账风险上升",
                     "应收账款余额较2024年末减少20.0万元，导致坏账风险上升"):
            results = self.run_all(self.dn, text, [dn], (P1, P2), inference=True)
            for key, v in results.items():
                if key[1]:
                    self.assertEqual(v["verdict"], "unverified", (key, text, v["findings"]))
                    self.assertIn("DIRECTION_UNBOUND", self.raised(v))
            self.same_for_every_kind({k: v for k, v in results.items() if k[1]}, text)

    # -- the other things a sentence author can declare ------------------------------------------------------------
    def test_declaring_a_claim_cross_account_does_not_make_another_accounts_figure_this_accounts(self):
        other = build([("丁公司", "detail", {P1: 500000, P2: 900000}), ("Total", "total", {P1: 500000, P2: 900000})], account="其他应收款")
        foreign = next(f["id"] for f in other.facts if f["period"] == P2 and f["role"] == "total" and f["basis"] == ec.BASIS_ADJUSTED)
        for flag in (False, True, "true"):
            for kind in self.KINDS:
                claim = {"account": self.up.account, "kind": kind or "amount", "text": "2025年12月31日余额90.0万元", "periods": [P2],
                         "cites": [foreign], "cross_account": flag}
                v = cl.verify_claim(claim, {self.up.account: self.up, other.account: other})
                self.assertNotIn(v["verdict"], ("verified", "verified_inference"), (flag, kind, v["findings"]))
                self.assertTrue({"WRONG_ACCOUNT", "CROSS_ACCOUNT_UNBOUND"} & self.raised(v), (flag, kind, v["findings"]))

    def test_a_flag_written_as_text_is_not_true_just_because_it_is_not_empty(self):
        c = build(notes=None)
        text = "2025年12月31日应收账款余额130.0万元，主要系租金回款延迟所致"
        for spelled in ("false", "False", "0", "no", "", None):
            claim = {"account": c.account, "kind": "amount", "text": text, "periods": [P2], "cites": [ref(c, P2)], "inference": spelled}
            self.assertEqual(cl.verify_claim(claim, {c.account: c})["verdict"], "failed", spelled)
        claim = {"account": c.account, "kind": "amount", "text": text, "periods": [P2], "cites": [ref(c, P2)], "inference": "true"}
        self.assertEqual(cl.verify_claim(claim, {c.account: c})["verdict"], "verified_inference")


class CauseIsNotJustRelevance(unittest.TestCase):
    """A note that shares words with a cause is relevant, not supporting. Contradictions are caught; the rest is marked."""

    NOTE = ["应收甲公司的租金因装修免租期延迟收取，预计下季度收回"]

    def cause(self, text, notes=None):
        c = build(notes=notes or self.NOTE)
        return verdict("2025年12月31日应收账款余额130.0万元，" + text, c, [ref(c, P2)], [P2], cause_cites=[c.notes[0]["ref"]])

    def test_a_cause_in_the_notes_own_words_is_verified_and_one_that_goes_beyond_it_is_marked(self):
        # mostly the note's words: the note's own statement (2026-11-09; marking all of them buried the real problems)
        v = self.cause("主要系甲公司因装修免租期延迟收取租金所致")
        self.assertEqual(v["verdict"], "verified", v["findings"])
        self.assertEqual(v["dimensions"]["causal"], "from_note")
        # about the same thing, but saying more than the note does: on the record for a person, not coloured (no overlap
        # threshold separated right from wrong ones in the review)
        v = self.cause("主要系甲公司经营困难、资金紧张而延迟支付租金所致")
        self.assertEqual(v["verdict"], "verified", v["findings"])
        self.assertEqual(v["dimensions"]["causal"], "related_unchecked")
        self.assertIn("CAUSE_NOTE_RELATED_UNCHECKED", {f["code"] for f in v["findings"]})
        self.assertNotIn("CAUSE_SUPPORTED", {f["code"] for f in v["findings"]})

    def test_the_note_says_expected_and_the_claim_says_done(self):
        v = self.cause("因装修免租期，应收甲公司的租金已全部收回")
        self.assertIn("CAUSE_CONTRADICTS_NOTE", codes(v))

    def test_negation_the_note_does_not_have(self):
        v = self.cause("并非因装修免租期，甲公司的租金未延迟收取")
        self.assertIn("CAUSE_CONTRADICTS_NOTE", codes(v))

    def test_all_against_part(self):
        v = self.cause("因装修免租期，应收甲公司的全部租金延迟收取", notes=["应收甲公司的部分租金因装修免租期延迟收取"])
        self.assertIn("CAUSE_CONTRADICTS_NOTE", codes(v))

    def test_a_different_subject(self):
        v = self.cause("因装修免租期，应收乙公司的租金延迟收取")
        self.assertIn("CAUSE_CONTRADICTS_NOTE", codes(v))

    def test_an_opposite_direction(self):
        v = self.cause("因装修免租期，甲公司的租金提前收取", notes=["应收甲公司的租金因装修免租期延迟收取"])
        self.assertIn("CAUSE_CONTRADICTS_NOTE", codes(v))

    def test_a_cause_with_no_note_still_fails_and_a_marked_inference_still_passes_marked(self):
        c = build(notes=None)
        self.assertIn("CAUSE_UNSUPPORTED", codes(verdict("2025年12月31日余额130.0万元，主要系市场需求所致", c, [ref(c, P2)], [P2])))


class DimensionsAreNotOkByDefault(unittest.TestCase):
    def test_a_dimension_nothing_checked_is_not_applicable_not_ok(self):
        c = build()
        v = verdict("2025年12月31日应收账款余额130.0万元", c, [ref(c, P2)], [P2])
        self.assertEqual(v["dimensions"]["amounts"], "ok")
        self.assertEqual(v["dimensions"]["binding"], "ok")
        self.assertEqual(v["dimensions"]["causal"], "n/a")
        self.assertEqual(v["dimensions"]["arithmetic"], "n/a")
        pure = verdict("应收账款主要为租户款项", c, [], [P2], "descriptive")
        self.assertEqual((pure["dimensions"]["amounts"], pure["dimensions"]["coverage"]), ("n/a", "n/a"))


class Interop(unittest.TestCase):
    def test_failed_claims_gate_delivery_and_marked_inference_does_not(self):
        c = build(notes=None)
        good = {"account": c.account, "kind": "amount", "text": "2025年12月31日应收账款余额130.0万元", "periods": [P2], "cites": [ref(c, P2)]}
        bad = {"account": c.account, "kind": "amount", "text": "2025年12月31日应收账款余额100.0万元", "periods": [P2], "cites": [ref(c, P2)]}
        marked = dict(good, text=self_text(), inference=True)

        def run(claims):
            outcome = cl.verify_candidate(claims, {c.account: c}, default_account=c.account)
            legacy = {c.account: cl.to_legacy_result(c.account, claims, outcome),
                      "__run_health__": {"zero_successful_calls": False, "accounts_on_fallback_bullet": [],
                                         "accounts_on_passthrough": [], "accounts_on_error_text": [], "accounts_without_prompt": []}}
            return outcome, decide_delivery(ai_results=legacy, bs_is_results={"statement_source": "financials"})

        outcome, delivery = run([good, bad])
        self.assertFalse(outcome["ok"])
        self.assertEqual(delivery.status, STATUS_BLOCKED)
        outcome, delivery = run([good, marked])
        self.assertTrue(outcome["ok"])
        self.assertEqual(delivery.status, STATUS_READY)
        self.assertEqual(outcome["inference"], 1)

    def test_evidence_view_carries_refs_permissions_and_notes(self):
        c = build()
        cl.standard_derived(c)
        view = cl.evidence_view(c)
        self.assertTrue(view["totals"] and view["derived"] and view["notes"])
        self.assertEqual(view["source_version"], c.source_version)
        self.assertIn(P2, view["permissions"])


class ActionableRefusals(unittest.TestCase):
    """A refusal that tells the writer what to do. On two portfolio books (2026-11-17) one account's sentences were refused in all
    four runs and a half-year figure doubled by hand in both arms, through every repair round: the message said the figure or the
    rest was wrong and not which figure, which lines."""

    def message(self, v, code):
        return next(f["message"] for f in v["findings"] if f["code"] == code)

    def test_a_figure_made_by_hand_is_refused_with_the_nearest_figure_the_evidence_has(self):
        c = build()
        v = verdict("2025年12月31日余额130.1万元", c, [ref(c, P2)], [P2])
        message = self.message(v, "AMOUNT_UNMATCHED")
        self.assertRegex(message, r"the nearest figure in EVIDENCE is [FD]\d+ \(1,300,000\.00 yuan, total, 2025-12-31\)")
        self.assertIn("1,300,000.00 yuan", message)

    def test_a_figure_far_from_everything_gets_no_such_hint(self):
        c = build()
        v = verdict("2025年12月31日余额150.0万元", c, [ref(c, P2)], [P2])
        self.assertNotIn("nearest figure", self.message(v, "AMOUNT_UNMATCHED"))

    def test_the_rest_that_falls_short_names_the_lines_shown_and_not_named(self):
        rows = [("会计服务费", "detail", {P2: 75000}), ("审计费", "detail", {P2: 50000}), ("法律咨询费", "detail", {P2: 49000}),
                ("招待费", "detail", {P2: 14000}), ("通讯费", "detail", {P2: 1300}), ("办公费", "detail", {P2: 700}),
                ("Total", "total", {P2: 190000})]
        c = build(rows=rows, notes=[], statement="IS", periods=(P2,), account="管理费用")
        rest = cl.derive_sum(c, [ref(c, P2, "通讯费"), ref(c, P2, "办公费")])["ref"]
        named = [ref(c, P2, line) for line in ("会计服务费", "审计费", "法律咨询费")]
        v = verdict("其中会计服务费7.5万元、审计费5.0万元、法律咨询费4.9万元，其余2项合计0.2万元", c, named + [rest], [P2])
        message = self.message(v, "REST_INCOMPLETE")
        self.assertIn("Lines shown and not named: " + ref(c, P2, "招待费") + " 招待费 14,000.00", message)
        self.assertNotIn("会计服务费 ", message.split("Lines shown and not named:")[1], "a line the sentence named is not listed")

    def test_a_parent_figure_given_a_child_ref_is_told_which_ref_is_the_parents(self):
        c = build()                     # 乙公司 and 丙公司 both 30.0万元 in 2025
        v = verdict("2025年12月31日，其中乙公司30.0万元", c, [ref(c, P2, "丙公司")], [P2], "composition")
        message = self.message(v, "WRONG_LINE")
        self.assertIn(f"'乙公司' is {ref(c, P2, '乙公司')} (300,000.00 yuan): cite that", message)


class SeveralClausesWithFenbie(unittest.TestCase):
    """分别 binds the amounts of its own clause to the periods of its own clause (or of the nearest earlier clause that has a list).
    Two portfolio books (2026-11-17) had correct sentences refused: a second 分别 clause after ； switched the rule off and the first
    clause was read under its last period; three clauses of one period and three lines each switched it on wrongly."""
    Q0, Q1, Q2 = "2024-12-31", "2025-12-31", "2026-06-30"

    def check(self, rows, account, text, lines):
        c = build(rows=rows, notes=[], statement="IS", periods=(self.Q0, self.Q1, self.Q2), account=account)
        refs = [ref(c, p, line) for line in lines for p in (self.Q0, self.Q1, self.Q2)]
        return verdict(text, c, refs, [self.Q0, self.Q1, self.Q2])

    SALES = [("代理及佣金", "detail", {"2024-12-31": 217000, "2025-12-31": 128000, "2026-06-30": 94000}),
             ("广告及推广费用", "detail", {"2024-12-31": 8000, "2025-12-31": 19000, "2026-06-30": 37000}),
             ("Total", "total", {"2024-12-31": 225000, "2025-12-31": 147000, "2026-06-30": 131000})]
    INCOME = [("租赁费", "detail", {"2024-12-31": 3631000, "2025-12-31": 2301000, "2026-06-30": 1483000}),
              ("物业费", "detail", {"2024-12-31": 1600200, "2025-12-31": 1014000, "2026-06-30": 653000}),
              ("能耗收入", "detail", {"2024-12-31": 674000, "2025-12-31": 192000, "2026-06-30": 286000}),
              ("Total", "total", {"2024-12-31": 5905200, "2025-12-31": 3507000, "2026-06-30": 2422000})]
    TWO = "销售费用主要为代理及佣金，2024年度、2025年度、2026年1-6月分别为{a}；广告及推广费用分别为{b}。"
    MATRIX = ("工作簿中营业收入明细（未含审计调整）显示：2024年度租赁费363.1万元、物业费160.0万元、能耗收入67.4万元；"
              "2025年度分别为{y25}、101.4万元、19.2万元；2026年1-6月分别为{y26}、65.3万元、28.6万元。")

    def test_two_clauses_each_with_its_own_series_pass_when_right(self):
        text = self.TWO.format(a="21.7万元、12.8万元、9.4万元", b="0.8万元、1.9万元、3.7万元")
        v = self.check(self.SALES, "销售费用", text, ["代理及佣金", "广告及推广费用"])
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_the_first_clause_swapped_is_still_caught(self):
        text = self.TWO.format(a="9.4万元、12.8万元、21.7万元", b="0.8万元、1.9万元、3.7万元")
        self.assertIn("WRONG_PERIOD", codes(self.check(self.SALES, "销售费用", text, ["代理及佣金", "广告及推广费用"])))

    def test_the_second_clause_inherits_the_first_clauses_periods_and_is_held_to_them(self):
        text = self.TWO.format(a="21.7万元、12.8万元、9.4万元", b="3.7万元、1.9万元、0.8万元")
        self.assertIn("WRONG_PERIOD", codes(self.check(self.SALES, "销售费用", text, ["代理及佣金", "广告及推广费用"])))

    def test_a_table_in_one_sentence_one_period_per_clause_passes_when_right(self):
        v = self.check(self.INCOME, "营业收入", self.MATRIX.format(y25="230.1万元", y26="148.3万元"), ["租赁费", "物业费", "能耗收入"])
        self.assertEqual(v["verdict"], "verified", v["findings"])

    def test_a_figure_under_the_wrong_clauses_period_is_still_caught(self):
        for y25, y26 in (("230.1万元", "363.1万元"), ("148.3万元", "148.3万元")):
            v = self.check(self.INCOME, "营业收入", self.MATRIX.format(y25=y25, y26=y26), ["租赁费", "物业费", "能耗收入"])
            self.assertIn("WRONG_PERIOD", codes(v), (y25, y26))


class ReviewOfTheLastTwoBlockedAccounts20261209(unittest.TestCase):
    """A line named like a verb is not a line the sentence quotes, and a verified inference is told apart from a sentence a person has to fix."""

    def setUp(self):
        rows = [("计提", "detail", {P1: 300000, P2: 500000}), ("其他明细", "detail", {P1: 200000, P2: 200000}),
                ("Total", "total", {P1: 500000, P2: 700000})]
        self.c = build(rows, account="其他应付款", sheet="OP", notes=None)

    def check(self, text):
        return verdict(text, self.c, [ref(self.c, P2)], [P2])

    def test_a_label_written_as_the_verb_is_not_a_line_the_sentence_names(self):
        for text in ("2025年12月31日已计提费用70.0万元", "2025年12月31日余额70.0万元，并按月计提", "2025年12月31日余额70.0万元，计提比例较高",
                     "2025年12月31日余额70.0万元，主要系本期新增计提质保尾款所致",      # the sentence of the review: 新增计提 is the verb
                     "2025年12月31日余额70.0万元，尚未计提的部分较少"):
            v = self.check(text)
            self.assertNotIn("LINE_NOT_CITED", codes(v), (text, v["findings"]))

    def test_the_same_word_written_as_the_line_is_still_held_to_its_figure(self):
        for text in ("2025年12月31日余额70.0万元，其中计提50.0万元", "2025年12月31日余额70.0万元，其中计提50.0万元，已按月计提"):
            self.assertIn("LINE_NOT_CITED", codes(self.check(text)), text)
        # the figure written after the verb is still a figure: 50.0 is the line's, not the cited total's
        self.assertIn("AMOUNT_ELSEWHERE", codes(self.check("2025年12月31日已计提50.0万元")))

    def test_the_label_as_a_noun_of_the_make_up_is_still_the_line_whatever_comes_before_or_after_it(self):
        # a review of the company's run, 2026-12-09: the first version let both through (的 after it, 本期 before it) and the line went unquoted
        for text in ("2025年12月31日余额70.0万元，其余主要为计提的款项", "2025年12月31日余额70.0万元，主要由其他明细20.0万元及本期计提构成"):
            self.assertIn("LINE_NOT_CITED", codes(self.check(text)), text)

    def test_only_the_verb_words_are_let_through_and_a_counterparty_is_not(self):
        v = verdict("2024年末甲公司与乙公司合计100.0万元", build(), [ref(build(), P1)], [P1], "composition")
        self.assertIn("LINE_NOT_CITED", codes(v))

    def test_a_verified_inference_is_marked_with_its_own_tone_and_a_refused_sentence_is_not(self):
        c = build(notes=None)
        good = {"account": c.account, "kind": "amount", "text": "2025年12月31日余额130.0万元", "periods": [P2], "cites": [ref(c, P2)]}
        inferred = dict(good, kind="cause", text="2025年12月31日余额130.0万元，主要系租金回款延迟所致", inference=True)
        refused = dict(good, text="2025年12月31日余额130.0万元，主要系租金回款延迟所致", kind="cause")
        claims = [good, inferred, refused]
        outcome = cl.verify_candidate(claims, {c.account: c}, default_account=c.account)
        self.assertEqual([v["verdict"] for v in outcome["verdicts"]], ["verified", "verified_inference", "failed"])
        reviews = cl.to_legacy_result(c.account, claims, outcome)["agent_4_validation"]["clause_reviews"]
        self.assertEqual([r["category"] for r in reviews], ["data-backed", "reasoning", "reasoning"], "delivery and the page still read reasoning")
        self.assertEqual([r.get("tone") for r in reviews], [None, "inference", None])

    def test_the_deck_colours_the_three_apart(self):
        from fdd_utils.pptx import helpers as H
        self.assertEqual(H._category_to_rgb("hallucination"), (200, 16, 46))
        self.assertEqual(H._category_to_rgb("reasoning"), (213, 94, 0))
        self.assertEqual(H._category_to_rgb("inference"), (0, 114, 178))
        text = "余额130.0万元，主要系租金回款延迟所致。余额130.0万元，增加主要系租户扩租所致。"
        reviews = [{"clause": "余额130.0万元，主要系租金回款延迟所致。", "supported": False, "category": "reasoning", "tone": "inference"},
                   {"clause": "余额130.0万元，增加主要系租户扩租所致。", "supported": False, "category": "reasoning"}]
        self.assertEqual([cat for _t, cat in H._build_clause_segments(text, reviews)], ["inference", "reasoning"])


class FlowsHaveNoBalanceDate20261209(unittest.TestCase):
    """目标公司2026年3月31日营业收入为918.6万元: the figure is the quarter's and every other rule passed it."""
    Q = "2026-03-31"

    def setUp(self):
        self.income = build([("租赁收入", "detail", {self.Q: 9186000}), ("Total", "total", {self.Q: 9186000})], account="营业收入", sheet="OI",
                            statement="IS", periods=(self.Q,), notes=None)

    def check(self, text, c=None):
        c = c or self.income
        return verdict(text, c, [ref(c, self.Q)], [self.Q])

    def test_a_balance_date_written_against_a_flow_is_refused_and_the_period_it_covers_is_not(self):
        self.assertIn("FLOW_AS_BALANCE_DATE", codes(self.check("目标公司2026年3月31日营业收入为918.6万元")))
        self.assertIn("FLOW_AS_BALANCE_DATE", codes(self.check("截至2026年3月31日的营业收入为918.6万元")))
        for text in ("2026年1-3月营业收入为918.6万元", "截至2026年3月31日止三个月营业收入为918.6万元", "2026年3月31日止期间营业收入为918.6万元"):
            self.assertNotIn("FLOW_AS_BALANCE_DATE", codes(self.check(text)), text)

    def test_the_account_name_counts_as_the_flow_word_and_a_balance_is_never_asked_this(self):
        fe = build([("利息支出", "detail", {self.Q: 3661000}), ("Total", "total", {self.Q: 3661000})], account="财务费用", sheet="FE",
                   statement="IS", periods=(self.Q,), notes=None)
        self.assertIn("FLOW_AS_BALANCE_DATE", codes(self.check("2026年3月31日财务费用为366.1万元", fe)))
        ar = build([("甲公司", "detail", {self.Q: 9186000}), ("Total", "total", {self.Q: 9186000})], account="应收账款", sheet="AR", periods=(self.Q,), notes=None)
        self.assertNotIn("FLOW_AS_BALANCE_DATE", codes(self.check("2026年3月31日应收账款余额918.6万元，其中收入占比较高", ar)))

    def test_the_date_after_the_account_is_caught_and_the_end_of_a_range_is_not(self):
        # a review of the company's run, 2026-12-09: 营业收入于2026年3月31日为 passed, the range ends were refused although each is a period written out.
        # 截至2026年3月31日，营业收入为… (a comma) is how a year-to-date figure is written: it is left alone, it was caught for a day and flagged right sentences
        self.assertIn("FLOW_AS_BALANCE_DATE", codes(self.check("目标公司营业收入于2026年3月31日为918.6万元")))
        self.assertNotIn("FLOW_AS_BALANCE_DATE", codes(self.check("截至2026年3月31日，目标公司营业收入为918.6万元")))
        for text in ("2026-01-01至2026-03-31营业收入为918.6万元", "2026年1月1日至2026年3月31日的营业收入为918.6万元",
                     "管理层已计提至2026年3月31日的费用，本期营业收入为918.6万元", "2026年1月1日至3月31日营业收入为918.6万元"):
            self.assertNotIn("FLOW_AS_BALANCE_DATE", codes(self.check(text)), text)

    def test_a_range_is_a_period_whichever_way_it_is_written(self):
        # a review of 2026-12-09 (A.2): the start of a range (营业收入在2026年1月1日至…期间) and both ends joined by a dash or a wave were refused
        for text in ("2026年1月1日-2026年3月31日营业收入为918.6万元", "2026年1月1日—2026年3月31日营业收入为918.6万元",
                     "2026-01-01—2026-03-31营业收入为918.6万元", "2026年1月1日～2026年3月31日的营业收入为918.6万元",
                     "营业收入在2026年1月1日至2026年3月31日期间为918.6万元", "营业收入于2026年1月1日至2026年3月31日期间为918.6万元",
                     "营业收入在2026年1月1日起至2026年3月31日止三个月为918.6万元", "营业收入在2026年1月1日到2026年3月31日期间为918.6万元"):
            self.assertNotIn("FLOW_AS_BALANCE_DATE", codes(self.check(text)), text)
        for text in ("2026年3月31日营业收入为918.6万元", "营业收入于2026年3月31日为918.6万元", "营业收入在2026-03-31为918.6万元"):
            self.assertIn("FLOW_AS_BALANCE_DATE", codes(self.check(text)), text)

    def test_a_range_with_spaces_a_slash_or_a_start_word_is_a_period_and_a_date_that_only_looks_like_one_is_not(self):
        # a review of 2026-12-10, on the real file: spaces around the joiner, a slash, 开始至 were still refused; and the dash and 到 / 至 tests let through
        # points ("到账", "至918.6万元", a dash that follows no date) that the first fix had caught
        for text in ("2026年1月1日 - 2026年3月31日营业收入为918.6万元", "2026年1月1日 至 2026年3月31日营业收入为918.6万元",
                     "2026年1月1日 到 2026年3月31日营业收入为918.6万元", "2026-01-01/2026-03-31营业收入为918.6万元",
                     "营业收入于2026年1月1日开始至2026年3月31日期间为918.6万元", "营业收入于2026年1月1日起至2026年3月31日止为918.6万元"):
            self.assertNotIn("FLOW_AS_BALANCE_DATE", codes(self.check(text)), text)
        for text in ("目标公司营业收入于2026年3月31日到账918.6万元", "目标公司营业收入在2026年3月31日到位918.6万元", "目标公司营业收入于2026年3月31日至918.6万元",
                     "目标公司营业收入于2026年3月31日—即报告期末—为918.6万元", "营业收入—2026年3月31日营业收入为918.6万元", "注-2026年3月31日营业收入为918.6万元"):
            self.assertIn("FLOW_AS_BALANCE_DATE", codes(self.check(text)), text)

    def test_it_is_a_reading_of_the_prose_so_it_stays_orange_until_a_person_or_the_agent_says_it_is_wrong(self):
        self.assertIn("FLOW_AS_BALANCE_DATE", cl.JUDGEABLE)


class LineMovers20261209(unittest.TestCase):
    """The lines that moved an account most are named in its evidence with the refs of both periods, so that a writer need not subtract."""

    def fe(self, **kw):
        rows = [("利息支出", "detail", {P1: 13286000, P2: 13743000}), ("汇兑损益", "detail", {P1: -4204000, P2: 6138000}),
                ("其他", "detail", {P1: 100000, P2: 120000}), ("Total", "total", {P1: 9182000, P2: 20001000})]
        return build(rows, account="财务费用", sheet="FE", statement="IS", notes=None, **kw)

    def test_the_line_that_moved_most_is_named_with_the_refs_of_both_periods_and_its_change(self):
        c = self.fe()
        movers = cl.evidence_view(c)["line_movers"]
        self.assertEqual((movers["from"], movers["to"]), (P1, P2))
        self.assertEqual([m["line"] for m in movers["lines"]], ["汇兑损益"], "the interest moved 45.7万元, under 3% of the account")
        m = movers["lines"][0]
        self.assertEqual((m["from_ref"], m["to_ref"], m["change_wan"]), (ref(c, P1, "汇兑损益"), ref(c, P2, "汇兑损益"), 1034.2))

    def test_a_sentence_that_cites_the_two_refs_and_states_the_change_is_verified_and_a_wrong_change_is_not(self):
        c = self.fe()
        m = cl.evidence_view(c)["line_movers"]["lines"][0]
        cites = [m["from_ref"], m["to_ref"]]
        self.assertEqual(verdict("2025年度汇兑损益较上年增加1,034.2万元", c, cites, [P1, P2], "movement")["verdict"], "verified")
        self.assertNotEqual(verdict("2025年度汇兑损益较上年增加978.8万元", c, cites, [P1, P2], "movement")["verdict"], "verified")

    def test_a_quarter_last_does_not_hide_the_movement_of_the_year_before_it(self):
        """A review of the company's run, 2026-12-09: with 2026-03-31 as the last period the pair (year, quarter) is no movement and every
        income-statement account got nothing; the latest pair that can be compared is the one it names."""
        y1, y2, q = "2024-12-31", "2025-12-31", "2026-03-31"
        rows = [("利息支出", "detail", {y1: 13286000, y2: 13743000, q: 3400000}), ("汇兑损益", "detail", {y1: -4204000, y2: 6138000, q: 500000}),
                ("Total", "total", {y1: 9082000, y2: 19881000, q: 3900000})]
        c = build(rows, account="财务费用", sheet="FE", statement="IS", notes=None, periods=(y1, y2, q))
        movers = cl.evidence_view(c)["line_movers"]
        self.assertEqual((movers["from"], movers["to"]), (y1, y2))
        self.assertEqual([(m["line"], m["change_wan"]) for m in movers["lines"]], [("汇兑损益", 1034.2)])

    def test_a_line_of_a_roll_forward_block_is_not_a_mover(self):
        rows = [("原值-装修支出", "detail", {P1: 244000, P2: 734000}), ("摊销额-装修支出", "detail", {P1: 0, P2: -673000}),
                ("租赁中介费", "detail", {P1: 195000, P2: 0}), ("Total", "total", {P1: 439000, P2: 61000})]
        c = build(rows, account="长期待摊费用", sheet="LD", statement="BS", notes=None)
        self.assertEqual([m["line"] for m in cl.evidence_view(c)["line_movers"]["lines"]], ["租赁中介费"])

    def test_no_movers_where_the_detail_cannot_explain_the_total_or_the_periods_differ_in_length(self):
        rows = [("利息支出", "detail", {P1: 13286000, P2: 13743000}), ("汇兑损益", "detail", {P1: -4204000, P2: 6138000}), ("Total", "total", {P1: 9082000, P2: 19881000})]
        untied = build(rows, account="财务费用", sheet="FE", statement="IS", notes=None, financials={P1: 5000000, P2: 7000000})
        self.assertNotIn("line_movers", cl.evidence_view(untied))
        small = build([("甲", "detail", {P1: 100000, P2: 110000}), ("乙", "detail", {P1: 90000, P2: 95000}), ("Total", "total", {P1: 190000, P2: 205000})],
                      account="管理费用", sheet="GA", statement="IS", notes=None)
        self.assertNotIn("line_movers", cl.evidence_view(small), "changes under 50,000 yuan are not what moved it")


def self_text():
    return "2025年12月31日应收账款余额130.0万元，主要系租金回款延迟所致"


class DeficitWording20261209(unittest.TestCase):
    """BUYSIDE_RULES 13 teaches "累计亏损X万元，较上年末扩大Y万元" for a balance below zero and the verifier refused it as SIGN_ERROR (扩大 read as a rise of
    the figure) while 减少, the word the rule forbids, passed. Found by a review of the company's run (the retained-earnings account was not drafted)."""

    def build_deficit(self, before, after):
        rows = [("未分配利润", "detail", {P1: before, P2: after}), ("Total", "total", {P1: before, P2: after})]
        c = build(rows=rows, notes=[], account="未分配利润")
        cl.standard_derived(c)
        move = [d["ref"] for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT]
        return c, [ref(c, P1), ref(c, P2)] + move

    def say(self, c, cites, word, lead="累计亏损{bal}万元，较上年末", bal="7,067.7"):
        return verdict(f"截至2025年12月31日，未分配利润为{lead.format(bal=bal)}{word}705.6万元。", c, cites, [P1, P2], kind="movement")

    def test_a_deficit_that_grows_is_kuoda_and_the_figure_falling_is_what_proves_it(self):
        c, cites = self.build_deficit(-63_621_000, -70_677_000)
        v = self.say(c, cites, "扩大")
        self.assertEqual(v["verdict"], "verified", v["findings"])
        self.assertIn("SIGN_ERROR", codes(self.say(c, cites, "收窄")), "the other word is the wrong one for this movement")

    def test_a_deficit_that_shrinks_is_shouzhai_and_kuoda_is_wrong(self):
        c, cites = self.build_deficit(-70_677_000, -63_621_000)
        self.assertEqual(self.say(c, cites, "收窄", bal="6,362.1")["verdict"], "verified")
        self.assertIn("SIGN_ERROR", codes(self.say(c, cites, "扩大", bal="6,362.1")), "before the fix this passed: 扩大 was read as the figure rising")

    def test_the_figures_decide_what_the_word_is_about_not_the_words_of_the_sentence(self):
        # 亏损 written AFTER 扩大 (a review of 2026-12-09, A.1): the first fix looked only before the word and refused this right sentence
        c, cites = self.build_deficit(-63_621_000, -70_677_000)
        self.assertEqual(verdict("截至2025年12月31日，未分配利润为-7,067.7万元，较上年末扩大705.6万元的累计亏损。", c, cites, [P1, P2],
                                 kind="movement")["verdict"], "verified")
        self.assertEqual(self.say(c, cites, "扩大", lead="-7,067.7万元，较上年末")["verdict"], "verified")
        self.assertIn("SIGN_ERROR", codes(self.say(c, cites, "收窄", lead="-7,067.7万元，较上年末")))

    def test_a_loss_in_another_clause_does_not_turn_a_word_about_a_positive_line(self):
        # the same review: "目标公司仍处于亏损状态，但营业收入规模较上年扩大…" has 亏损 in a clause about the company and 扩大 about the revenue
        c, cites = self.build_deficit(100_000, 700_000)
        up = "目标公司2025年度仍处于亏损状态，但未分配利润规模较上年末{w}60.0万元。"
        self.assertEqual(verdict(up.format(w="扩大"), c, cites, [P1, P2], kind="movement")["verdict"], "verified")
        self.assertIn("SIGN_ERROR", codes(verdict(up.format(w="收窄"), c, cites, [P1, P2], kind="movement")))
        c, cites = self.build_deficit(700_000, 100_000)
        down = "在当期亏损背景下，截至2025年12月31日未分配利润较上年末{w}60.0万元。"
        self.assertEqual(verdict(down.format(w="收窄"), c, cites, [P1, P2], kind="movement")["verdict"], "verified")
        self.assertIn("SIGN_ERROR", codes(verdict(down.format(w="扩大"), c, cites, [P1, P2], kind="movement")))

    def test_a_balance_that_turns_negative_has_a_deficit_that_grew_and_one_that_turns_positive_has_one_that_narrowed(self):
        """A review of 2026-12-10, on the real file: 0 → -704.2万 and +100万 → -500万 were read by the figure, so the right "亏损扩大" was refused and the wrong
        "亏损收窄" passed (the first version of the size reading looked only at both ends below zero)."""
        def says(word, c, cites, amount):
            return verdict(f"未分配利润转为累计亏损，亏损{word}{amount}万元。", c, cites, [P1, P2], kind="movement")
        for before in (0, 1_000_000):
            c, cites = self.build_deficit(before, -5_000_000)
            amount = f"{(5_000_000 - max(before, 0)) / 1e4:,.1f}"
            self.assertNotIn("SIGN_ERROR", codes(says("扩大", c, cites, amount)), before)
            self.assertIn("SIGN_ERROR", codes(says("收窄", c, cites, amount)), before)
        c, cites = self.build_deficit(-10_000_000, 70_000_000)
        self.assertNotIn("SIGN_ERROR", codes(says("收窄", c, cites, "1,000.0")))

    def test_a_word_about_something_else_that_follows_a_why_marker_is_not_about_the_account(self):
        # 随着二期业务规模扩大，…: both ends below zero, and 扩大 is about the business. Before the size reading it passed by accident (the figure rose); with it
        # the word was refused. 随着 / 伴随 open a cause as 由于 does.
        c, cites = self.build_deficit(-7_131_000, -5_574_000)
        said = verdict("随着二期业务规模扩大，未分配利润为-557.4万元（上年末为-713.1万元）。", c, cites, [P1, P2], kind="movement")
        self.assertNotIn("SIGN_ERROR", codes(said))


class Grade20261210(unittest.TestCase):
    """agent.harness "grade" (the owner, 2026-12-10): orange is a sentence the workbook does not support, red is one a fact of the workbook contradicts."""

    @staticmethod
    def legacy(code, *, judged=None, grade=True, grade_of=None, dim="amounts", bound=True):
        finding = {"code": code, "dimension": dim, "severity": "failed", "message": "m"}
        if grade_of is not None:
            finding["grade"] = grade_of
        claim = {"text": "营业收入为100万元。", "id": "c1"}
        if judged:
            # a verdict Python wrote is bound to its sentence and account (cl.judgement_key, as grading.apply binds it); bound=False is one a model or an
            # old session wrote
            claim["judged"] = {"verdict": judged, **({"of": cl.judgement_key(claim, "营业收入")} if bound else {})}
        outcome = {"verdicts": [{"verdict": "failed", "claim_id": "c1", "findings": [finding]}], "ok": False}
        return cl.to_legacy_result("营业收入", [claim], outcome, grade=grade)["agent_4_validation"]["clause_reviews"][0]["category"]

    def test_every_code_that_fails_a_sentence_is_graded(self):
        import re
        source = open(cl.__file__, encoding="utf-8").read()
        used = set(re.findall(r'fail\("([A-Z_]+)"', source)) | set(re.findall(r'\("failed", "([A-Z_]+)"', source))
        graded = cl.GRADE_CONTRADICTS | cl.GRADE_UNSUPPORTED
        self.assertFalse(used - graded, f"a code that fails a sentence and says nothing about whether the workbook contradicts it: {sorted(used - graded)}")
        self.assertFalse(cl.GRADE_CONTRADICTS & cl.GRADE_UNSUPPORTED)

    def test_a_figure_nothing_supports_is_red_before_and_orange_with_grade(self):
        self.assertEqual(self.legacy("AMOUNT_UNMATCHED", grade=False), "hallucination")
        self.assertEqual(self.legacy("AMOUNT_UNMATCHED", grade=True), "reasoning")
        self.assertEqual(self.legacy("CAUSE_UNSUPPORTED", dim="causal", grade=True), "reasoning")

    def test_what_a_fact_contradicts_stays_red(self):
        for code in ("SIGN_ERROR", "UNIT_ERROR", "GAIN_LOSS_REVERSED", "WRONG_ACCOUNT", "ADJUSTMENT_DENIED"):
            self.assertEqual(self.legacy(code, grade=True), "hallucination", code)

    def test_a_site_that_knows_better_than_its_code_says_so(self):
        self.assertEqual(self.legacy("AMOUNT_UNMATCHED", grade=True, grade_of="contradicts"), "hallucination")
        self.assertEqual(self.legacy("AMOUNT_UNMATCHED", grade=True, grade_of="unsupported"), "reasoning")

    def test_the_second_agent_can_confirm_a_contradiction_or_find_none(self):
        self.assertEqual(self.legacy("AMOUNT_UNMATCHED", judged=cl.JUDGED_CONTRADICTS), "hallucination")
        self.assertEqual(self.legacy("SIGN_ERROR", judged=cl.JUDGED_NOT_CONTRADICTED), "reasoning")
        self.assertEqual(self.legacy("SIGN_ERROR", judged=cl.JUDGED_NOT_CONTRADICTED, grade=False), "hallucination", "off, nothing changes")

    def test_a_verdict_python_did_not_bind_to_the_sentence_lowers_nothing(self):
        """2026-12-18 (docs/agentic-fdd/PLAN.md B): `judged` came from the claim JSON, so a model's own validate_candidate call or chat answer could carry
        not_contradicted and turn a contradicted figure orange. Only a verdict Python bound to these words, periods and citations lowers red."""
        self.assertEqual(self.legacy("SIGN_ERROR", judged=cl.JUDGED_NOT_CONTRADICTED, bound=False), "hallucination")
        self.assertEqual(self.legacy("AMOUNT_UNMATCHED", judged=cl.JUDGED_CONTRADICTS, bound=False), "hallucination", "a verdict that only raises needs no binding")
        claim = {"text": "营业收入为100万元。", "id": "c1", "cites": ["F1"]}
        moved = dict(claim, cites=["F2"])
        self.assertNotEqual(cl.judgement_key(claim), cl.judgement_key(moved), "a verdict on one citation is not a verdict on another")
        self.assertEqual(cl.judgement_key(claim), cl.judgement_key(dict(claim, text="营业收入为 100万元。")), "spaces are not words")

    def test_the_real_verifier_grades_what_it_finds(self):
        rows = [("营业收入", "detail", {P1: 1_000_000, P2: 2_000_000}), ("Total", "total", {P1: 1_000_000, P2: 2_000_000})]
        c = build(rows=rows, notes=[], account="营业收入")
        cl.standard_derived(c)
        said = verdict("2025年12月31日营业收入为999.0万元。", c, [ref(c, P2)], [P2], kind="amount")
        findings = [f for f in said["findings"] if f["severity"] == "failed"]
        self.assertTrue(findings, said)
        self.assertEqual({f["code"]: f["grade"] for f in findings}, {"AMOUNT_UNMATCHED": "unsupported"})


class PercentageShownAsWritten20261210(unittest.TestCase):
    """A client deck said 管理费用 grew 8.6% where the figure is 855.2%: the writer was shown `pct` as the ratio 8.552. The view now carries the
    percentage already written, with its sign, and no ratio."""

    def test_the_view_has_pct_text_and_no_ratio(self):
        rows = [("甲公司", "detail", {P1: 100000, P2: 955200}), ("Total", "total", {P1: 100000, P2: 955200})]
        c = build(rows)
        cl.standard_derived(c)
        movement = next(d for d in cl.evidence_view(c)["derived"] if d["kind"] == "movement")
        self.assertEqual(movement["pct_text"], "+855.2%")
        self.assertNotIn("pct", movement)

    def test_a_decrease_keeps_its_sign(self):
        rows = [("甲公司", "detail", {P1: 200000, P2: 150000}), ("Total", "total", {P1: 200000, P2: 150000})]
        c = build(rows)
        cl.standard_derived(c)
        movement = next(d for d in cl.evidence_view(c)["derived"] if d["kind"] == "movement")
        self.assertEqual(movement["pct_text"], "-25.0%")

    def test_a_rise_of_more_than_ten_times_is_not_offered_as_a_percentage(self):
        rows = [("甲公司", "detail", {P1: 100000, P2: 3426200}), ("Total", "total", {P1: 100000, P2: 3426200})]
        c = build(rows)
        cl.standard_derived(c)
        movement = next(d for d in cl.evidence_view(c)["derived"] if d["kind"] == "movement")
        self.assertNotIn("pct_text", movement)
        self.assertNotIn("pct", movement)

    def test_a_zero_base_has_no_percentage(self):
        rows = [("甲公司", "detail", {P1: 0, P2: 150000}), ("Total", "total", {P1: 0, P2: 150000})]
        c = build(rows)
        cl.standard_derived(c)
        movement = next((d for d in cl.evidence_view(c)["derived"] if d["kind"] == "movement"), None)
        if movement is not None:
            self.assertNotIn("pct_text", movement)


class PriorYearWrittenAsPriorYear20261210(unittest.TestCase):
    """"较上年增加264.3万元（上年为负30.9万元）" was refused WRONG_PERIOD, the figure read as the sentence's own year, and it held a client deck back. 上年 is the
    year before the one the sentence is about."""

    def setUp(self):
        rows = [("坏账损失", "detail", {P1: -309000, P2: 1000000}), ("办公费", "detail", {P1: 0, P2: 1334000}), ("Total", "total", {P1: -309000, P2: 2334000})]
        self.c = build(rows, statement="IS", periods=(P1, P2), account="管理费用", sheet="GA", notes=None)
        cl.standard_derived(self.c)
        self.cites = [ref(self.c, P1), ref(self.c, P2)] + [d["ref"] for d in self.c.derived if d.get("kind") == cl.KIND_MOVEMENT and not d.get("line")]

    def check(self, text):
        return verdict(text, self.c, self.cites, [P1, P2], "movement")

    def test_the_year_before_is_the_period_before(self):
        for text in ("2025年度管理费用为233.4万元，较上年增加264.3万元（上年为负30.9万元）。",
                     "2025年度管理费用为233.4万元，较上年增加264.3万元，上年为负30.9万元。",
                     "2025年度管理费用为233.4万元，较上年同期增加264.3万元（上年同期为负30.9万元）。"):
            self.assertEqual(self.check(text)["verdict"], "verified", (text, self.check(text)["findings"]))

    def test_a_figure_that_is_neither_year_is_still_refused(self):
        v = self.check("2025年度管理费用为233.4万元，较上年增加264.3万元（上年为负50.0万元）。")
        self.assertNotEqual(v["verdict"], "verified", v["findings"])


class SameSentenceTwice20261210(unittest.TestCase):
    """An account's paragraph held one sentence twice, word for word. The deck gets it once, with the verdict the first one has."""

    def test_the_deck_text_has_a_repeated_sentence_once_and_the_reviews_stay_in_step(self):
        rows = [("甲公司", "detail", {P1: 600000, P2: 700000}), ("Total", "total", {P1: 600000, P2: 700000})]
        c = build(rows)
        sentence = {"account": c.account, "kind": "amount", "text": "2025年12月31日应收账款余额为70.0万元。", "periods": [P2], "cites": [ref(c, P2)]}
        other = {"account": c.account, "kind": "amount", "text": "2024年12月31日应收账款余额为60.0万元。", "periods": [P1], "cites": [ref(c, P1)]}
        claims = [dict(sentence), other, dict(sentence)]
        for claim in claims:
            claim["source_version"] = c.source_version
        outcome = cl.verify_candidate(claims, {c.account: c}, default_account=c.account)
        result = cl.to_legacy_result(c.account, claims, outcome)
        final = result["final"]
        self.assertEqual(final.count("2025年12月31日应收账款余额为70.0万元"), 1, final)
        self.assertIn("2024年12月31日应收账款余额为60.0万元", final)
        self.assertEqual([r["clause"] for r in result["agent_4_validation"]["clause_reviews"]], [sentence["text"], other["text"]])


class KeptByThePerson20261210(unittest.TestCase):
    """"Keep anyway": a person keeps a sentence the verifier refused. It stays marked (orange) and the delivery says who kept it, but it is no longer
    a figure the databook contradicts holding the deck as DRAFT-BLOCKED."""

    def setUp(self):
        c = build(notes=None)
        good = {"account": c.account, "kind": "amount", "text": "2025年12月31日余额130.0万元", "periods": [P2], "cites": [ref(c, P2)]}
        wrong = dict(good, text="2025年12月31日余额150.0万元")
        self.c, self.claims = c, [good, wrong]
        self.outcome = cl.verify_candidate(self.claims, {c.account: c}, default_account=c.account)

    def test_a_refused_sentence_is_red_until_a_person_keeps_it(self):
        from fdd_utils.delivery import count_defective_clauses
        self.assertEqual(self.outcome["verdicts"][1]["verdict"], "failed")
        red = cl.to_legacy_result(self.c.account, self.claims, self.outcome)["agent_4_validation"]["clause_reviews"]
        self.assertEqual([r["category"] for r in red], ["data-backed", "hallucination"])
        self.assertEqual(len(count_defective_clauses(red)), 1)
        kept = cl.to_legacy_result(self.c.account, self.claims, self.outcome, kept=[1])["agent_4_validation"]["clause_reviews"]
        self.assertEqual([r["category"] for r in kept], ["data-backed", "reasoning"])
        self.assertEqual(count_defective_clauses(kept), [])
        self.assertIn("kept by the person", kept[1]["reason"])


class ReviewOf59763de20261211(unittest.TestCase):
    """What a review of 53c5287 and 59763de found in the verifier, each reproduced before it was changed (2026-12-11): a policy word read as a forecast, an
    'all of it is one line' that is two, a figure in dollars that the book holds in yuan and a reader that cleared it, full-width and 千万 figures read wrong,
    English signs, a date an event happened on read as the period of a sentence, the adjustment guard's false positives, and a currency clash across periods."""

    def test_a_policy_word_is_not_a_forecast_and_a_forecast_still_needs_its_note(self):
        c = build(notes=["房屋建筑物按直线法20年折旧，预计净残值率10%；土地使用权按直线法20年摊销，预计净残值率5.75%。", "本公司按预期信用损失模型计提坏账准备"])
        n1 = next(n["ref"] for n in c.notes if n["text"].startswith("房屋"))
        n2 = next(n["ref"] for n in c.notes if n["text"].startswith("本公司"))
        for text, note in (("房屋建筑物按直线法20年折旧，预计净残值率10%。", n1), ("本公司按预期信用损失模型计提坏账准备。", n2)):
            v = verdict(text, c, [note], [P2], "descriptive")
            self.assertNotIn("CAUSE_UNSUPPORTED", codes(v), (text, v["findings"]))
        forecast = verdict("2025年12月31日应收账款余额为130.0万元，预计下季度收回。", c, [ref(c, P2)], [P2])
        self.assertIn("CAUSE_UNSUPPORTED", codes(forecast), "预计下季度收回 is a forecast and nothing cited says so")

    def test_all_of_the_balance_is_one_line_when_it_is_two(self):
        """A client deck: 货币资金790.1万元，均为银行存款, the balance being bank deposits 457.0万 and other monetary funds 333.1万."""
        rows = [("银行存款", "detail", {P1: 4_000_000, P2: 4_570_000}), ("其他货币资金", "detail", {P1: 3_000_000, P2: 3_331_000}),
                ("Total", "total", {P1: 7_000_000, P2: 7_901_000})]
        c = build(rows, notes=[], account="货币资金", sheet="Cash")
        cites = [ref(c, P2), ref(c, P2, "银行存款"), ref(c, P2, "其他货币资金")]
        wrong = verdict("2025年12月31日货币资金余额为790.1万元，均为银行存款。", c, cites, [P2])
        self.assertEqual(wrong["verdict"], "failed", wrong["findings"])
        self.assertEqual(codes(wrong), {"ALL_IS_ONE_LINE"})
        self.assertIn("ALL_IS_ONE_LINE", cl.GRADE_CONTRADICTS, "a fact of the book contradicts it: red")
        for right in ("2025年12月31日货币资金余额为790.1万元，均为银行存款及其他货币资金。", "2025年12月31日货币资金余额为790.1万元，主要为银行存款。"):
            self.assertEqual(verdict(right, c, cites, [P2])["verdict"], "verified", right)

    def test_a_figure_in_dollars_that_the_book_holds_in_yuan_is_a_currency_clash_and_no_reader_clears_it(self):
        rows = [("中行某支行", "detail", {P1: 199_862_079.55, P2: 198_870_238.82}), ("Total", "total", {P1: 199_862_079.55, P2: 198_870_238.82})]
        c = build(rows, notes=["据管理层说明，累计借款205.88million，未还本金约198.87 million，但借款合同尚未提供。"])
        n1 = c.notes[0]["ref"]
        text = "2025年12月31日，累计借款205.88百万美元，未还本金约198.87百万美元。"
        v = verdict(text, c, [n1, ref(c, P2)], [P2])
        self.assertEqual(codes(v), {"CURRENCY_MISMATCH", "AMOUNT_UNMATCHED"},
                         "198.87 is the table's figure in yuan: a clash; 205.88 is the note's, which says no currency, so it only is not a figure of the book")
        grades = {f["code"]: f["grade"] for f in v["findings"] if f["severity"] == "failed"}
        self.assertEqual(grades, {"CURRENCY_MISMATCH": "contradicts", "AMOUNT_UNMATCHED": "unsupported"})
        ok = verdict("2025年12月31日，累计借款205.88百万元，未还本金约198.87百万元。", c, [n1, ref(c, P2)], [P2])
        self.assertEqual(ok["verdict"], "verified", ok["findings"])
        Grade20261210.legacy  # the same helper the grade tests use
        self.assertEqual(Grade20261210.legacy("CURRENCY_MISMATCH", judged=cl.JUDGED_NOT_CONTRADICTED), "hallucination",
                         "a second agent that read the sentence as not contradicted cannot turn dollars into yuan")
        self.assertEqual(Grade20261210.legacy("SIGN_ERROR", judged=cl.JUDGED_NOT_CONTRADICTED), "reasoning", "the rest of what it may clear is unchanged")

    def test_a_dollar_figure_the_book_does_not_hold_in_yuan_is_not_a_clash(self):
        rows = [("甲", "detail", {P1: 1_000_000, P2: 1_300_000}), ("Total", "total", {P1: 1_000_000, P2: 1_300_000})]
        c = build(rows, notes=[])
        v = verdict("2025年12月31日，另有美元借款150.0万美元。", c, [ref(c, P2)], [P2])
        self.assertNotIn("CURRENCY_MISMATCH", codes(v))

    def test_full_width_and_qianwan_figures_are_read_as_written(self):
        """'余额为１９８．８７百万美元' was read as 87百万 (the full-width point split it) and 1.5千万 was no amount."""
        self.assertEqual([s["value"] for s in cl.text_amounts("余额为１９８．８７百万美元。")], [198_870_000.0])
        self.assertEqual([s["value"] for s in cl.text_amounts("余额为１９８．８７亿元。")], [19_887_000_000.0])
        self.assertEqual([s["value"] for s in cl.text_amounts("余额为1.5千万元，另有3千万元。")], [15_000_000.0, 30_000_000.0])
        self.assertEqual(cl.text_amounts("数千万元"), [], "a vague count is no amount")

    def test_an_english_sign_is_read_from_its_words(self):
        for text, sign in (("Operating profit was - CNY1.30 million.", "-"), ("Retained earnings stood at minus CNY7.07 million.", "-"),
                           ("Operating profit was a negative profit of CNY5.59 million.", "-"), ("It had a negative impact of CNY5.59 million.", ""), ("The balance was -CNY1.30 million.", "-"),
                           ("Interest payable - CNY37.2 million.", ""), ("应付利息-人民币37.2万元", ""), ("应付利息 - 人民币37.2万元", "")):
            self.assertEqual([s.get("sign") or "" for s in cl.text_amounts(text)], [sign], text)

    def test_a_date_an_event_happened_on_is_not_the_period_of_the_same_period_clause(self):
        for text in ("2026年1月营业成本为130.1万元（房屋建筑物于2024年3月完工转固），同期物业管理费为9.6万元。",
                     "2026年1月营业成本为130.1万元，房屋建筑物于2024年3月完工转固，同期物业管理费为9.6万元。",
                     "2026年1月营业成本为130.1万元，均自2024年3月起计提，同期物业管理费为9.6万元。"):
            amounts = cl.text_amounts(text)
            mention = cl.attached_period(text, amounts[-1]["start"], amounts[-1]["end"], cl.period_mentions(text))
            self.assertEqual((mention["year"], mention["month"]), (2026, 1), text)

    def test_the_adjustment_guard_looks_at_the_period_and_at_the_other_lines_of_the_book(self):
        rows = [("押金及保证金调整后余额", "detail", {P1: 0, P2: 800_000}), ("审计调整", "detail", {P1: 800_000, P2: 0}), ("其他", "detail", {P1: 4_000_000, P2: 4_780_000}),
                ("Total", "total", {P1: 4_800_000, P2: 5_580_000})]
        c = build(rows, notes=[], account="其他应付款", sheet="OP")
        right = verdict("2025年12月31日，押金及保证金调整后余额为80.0万元。", c, [ref(c, P2, "押金及保证金调整后余额")], [P2])
        self.assertEqual(right["verdict"], "verified", right["findings"])

    def test_the_adjustment_guard_reads_english_too(self):
        rows = [("Bank loan", "detail", {P1: 199_862_079.55, P2: 198_870_238.82}), ("Management adjustment", "detail", {P1: -6_803_815.47, P2: -8_760_803.64}),
                ("Total", "total", {P1: 193_058_264.08, P2: 190_109_435.18})]
        c = build(rows, notes=[], account="Long-term loans", sheet="LTL")
        cites = [ref(c, P2, "Bank loan"), ref(c, P2, "Management adjustment"), ref(c, P2)]
        wrong = verdict("At 31 December 2025, the adjusted balance of long-term loans was negative CNY8.76 million.", c, cites, [P2])
        self.assertIn("ADJUSTMENT_AS_BALANCE", {f["code"] for f in wrong["findings"] if f["severity"] == "review"}, wrong["findings"])
        right = verdict("At 31 December 2025, the management adjustment was negative CNY8.76 million.", c, cites, [P2])
        self.assertNotIn("ADJUSTMENT_AS_BALANCE", {f["code"] for f in right["findings"]})

    def test_a_currency_clash_in_a_note_needs_the_same_period_and_figures_that_say_something(self):
        p0 = "2023-12-31"
        rows = [("应付利息", "detail", {p0: 1_000_000, P2: 30_005_000}), ("Total", "total", {p0: 1_000_000, P2: 30_005_000})]
        c = build(rows, notes=["「2023」境外股东出资3,000.5万美元。"], periods=(p0, P2))
        self.assertEqual(cl.currency_conflicts(c), [], "the note is of 2023 and the equal figure is of 2025")
        c = build([("应付利息", "detail", {p0: 30_005_000, P2: 1_000_000}), ("Total", "total", {p0: 30_005_000, P2: 1_000_000})],
                  notes=["「2023」境外股东出资3,000.5万美元。"], periods=(p0, P2))
        self.assertEqual([(f["written"], f["period"]) for f in cl.currency_conflicts(c)], [("3,000.5万", p0)], "the same period: a clash")
        coarse = build([("借款", "detail", {P1: 1_490_000, P2: 1_490_000}), ("Total", "total", {P1: 1_490_000, P2: 1_490_000})], notes=["借款额度为1百万美元。"])
        self.assertEqual(cl.currency_conflicts(coarse), [], "1百万 says one digit: 1,490,000 is not it")


class ReviewOf1f496ac20261211(unittest.TestCase):
    """What a review of 1f496ac found, each reproduced before it was changed (2026-12-11, the second round on the same rules)."""

    def test_a_note_that_says_no_currency_cannot_make_a_dollar_sentence_a_clash(self):
        """A note in "$", and one that writes 美元 once for two amounts, were read as yuan, and the sentence that repeated them correctly was locked red."""
        rows = [("借款", "detail", {P1: 100, P2: 1_980_000}), ("Total", "total", {P1: 100, P2: 1_980_000})]
        c = build(rows, notes=["借款本金$1.98 million"])
        v = verdict("2025年12月31日，借款本金USD1.98 million。", c, [c.notes[0]["ref"]], [P2])
        self.assertNotIn("CURRENCY_MISMATCH", codes(v), "a bare $ is dollars")
        self.assertEqual([(a["written"], a["currency"]) for a in cl.note_figures({"text": "两笔美元借款本金分别为198.87百万及12.35百万美元"}, [P2])["amounts"]],
                         [("198.87百万", "USD"), ("12.35百万", "USD")], "the currency written once after two amounts is both's")
        self.assertEqual([cl._currency_at("100万元及50万美元", 0, 4), cl._currency_at("100万元及50万美元", 5, 9)], ["CNY", "USD"], "but not when the first is in yuan")
        rows = [("中行", "detail", {P1: 100, P2: 198_870_238.82}), ("Total", "total", {P1: 100, P2: 198_870_238.82})]
        c = build(rows, notes=["累计借款198.87百万元，未还本金198.87百万元"])
        wrong = verdict("2025年12月31日，累计借款198.87百万美元。", c, [c.notes[0]["ref"], ref(c, P2)], [P2])
        self.assertIn("CURRENCY_MISMATCH", codes(wrong), "a note that says 元 and a table in yuan: a clash")
        other_year = build([("中行", "detail", {P1: 198_870_238.82, P2: 100}), ("Total", "total", {P1: 198_870_238.82, P2: 100})], notes=[])
        v = verdict("2025年12月31日，借款本金198.87百万美元。", other_year, [ref(other_year, P2)], [P2])
        self.assertNotIn("CURRENCY_MISMATCH", codes(v), "the same figure in yuan sits in another year")

    def test_the_zeros_after_a_decimal_point_are_digits_that_say_something(self):
        for written, digits in (("200.00百万", 5), ("1,200.0万", 5), ("0.125", 3), ("300万", 1), ("1,500万", 2), ("198.87百万", 5), ("１．２５百万", 3)):
            self.assertEqual(cl._significant_digits(written), digits, written)
        rows = [("借款", "detail", {P1: 1, P2: 200_000_000}), ("Total", "total", {P1: 1, P2: 200_000_000})]
        c = build(rows, notes=["「2025」未还本金为200.00百万美元。"])
        self.assertEqual([f["written"] for f in cl.currency_conflicts(c)], ["200.00百万"])

    def test_all_of_it_is_one_line_only_where_the_object_is_the_lines_it_names(self):
        rows = [("银行存款", "detail", {P1: 4_000_000, P2: 4_570_000}), ("其他货币资金", "detail", {P1: 3_000_000, P2: 3_000_000}),
                ("库存现金", "detail", {P1: 0, P2: 331_000}), ("Total", "total", {P1: 7_000_000, P2: 7_901_000})]
        c = build(rows, notes=[], account="货币资金", sheet="Cash")
        cites = [ref(c, P2), ref(c, P2, "银行存款"), ref(c, P2, "其他货币资金"), ref(c, P2, "库存现金")]
        for right in ("2025年12月31日货币资金余额为790.1万元，均为银行存款、其他货币资金及库存现金。",
                      "2025年12月31日货币资金余额为790.1万元，其中银行存款457.0万元，其余333.1万元均为其他货币资金。",
                      "2025年12月31日货币资金余额为790.1万元，其中活期部分均为银行存款对应的协定存款。",
                      "2025年12月31日货币资金余额为790.1万元（含其他货币资金300.0万元），上年末货币资金700.0万元均为银行存款。"):
            self.assertNotIn("ALL_IS_ONE_LINE", codes(verdict(right, c, cites, [P2])), right)
        wrong = verdict("2025年12月31日货币资金余额为790.1万元，均为银行存款、库存现金。", c, cites, [P2])
        self.assertIn("ALL_IS_ONE_LINE", codes(wrong), "two of the three lines named is still not the balance")

    def test_a_period_in_a_bracket_of_its_own_is_the_amounts_and_a_date_an_event_happened_on_is_not(self):
        def year_month(text):
            a = cl.text_amounts(text)[-1]
            m = cl.attached_period(text, a["start"], a["end"], cl.period_mentions(text))
            return (m.get("year"), m.get("month")) if m else None
        self.assertEqual(year_month("2025年度营业成本为1,315.2万元，本期营业成本（2026年1月）为130.1万元；同期物业管理费为9.6万元。"), (2026, 1))
        self.assertEqual(year_month("2026年1月营业成本为130.1万元，目标公司成立于2024年3月，同期物业管理费为9.6万元。"), (2026, 1))
        self.assertEqual(year_month("2026年1月营业成本为130.1万元（房屋建筑物于2024年3月完工转固），其中物业管理费为9.6万元。"), (2026, 1))
        self.assertEqual(year_month("甲所22.36万元（含2025年审计费18.36万元）"), (2025, None), "the amount inside the bracket is under the bracket's date")
        self.assertEqual(year_month("余额130万元（2025年12月31日）"), (2025, 12), "a period that follows the amount in a bracket labels it")

    def test_a_provision_account_is_not_a_forecast(self):
        c = build(notes=[])
        v = verdict("2025年12月31日预计负债余额为120.0万元。", c, [ref(c, P2)], [P2])
        self.assertNotIn("CAUSE_UNSUPPORTED", codes(v))

    def test_the_adjustment_guard_does_not_read_across_amounts_or_years(self):
        rows = [("Bank loan", "detail", {P1: 199_862_079.55, P2: 198_870_238.82}), ("Management adjustment", "detail", {P1: -6_803_815.47, P2: -8_760_803.64}),
                ("Total", "total", {P1: 193_058_264.08, P2: 190_109_435.18})]
        c = build(rows, notes=[], account="Long-term loans", sheet="LTL")
        cites = [ref(c, P2, "Bank loan"), ref(c, P2, "Management adjustment"), ref(c, P2)]
        v = verdict("At 31 December 2025, the adjusted balance of CNY190 million included an adjustment of negative CNY8.76 million.", c, cites, [P2])
        self.assertNotIn("ADJUSTMENT_AS_BALANCE", {f["code"] for f in v["findings"]}, "the adjusted balance is the first figure, not the second")
        rows = [("中行", "detail", {P1: 199_862_079.55, P2: 198_870_238.82}), ("工行", "detail", {P1: 8_761_000, P2: 0}), ("管理层调整", "detail", {P1: -6_803_815.47, P2: -8_760_803.64}),
                ("Total", "total", {P1: 201_819_264, P2: 190_109_435.18})]
        c = build(rows, notes=[], account="长期借款", sheet="LTL")
        cites = [ref(c, P2, "中行"), ref(c, P2, "管理层调整"), ref(c, P2)]
        v = verdict("2025年12月31日，对中行的借款1.99亿元，管理层调整后余额为负876.1万元。", c, cites, [P2])
        self.assertIn("ADJUSTMENT_AS_BALANCE", {f["code"] for f in v["findings"] if f["severity"] == "review"}, "an unrelated line of another year does not excuse it")

    def test_percent_and_unit_text_is_read_as_written(self):
        from fdd_utils.ai import validator as V
        self.assertEqual([p["value"] for p in cl.text_percents("占比为１２．５％")], [12.5])
        self.assertEqual(V.display_half_ulp("１９８．８７百万"), 5000.0)
        self.assertEqual([s["value"] for s in cl.text_amounts("1.5億及500萬元")], [150_000_000.0, 5_000_000.0], "traditional 億 and 萬")

    def test_an_english_subtraction_a_currency_label_and_more_verbs_are_not_signs(self):
        def sign(text):
            return [s.get("sign") or "" for s in cl.text_amounts(text)][-1]
        self.assertEqual(sign("gross revenue of CNY10.00 million minus CNY1.30 million of rebates."), "", "arithmetic")
        self.assertEqual(sign("stood at minus CNY7.07 million."), "-")
        self.assertEqual(sign("Bank loan - USD1.30 million"), "", "a label and its currency")
        self.assertEqual(sign("Operating profit remained - CNY1.30 million"), "-")
        self.assertEqual(sign("The target recorded negative net assets of CNY7.07 million"), "-")

    def test_a_note_of_a_year_the_table_does_not_have_is_history(self):
        p0 = "2024-12-31"
        rows = [("应付利息", "detail", {p0: 1_000_000, P2: 3_055_000}), ("Total", "total", {p0: 1_000_000, P2: 3_055_000})]
        for note in ("2024年授信额度为305.5万美元。", "「2022」历史授信额度为305.5万美元。"):
            c = build(rows, notes=[note], periods=(p0, P2))
            self.assertEqual(cl.currency_conflicts(c), [], note)
        c = build(rows, notes=["2025年授信额度为305.5万美元。"], periods=(p0, P2))
        self.assertEqual([f["period"] for f in cl.currency_conflicts(c)], [P2], "the year the table has: a clash")

    def test_a_reading_is_not_asked_for_where_the_answer_is_known(self):
        from fdd_utils.agent import grading
        outcome = {"verdicts": [{"verdict": "failed", "findings": [{"severity": "failed", "dimension": "amounts", "code": "CURRENCY_MISMATCH"}]},
                                {"verdict": "failed", "findings": [{"severity": "failed", "dimension": "amounts", "code": "AMOUNT_UNMATCHED"}]},
                                {"verdict": "failed", "findings": [{"severity": "failed", "dimension": "amounts", "code": "CURRENCY_MISMATCH"},
                                                                   {"severity": "failed", "dimension": "amounts", "code": "AMOUNT_UNMATCHED"}]}]}
        self.assertEqual(grading.pick(outcome), [1, 2])


class ReviewOfE41892f20261211(unittest.TestCase):
    """A review of e41892f, and the client deck made with it: the sentence 均为银行存款 over a tab whose lines are English was still black."""

    def test_a_change_between_the_balance_and_all_of_it_does_not_hide_the_balance(self):
        rows = [("银行存款", "detail", {P1: 4_000_000, P2: 4_570_000}), ("其他货币资金", "detail", {P1: 3_000_000, P2: 3_331_000}), ("Total", "total", {P1: 7_000_000, P2: 7_901_000})]
        c = build(rows, notes=[], account="货币资金", sheet="Cash")
        cites = [ref(c, P2), ref(c, P2, "银行存款"), ref(c, P2, "其他货币资金")]
        self.assertIn("ALL_IS_ONE_LINE", codes(verdict("2025年12月31日货币资金余额为790.1万元，较上年末增加90.1万元，均为银行存款。", c, cites, [P2])))

    def test_lines_of_an_english_tab_are_named_in_chinese_by_the_decks_own_glossary(self):
        rows = [("Deposits with banks", "detail", {P1: 4_000_000, P2: 4_570_000}), ("Other monetary funds", "detail", {P1: 3_000_000, P2: 3_331_000}),
                ("Total", "total", {P1: 7_000_000, P2: 7_901_000})]
        c = build(rows, notes=[], account="货币资金", sheet="Cash")
        cites = [ref(c, P2), ref(c, P2, "Deposits with banks"), ref(c, P2, "Other monetary funds")]
        self.assertIn("ALL_IS_ONE_LINE", codes(verdict("2025年12月31日货币资金余额为790.1万元，均为银行存款。", c, cites, [P2])), "the client deck's sentence")
        self.assertNotIn("ALL_IS_ONE_LINE", codes(verdict("2025年12月31日货币资金余额为790.1万元，均为银行存款及其他货币资金。", c, cites, [P2])), "both lines named")
        only = [("Deposits with banks", "detail", {P1: 7_000_000, P2: 7_901_000}), ("Other monetary funds", "detail", {P1: 0, P2: 0}), ("Total", "total", {P1: 7_000_000, P2: 7_901_000})]
        c2 = build(only, notes=[], account="货币资金", sheet="Cash")
        self.assertNotIn("ALL_IS_ONE_LINE", codes(verdict("2025年12月31日货币资金余额为790.1万元，均为银行存款。", c2, [ref(c2, P2), ref(c2, P2, "Deposits with banks")], [P2])), "it is all bank deposits")

    def test_a_word_of_two_characters_in_the_glossary_does_not_say_which_line_a_sentence_means(self):
        rows = [("Deposits with banks", "detail", {P1: 4_000_000, P2: 4_570_000}), ("Other", "detail", {P1: 3_000_000, P2: 3_331_000}), ("Total", "total", {P1: 7_000_000, P2: 7_901_000})]
        c = build(rows, notes=[], account="货币资金", sheet="Cash")
        self.assertEqual(cl._in_chinese("Other"), ())
        self.assertNotIn("ALL_IS_ONE_LINE", codes(verdict("2025年12月31日货币资金余额为790.1万元，均为其他货币资金。", c, [ref(c, P2)], [P2])))


if __name__ == "__main__":
    unittest.main(verbosity=2)
