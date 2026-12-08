"""The key findings of the whole book (agent/findings.py): the figures a finding quotes are worked out again by Python from the expression the model
wrote, and checked against the numbers of the tables it was given. No model is asked here. Free.
"""
from __future__ import annotations

import json
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

from fdd_utils.agent import findings as FD  # noqa: E402


class Figures(unittest.TestCase):
    KNOWN = [918.6, -1032.9, 12300.8]

    def test_an_expression_is_worked_out_again_and_only_arithmetic_is_worked_out(self):
        value, literals = FD.evaluate("(918.6-1032.9)/918.6*100")
        self.assertAlmostEqual(value, -12.44, 1)
        self.assertEqual(sorted(literals), [100.0, 918.6, 918.6, 1032.9])
        self.assertIsNone(FD.evaluate("__import__('os').system('x')"))
        self.assertIsNone(FD.evaluate("abs(3)"))
        self.assertIsNone(FD.evaluate("1/0"))
        self.assertEqual(FD.evaluate("12,300.8*2")[0], 24601.6)

    def test_a_figure_is_ok_off_foreign_or_unreadable(self):
        check = lambda e, v: FD.check_figure({"expr": e, "value": v}, self.KNOWN)["status"]                       # noqa: E731
        self.assertEqual(check("(918.6-1032.9)/918.6*100", -12.4), "ok")
        self.assertEqual(check("(918.6-1032.9)/918.6*100", -20), "off")
        self.assertEqual(check("500/918.6*100", 54.4), "foreign", "500 is in no table")
        self.assertEqual(check("918.6/12*4", 306.2), "ok", "12 and 4 are plain constants")
        self.assertEqual(check("not a sum", 1), "unreadable")
        # the acceptance run, 2026-12-07: 59 days for 59.46 was called off. A whole number stands for its rounding to the unit (27 for 27.26);
        # 27.0 claims a tenth and is off, as is 26
        self.assertEqual(check("918.6/12300.8*365", 27), "ok")
        self.assertEqual(check("918.6/12300.8*365", 27.0), "off")
        self.assertEqual(check("918.6/12300.8*365", 26), "off")

    def test_the_tables_are_every_line_of_the_financials_in_every_period_in_wan(self):
        bs = pd.DataFrame({"Description": ["Cash", "Total"], "2024-12-31": [123008000, 5], "2025-12-31": [100000, None]})
        text, known = FD.snapshot(SimpleNamespace(bs_is_results={"balance_sheet": bs, "income_statement": None}))
        self.assertIn("BS (万元) | 2024-12-31 | 2025-12-31", text)
        self.assertIn("Cash | 12,300.8 | 10.0", text)
        self.assertIn(12300.8, known)

    def test_the_agent_starts_from_the_financials_works_a_ratio_out_and_a_finding_with_a_figure_that_does_not_recompute_is_sent_back_twice_at_most(self):
        steps = [{"action": "ratio", "label": "毛利率", "expr": "(918.6-1032.9)/918.6*100", "unit": "%"},
                 {"action": "finding", "title": "T", "severity": "HIGH", "what": "w", "why": "y", "accounts": ["A"], "ask": "q",
                  "figures": [{"label": "x", "expr": "(918.6-1032.9)/918.6*100", "value": -99, "unit": "%"}]},
                 {"action": "finding", "title": "T", "what": "w", "figures": [{"label": "x", "expr": "500/918.6*100", "value": 54.4, "unit": "%"}]},
                 {"action": "finding", "title": "T", "what": "w", "figures": [{"label": "x", "expr": "(918.6-1032.9)/918.6*100", "value": -12.4, "unit": "%"}]},
                 {"action": "done", "why": "enough"}, {"action": "done"}, {"action": "done"}]
        asked = []

        class Router:
            roles = ("primary",)
            i = 0

            def call_as(self, role, system, user, max_tokens, label):
                asked.append(user)
                Router.i += 1
                return {"content": json.dumps(steps[Router.i - 1])}
        seen = []
        statements = pd.DataFrame({"Description": ["Operating income", "Operating costs"], "p": [9186000, -10329000]})
        src = SimpleNamespace(bs_is_results={"balance_sheet": None, "income_statement": statements}, candidates={}, contracts={}, language="Chi", reconciliation=None)
        out = FD.investigate(src, Router(), role="escalation", on_step=seen.append)
        self.assertEqual([s["kind"] for s in seen], ["ratio", "sent_back", "sent_back", "finding", "gate", "gate", "done", "gap"], "no area is answered for: done is sent back twice, then the gap is said")
        self.assertEqual([f["title"] for f in out["findings"]], ["T"])
        self.assertEqual(out["findings"][0]["severity"], "medium", "a severity it does not know is medium")
        self.assertEqual(out["findings"][0]["checks"][0]["status"], "ok")
        self.assertIn("it works out to -12.44", asked[2], "what Python made of the figure goes back to the model")
        self.assertIn("uses a number you have not seen", asked[3])
        self.assertIn("毛利率 = (918.6-1032.9)/918.6*100 = -12.44%", asked[1], "a ratio it worked out is kept and shown to it")
        self.assertEqual(out["model_calls"], 7)

    def test_an_account_it_opens_is_read_from_the_contract_and_its_numbers_become_numbers_it_may_use(self):
        from unittest import mock
        calls = []

        def digest(source, tab):
            calls.append(tab)
            return "ACCOUNT 应收账款\n  total: p: 674.5", [674.5]
        steps = [{"action": "open", "account": "应收账款"}, {"action": "open", "account": "应收账款"}, {"action": "open", "account": "无此科目"},
                 {"action": "finding", "title": "F", "figures": [{"label": "x", "expr": "674.5/2", "value": 337.25, "unit": "万元"}]}, {"action": "done"}, {"action": "done"}, {"action": "done"}]

        class Router:
            roles = ("primary",)
            i = 0

            def call_as(self, *a):
                Router.i += 1
                return {"content": json.dumps(steps[Router.i - 1])}
        survey = SimpleNamespace(lines=[SimpleNamespace(name="应收账款", tab="应收账款", status="supported")])
        src = SimpleNamespace(bs_is_results={"balance_sheet": pd.DataFrame({"Description": ["x"], "p": [10000]}), "income_statement": None}, contracts={}, candidates={}, language="Chi")
        with mock.patch.object(FD, "_account_digest", side_effect=digest):
            out = FD.investigate(src, Router(), survey=survey)
        self.assertEqual(calls, ["应收账款"], "an account is opened once")
        self.assertEqual(out["findings"][0]["checks"][0]["status"], "ok", "674.5 was seen when the account was opened")
        # the second open of the same account is said as a repeat (on the default path since 2026-12-07)
        self.assertEqual([s["kind"] for s in out["steps"]], ["open", "open", "open", "finding", "gate", "gate", "done", "gap"])
        self.assertEqual(out["steps"][1]["text"], "应收账款 again: opened before")

    def test_nothing_to_read_and_a_model_that_fails_end_it_with_what_there_is(self):
        self.assertEqual(FD.investigate(SimpleNamespace(bs_is_results={}), SimpleNamespace(roles=("primary",)))["error"], "the Financials gave no statement to read")

        class Broken:
            roles = ("primary",)

            def call_as(self, *a):
                raise RuntimeError("the gateway refused")
        src = SimpleNamespace(bs_is_results={"balance_sheet": pd.DataFrame({"Description": ["x"], "p": [10000]}), "income_statement": None}, contracts={}, candidates={},
                              language="Chi", reconciliation=None)
        out = FD.investigate(src, Broken())
        self.assertIn("the gateway refused", out["error"])
        self.assertEqual(out["findings"], [])


class Ledger(unittest.TestCase):
    """The areas a buyer's adviser covers, the panel Python works out first, and a reply that carries several steps."""

    def src(self):
        bs = pd.DataFrame({"Description": ["Cash at bank", "Accounts receivable", "Total assets", "Other payables", "Total liabilities", "Retained earnings", "Total owners' equity",
                                           "Total liabilities and owners' equity"],
                           "2019-12-31": [1e9, 1e9, 4e9, 2e9, 2e9, -1e9, 2e9, 4e9],
                           "2020-12-31": [1000000, 500000, 10000000, 6000000, 6000000, -2000000, 4000000, 10000000],
                           "2021-12-31": [1200000, 800000, 11000000, 7000000, 7000000, -2500000, 4000000, 11000000]})
        inc = pd.DataFrame({"Description": ["Operating income", "Operating costs", "Gross profit", "Financial expenses", "Operating profit/(loss)", "Net profit/(loss)"],
                            "2020-12-31": [12000000, -10000000, 2000000, -1000000, 800000, 800000],
                            "2021-12-31": [15000000, -13000000, 2000000, -900000, 1100000, 500000]})
        return SimpleNamespace(bs_is_results={"balance_sheet": bs, "income_statement": inc}, candidates={}, contracts={}, language="Eng", reconciliation=None)

    def test_the_panel_works_out_what_a_reader_works_out_first_and_leaves_out_a_column_in_another_unit(self):
        text, numbers = FD.panel(self.src())
        self.assertIn("COLUMN 2019-12-31", text, "a column 1000 times the others is said to be in another unit")
        self.assertIn("Revenue growth (annualised where a part-year): 2021-12-31 vs 2020-12-31: +25.0%", text)
        self.assertIn("Gross margin (gross profit / revenue): 2020-12-31: 16.7% | 2021-12-31: 13.3%", text)
        self.assertIn("Other payables / total liabilities: 2020-12-31: 100.0% | 2021-12-31: 100.0%", text)
        self.assertNotIn("2019-12-31: ", text.split("COLUMN")[1].split("\n", 1)[1], "and it is in no comparison")
        self.assertIn("Retained earnings against net profit: 2021-12-31: retained earnings moved -50.0, net profit 50.0 (differ by -100.0", text, "a movement that is not the profit is said")
        self.assertIn(25.0, numbers)

    def test_the_panel_names_both_gross_margins_when_the_financials_line_takes_off_more_than_cost(self):
        # 2026-12-06, the fourth run: the Financials' 毛利 took off 税金及附加 too; a finding quoted that margin in its words and revenue less cost
        # in its figures
        src = self.src()
        inc = src.bs_is_results["income_statement"]
        inc.loc[inc["Description"] == "Gross profit", ["2020-12-31", "2021-12-31"]] = [1500000, 1400000]
        text, _ = FD.panel(src, explore=True)
        self.assertIn("Gross margin (the Financials' gross profit line / revenue; that line takes off more than operating cost, e.g. taxes and surcharges): "
                      "2020-12-31: 12.5% | 2021-12-31: 9.3%", text)
        self.assertIn("Gross margin on revenue less operating cost only: 2020-12-31: 16.7% | 2021-12-31: 13.3%", text)
        self.assertEqual(FD.panel(src)[0], text, "without agent.explore too since 2026-12-07 (a book's words said -34.7%, its figure -12.4%)")
        self.assertNotIn("Gross margin on revenue less", FD.panel(self.src(), explore=True)[0], "one margin when the line is revenue less cost")

    def test_a_part_year_amount_put_with_a_full_year_or_annualised_one_is_told_and_annualising_it_is_not(self):
        # 2026-12-06: -34.9 / 654.6 (a half-year gross profit over an annualised revenue) and 1145.2 - 1993.9 passed, their arithmetic right
        inc = pd.DataFrame({"Description": ["Operating income", "Operating costs", "Net profit/(loss)"],
                            "2020-12-31": [14000000, -12500000, 400000], "2021-12-31": [15000000, -13000000, 500000],
                            "2022-06-30": [6000000, -5100000, 210000]})        # two periods alone are read as two half-years (facts._period_lengths)
        src = SimpleNamespace(bs_is_results={"balance_sheet": None, "income_statement": inc}, candidates={}, contracts={}, language="Eng")
        basis = FD.period_basis(src)
        self.assertEqual((basis[600.0], basis[1500.0], basis[1200.0]), ({"part"}, {"year"}, {"annualised"}))
        self.assertIn("600 is a part-year amount and 1500 a full-year one", FD.mixed_periods({"expr": "600 - 1500"}, basis))
        self.assertIn("an annualised one", FD.mixed_periods({"expr": "90 / 1200 * 100"}, basis | {90.0: {"part"}}))
        for fine in ("600 * 2 - 1500", "(600 * 12 / 6) / 1500", "90 / 600 * 100", "1500 - 1300", "not arithmetic"):
            self.assertEqual(FD.mixed_periods({"expr": fine}, basis | {90.0: {"part"}}), "", fine)

    def test_without_explore_a_line_with_no_tab_opened_again_is_a_repeat_and_a_figure_mixing_periods_is_sent_back(self):
        # 2026-12-07, a book's step 4 in the app (agent.explore off): two lines with no tab opened sixteen times, and the Financials' expenses
        # carried a minus sign that a finding read as words; the checks that only ran with agent.explore run on the default path
        inc = pd.DataFrame({"Description": ["Operating income", "Operating costs", "Net profit/(loss)"],
                            "2020-12-31": [14000000, -12500000, 400000], "2021-12-31": [15000000, -13000000, 500000],
                            "2022-06-30": [6000000, -5100000, 210000]})
        src = SimpleNamespace(bs_is_results={"balance_sheet": None, "income_statement": inc}, candidates={}, contracts={}, language="Eng")
        replies = [{"actions": [{"action": "open", "account": "Accounts receivable"}, {"action": "open", "account": "Accounts receivable"},
                                {"action": "finding", "area": "revenue", "title": "Cost over revenue",
                                 "figures": [{"label": "half-year cost / annualised revenue", "expr": "510 / 1200 * 100", "value": 42.5, "unit": "%"}]}]},
                   {"actions": [{"action": "done"}]}]

        class Router:
            roles = ("primary",)
            i = 0

            def call_as(self, role, system, user, max_tokens, label):
                Router.i += 1
                return {"content": json.dumps(replies[min(Router.i, len(replies)) - 1])}
        survey = SimpleNamespace(lines=[SimpleNamespace(name="Accounts receivable", tab="", status="no_tab", hits=[])])
        out = FD.investigate(src, Router(), survey=survey, max_steps=3)
        said = [(s["kind"], s["text"]) for s in out["steps"]]
        self.assertIn(("open", "Accounts receivable again: no tab behind it"), said)
        self.assertTrue(any(k == "sent_back" and "part-year amount with a full-year one" in t for k, t in said), said)
        self.assertEqual(out["findings"], [], "sent back at the last reply, it is not kept without its correction")
        self.assertIn("SIGNS: in TABLES an expense or a cost carries a minus sign", out["panel"])

    def test_a_rise_or_fall_word_the_other_way_from_its_two_figures_is_told(self):
        text = ("财务费用从2023年的95.1万元下降至2026年上半年的126.7万元，但管理费用占比从2023年的19.1%上升至2026年上半年的7.0%。"
                "货币资金从2024年的511.0万元增加到2025年的705.6万元，但2026年又下降到694.4万元。毛利率从-31.7%提升至45.8%。亏损从-100万元减少至-50万元")
        got = FD.wrong_directions(text)
        self.assertEqual(len(got), 2, got)
        self.assertIn("from 95.1万元 to 126.7万元 is a rise, not “下降”", got[0])
        self.assertIn("from 19.1% to 7.0% is a fall, not “上升”", got[1])

    def test_numbers_in_the_words_that_no_figure_or_table_gives_and_a_sign_put_on_a_balance_are_told(self):
        # 2026-12-07, the seventh run
        figures = [{"value": 74.2}, {"value": 76.5}, {"value": 76.3}]
        got = FD.words_not_seen("长期借款占总负债的比例分别为77.3%、76.7%和76.3%，周转天数120天，余额3,715.0万元，降幅达22.0%", [3715.0, 76.33], figures)
        self.assertEqual([g.split(" ")[0] for g in got], ["77.3%", "76.7%", "22.0%"], got)
        self.assertEqual(FD.words_not_seen("周转天数49%", [48.68], []), [], "49 is 48.68 rounded")
        signed = FD.words_not_seen("应交税费从-44.9万元变为-490.7万元，管理费用80.2万元", [44.9, -490.7, -80.2], [])
        self.assertEqual(signed, ["-44.9万元 was seen only as 44.9万元: check its sign"], "an expense written as its size is left alone")
        self.assertEqual(FD.wrong_signs({"expr": "-490.7 - (-44.9)"}, [44.9, -490.7]), "-44.9 was seen only as 44.9: check its sign")
        self.assertEqual(FD.wrong_signs({"expr": "-1628.7 - (-1560.0)"}, [-1628.7, -1560.0, 1560.0]), "", "seen with both signs")
        self.assertEqual(FD.wrong_signs({"expr": "327.3 - 336.8"}, [327.3, -336.8]), "", "a cost written as its size")

    def test_the_panel_says_what_it_could_not_find_and_is_empty_without_statements(self):
        self.assertEqual(FD.panel(SimpleNamespace(bs_is_results={})), ("", []))
        text, _ = FD.panel(self.src())
        self.assertIn("No line found by name for:", text)
        self.assertIn("inventory", text)

    def run_loop(self, replies, **kw):
        asked = []

        class Router:
            roles = ("primary",)
            i = 0

            def call_as(self, role, system, user, max_tokens, label):
                asked.append(user)
                Router.i += 1
                return {"content": json.dumps(replies[min(Router.i, len(replies)) - 1])}
        seen = []
        return FD.investigate(self.src(), Router(), on_step=seen.append, **kw), asked, seen

    def test_a_reply_carries_several_steps_a_ratio_is_free_and_a_finding_covers_its_area(self):
        out, asked, seen = self.run_loop([
            {"actions": [{"action": "ratio", "label": "DSO", "expr": "(500.0*365)/(12000.0)", "unit": "天"},
                         {"action": "finding", "area": "working_capital", "title": "A", "figures": [{"label": "x", "expr": "(500.0*365)/(12000.0)", "value": 15.2, "unit": "天"}]},
                         {"action": "area", "area": "revenue", "verdict": "cleared", "why": "revenue grew 25%, margin 13%, nothing odd"}]},
            {"actions": [{"action": "done"}]}] * 3, max_steps=6)
        self.assertEqual([f["title"] for f in out["findings"]], ["A"])
        self.assertEqual(out["areas"]["working_capital"]["state"], "finding")
        self.assertEqual(out["areas"]["revenue"]["state"], "cleared")
        self.assertEqual(out["areas"]["debt"]["state"], "not_looked", "an area it never answered for is not called cleared")
        self.assertIn("PANEL", asked[0])
        self.assertIn("debt (Debt and debt-like items): OPEN", asked[0])
        self.assertIn("revenue (Revenue and margin): cleared", asked[1], "the ledger goes back to the model")

    def test_done_is_let_through_once_every_area_has_a_finding_or_a_verdict(self):
        # the fixture's PANEL flags retained earnings against net profit (differ by -100.0): consistency cleared against it is sent back once,
        # and cleared again it stands (on the default path since 2026-12-07)
        verdicts = [{"action": "area", "area": k, "verdict": "cleared", "why": "looked at the panel and the tables"} for k, _ in FD.AREAS]
        again = {"action": "area", "area": "consistency", "verdict": "cleared", "why": "the 100.0 is the dividend the equity tab shows"}
        replies = [{"actions": verdicts[i:i + FD.MAX_ACTIONS]} for i in range(0, len(verdicts), FD.MAX_ACTIONS)]
        replies.append({"actions": [again, {"action": "done", "why": "all covered"}]})
        out, asked, seen = self.run_loop(replies, max_steps=6)
        self.assertEqual(out["model_calls"], len(replies))
        self.assertEqual([s["text"][:40] for s in seen if s["kind"] == "gate"], ["Consistency not cleared: the panel flags"])
        self.assertTrue(all(a["state"] == "cleared" for a in out["areas"].values()))

    def test_a_verdict_needs_a_reason_and_an_area_that_exists(self):
        out, asked, seen = self.run_loop([{"actions": [{"action": "area", "area": "revenue", "verdict": "cleared", "why": "ok"},
                                                      {"action": "area", "area": "nonsense", "verdict": "cleared", "why": "long enough reason"}]},
                                         {"actions": [{"action": "done"}]}], max_steps=4)
        self.assertEqual(out["areas"]["revenue"]["state"], "not_looked")
        self.assertIn("a verdict needs the reason", asked[1])
        self.assertIn("the area is one of the keys in AREAS", asked[1], "said, with the keys (on the default path since 2026-12-07)")

    def test_an_account_it_opened_stays_in_the_state_as_one_line_after_the_full_reading_has_gone(self):
        from unittest import mock
        names = [f"acct{i}" for i in range(9)]
        survey = SimpleNamespace(lines=[SimpleNamespace(name=n, tab=n, status="supported", value=1e6, gaps=[], insight=[], kept=[]) for n in names])
        replies = [{"actions": [{"action": "open", "account": n}]} for n in names] + [{"actions": [{"action": "done"}]}]
        asked = []

        class Router:
            roles = ("primary",)
            i = 0

            def call_as(self, role, system, user, max_tokens, label):
                asked.append(user)
                Router.i += 1
                return {"content": json.dumps(replies[min(Router.i, len(replies)) - 1])}
        with mock.patch.object(FD, "_account_digest", side_effect=lambda s, t: (f"ACCOUNT {t}\n  total: p: 1.0", [1.0])), mock.patch.object(FD, "glance", side_effect=lambda s, t: f"glance of {t}"):
            FD.investigate(self.src(), Router(), survey=survey, max_steps=11)
        last = asked[-1]
        self.assertIn("acct0: glance of acct0", last, "the first account it opened is still there as a line, after nine more")
        self.assertNotIn("ACCOUNT acct0", last, "its full reading is not")
        self.assertIn("ACCOUNT acct8", last)

    def test_what_the_survey_noted_goes_to_the_agent(self):
        survey = SimpleNamespace(lines=[SimpleNamespace(name="Other payables", tab="OP", status="supported", value=7e7, gaps=["no ageing"], insight=["97% of liabilities"], kept=["N2"])])
        out, asked, _ = self.run_loop([{"actions": [{"action": "done"}]}], survey=survey, max_steps=1)
        self.assertIn("Other payables: no ageing; noted: 97% of liabilities; 1 note(s) kept from searches (N2)", asked[0])


if __name__ == "__main__":
    unittest.main()
