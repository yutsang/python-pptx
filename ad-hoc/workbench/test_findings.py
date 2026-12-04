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
                 {"action": "done", "why": "enough"}]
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
        self.assertEqual([s["kind"] for s in seen], ["ratio", "sent_back", "sent_back", "finding", "done"])
        self.assertEqual([f["title"] for f in out["findings"]], ["T"])
        self.assertEqual(out["findings"][0]["severity"], "medium", "a severity it does not know is medium")
        self.assertEqual(out["findings"][0]["checks"][0]["status"], "ok")
        self.assertIn("it works out to -12.44", asked[2], "what Python made of the figure goes back to the model")
        self.assertIn("uses a number you have not seen", asked[3])
        self.assertIn("毛利率 = (918.6-1032.9)/918.6*100 = -12.44%", asked[1], "a ratio it worked out is kept and shown to it")
        self.assertEqual(out["model_calls"], 5)

    def test_an_account_it_opens_is_read_from_the_contract_and_its_numbers_become_numbers_it_may_use(self):
        from unittest import mock
        calls = []

        def digest(source, tab):
            calls.append(tab)
            return "ACCOUNT 应收账款\n  total: p: 674.5", [674.5]
        steps = [{"action": "open", "account": "应收账款"}, {"action": "open", "account": "应收账款"}, {"action": "open", "account": "无此科目"},
                 {"action": "finding", "title": "F", "figures": [{"label": "x", "expr": "674.5/2", "value": 337.25, "unit": "万元"}]}, {"action": "done"}]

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
        self.assertEqual([s["kind"] for s in out["steps"]], ["open", "open", "finding", "done"])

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


if __name__ == "__main__":
    unittest.main()
