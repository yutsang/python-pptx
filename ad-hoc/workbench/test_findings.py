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

    def test_a_reply_is_read_ranked_and_each_figure_checked_and_an_unreadable_one_is_said(self):
        reply = {"findings": [{"title": "T", "severity": "HIGH", "what": "w", "figures": [{"label": "x", "expr": "918.6/12*4", "value": 306.2, "unit": "万元"}],
                               "why": "y", "accounts": ["A"], "ask": "q"}, {"severity": "low"}]}
        got = FD.parse("here: " + json.dumps(reply))
        self.assertEqual([f["title"] for f in got], ["T"], "a finding without a title is dropped")
        self.assertEqual(got[0]["severity"], "high")
        self.assertIsNone(FD.parse("no json"))
        self.assertIsNone(FD.parse(json.dumps({"findings": "x"})))

        class Router:
            roles = ("primary",)

            def call_as(self, *a):
                return {"content": json.dumps(reply)}
        src = SimpleNamespace(bs_is_results={"balance_sheet": pd.DataFrame({"Description": ["Cash"], "p": [9186000]})}, candidates={}, language="Chi")
        out = FD.key_findings(src, Router(), role="escalation")
        self.assertEqual(out["findings"][0]["checks"][0]["status"], "ok", "the escalation role is not there, so the primary read it")
        self.assertEqual(FD.key_findings(SimpleNamespace(bs_is_results={}), Router())["error"], "the Financials gave no statement to read")


if __name__ == "__main__":
    unittest.main()
