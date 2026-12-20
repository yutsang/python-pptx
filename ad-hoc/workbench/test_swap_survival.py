"""The exchange measurement of swap_survival.py as a gate suite (the third review of 2026-12-20, 7.2): how often a sentence the unit tests see verified
still passes with two of its amounts exchanged. The gate prints the rates (GATE_NOTES). The suite fails when more exchanges or more sentences survive than
on 7490578 (186 and 84), or when a rate is more than half a point above the review's (15.9% and 40.0%: a corpus that shrank). Free, no model; it runs the
five suites of the corpus again (about 40 s).
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[1]))
sys.path.insert(0, str(HERE))

import swap_survival as SS  # noqa: E402

#: one line each, printed by migration_checks.py under this suite's line
GATE_NOTES: list = []


class SwapSurvival(unittest.TestCase):

    def test_the_exchanges_that_still_pass_are_no_more_than_the_review_measured(self):
        n = SS.measure(SS.collect())
        GATE_NOTES.append(SS.report(n))
        print(SS.report(n))
        self.assertGreater(n["with_pair"], 150, "the corpus is the unit tests' own sentences: a few hundred with two different amounts")
        self.assertLessEqual(n["survived"], SS.BASELINE["survived"], SS.report(n))
        self.assertLessEqual(n["sentences_survived"], SS.BASELINE["sentences_survived"], SS.report(n))
        self.assertLessEqual(n["by_exchange"], SS.BASELINE["by_exchange"] + 0.005, SS.report(n))
        self.assertLessEqual(n["by_sentence"], SS.BASELINE["by_sentence"] + 0.005, SS.report(n))

    def test_the_measurement_counts_what_a_verifier_lets_through(self):
        """A verifier that passes everything survives every exchange; the real one refuses the list put out of order."""
        from unittest import mock
        from fdd_utils.ai import claims as cl
        from test_claims import P1, P2, build, ref
        c = build()
        claim = {"account": c.account, "kind": "composition", "text": "2025年末应收账款余额为130.0万元，其中甲公司70.0万元、乙公司30.0万元",
                 "periods": [P1, P2], "cites": [ref(c, P2), ref(c, P2, "甲公司"), ref(c, P2, "乙公司")]}
        cases = [(claim, {c.account: c}, (), {})]
        with mock.patch.object(cl, "_verify_claim", return_value={"verdict": "verified", "structural": []}):
            lax = SS.measure(cases)
        self.assertEqual((lax["tried"], lax["survived"], lax["sentences_survived"]), (3, 3, 1))
        real = SS.measure(cases)
        self.assertEqual(real["tried"], 3)
        self.assertEqual(real["survived"], 2, "甲公司30.0万元、乙公司70.0万元 is refused (WRONG_LINE); the two with the balance exchanged still pass")

    def test_a_wrong_sentence_the_rules_pass_and_its_right_twin_are_one_exchange_apart(self):
        """What EXCLUDED leaves out and why: exchanged, a wrong sentence the verdict passes is the right one."""
        wrong, right = "2025年末乙公司及甲公司余额分别为70万元及30万元", "2025年末乙公司及甲公司余额分别为30万元及70万元"
        self.assertEqual(SS.exchanges(wrong), [right])
        self.assertEqual(SS.exchanges(right), [wrong])
        self.assertEqual(SS.exchanges("2025年末乙公司及甲公司余额均为30万元及30万元"), [], "two equal amounts are no exchange")


if __name__ == "__main__":
    unittest.main()
