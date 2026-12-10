"""The place refused sentences are kept (fdd_utils/agent/issues.py): written from a session, replayed with no workbook.

    python ad-hoc/workbench/test_issue_cases.py
"""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(Path(__file__).resolve().parent))

from test_claims import P1, P2, build, ref  # noqa: E402

from fdd_utils.agent import issues  # noqa: E402
from fdd_utils.ai import claims as cl  # noqa: E402


class Fixture:
    """An account with one right and one wrong sentence, as a session would hold it after a run."""

    def __init__(self):
        rows = [("预提成本", "detail", {P1: 0, P2: 48600}), ("仓库建造成本", "detail", {P1: 600000, P2: 600000}),
                ("Total", "total", {P1: 600000, P2: 648600})]
        self.contract = build(rows=rows, notes=[], account="在建工程")
        cl.standard_derived(self.contract)
        total = ref(self.contract, P2)
        self.claims = [
            {"account": "在建工程", "kind": "amount", "text": "2025年末余额为64.86万元。", "periods": [P2], "cites": [total]},
            {"account": "在建工程", "kind": "amount", "text": "2025年末余额为70.00万元。", "periods": [P2], "cites": [total]}]
        for c in self.claims:
            c["source_version"] = self.contract.source_version
        outcome = cl.verify_candidate(self.claims, {"在建工程": self.contract}, default_account="在建工程")
        candidate = SimpleNamespace(claims=self.claims, outcome=outcome, accepted=False, validated=False)
        self.source = SimpleNamespace(candidates={"在建工程": candidate}, contracts={"在建工程": self.contract})


class KeptAndReplayed(unittest.TestCase):
    def test_only_the_refused_sentence_is_kept_and_it_stays_open_while_it_is_wrong(self):
        fx = Fixture()
        with tempfile.TemporaryDirectory() as tmp:
            written = issues.capture(fx.source, Path(tmp), entity="Entity A", code="abc123")
            self.assertEqual(len(written), 1)
            result = issues.replay(written[0])
        self.assertEqual([r["claim"] for r in result["was"]], [1])
        self.assertEqual(result["status"], "open")
        self.assertEqual([r["claim"] for r in result["now"]], [1])

    def test_a_case_whose_refusal_the_code_no_longer_makes_is_fixed(self):
        # the stored refusal is edited into a right sentence: the verifier as it is now passes it, so the case reads as fixed
        import json
        fx = Fixture()
        with tempfile.TemporaryDirectory() as tmp:
            path = issues.capture(fx.source, Path(tmp), entity="Entity A")[0]
            case = json.loads(path.read_text(encoding="utf-8"))
            case["claims"][1]["text"] = "2025年末余额为64.86万元。"
            path.write_text(json.dumps(case, ensure_ascii=False), encoding="utf-8")
            result = issues.replay(path)
            self.assertEqual(result["status"], "fixed")
            self.assertEqual(issues.summary([result])["by_status"], {"fixed": 1})

    def test_a_later_run_of_the_same_account_keeps_the_earlier_case(self):
        fx = Fixture()
        with tempfile.TemporaryDirectory() as tmp:
            first = issues.capture(fx.source, Path(tmp), entity="Entity A")[0]
            again = issues.capture(fx.source, Path(tmp), entity="Entity A")[0]
            self.assertEqual(first, again)
            self.assertEqual(len(list(first.parent.glob("*.json"))), 1, "the same draft and refusal is the same case")
            fx.claims[1]["text"] = "2025年末余额为71.00万元。"
            fx.source.candidates["在建工程"].outcome = cl.verify_candidate(fx.claims, fx.source.contracts, default_account="在建工程")
            issues.capture(fx.source, Path(tmp), entity="Entity A")
            self.assertEqual(len(list(first.parent.glob("*.json"))), 2, "a different refusal is a different case, and both are kept")

    def test_an_account_with_nothing_refused_leaves_no_case(self):
        fx = Fixture()
        fx.source.candidates["在建工程"].outcome = cl.verify_candidate(fx.claims[:1], fx.source.contracts, default_account="在建工程")
        fx.source.candidates["在建工程"].claims = fx.claims[:1]
        with tempfile.TemporaryDirectory() as tmp:
            self.assertEqual(issues.capture(fx.source, Path(tmp), entity="Entity A"), [])

    def test_the_summary_names_the_codes_the_open_cases_are_refused_with(self):
        fx = Fixture()
        with tempfile.TemporaryDirectory() as tmp:
            result = issues.replay(issues.capture(fx.source, Path(tmp), entity="Entity A")[0])
        s = issues.summary([result])
        self.assertEqual(s["cases"], 1)
        self.assertTrue(s["open_by_code"])


class Printed(unittest.TestCase):
    def test_one_book_by_part_of_its_name_with_its_whole_paragraph_and_the_refused_sentence_marked(self):
        # 2026-12-07: the app names an upload <name>-<hash>; the owner sends back one book's marked sentences after a run in the app
        import contextlib
        import io
        import issue_cases as IC
        fx = Fixture()
        with tempfile.TemporaryDirectory() as tmp:
            issues.capture(fx.source, Path(tmp), entity="Entity A-1f2e3d4c5b6a7980")
            issues.capture(fx.source, Path(tmp), entity="Entity B")
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                IC.main(["replay", "--dir", tmp, "--entity", "Entity A", "--paragraph"])
            none = io.StringIO()
            with contextlib.redirect_stdout(none):
                IC.main(["replay", "--dir", tmp, "--entity", "Entity C"])
        text = out.getvalue()
        self.assertIn("Entity A-1f2e3d4c5b6a7980 / 在建工程", text)
        self.assertNotIn("Entity B", text)
        self.assertIn("  1. 2025年末余额为64.86万元。", text)
        self.assertRegex(text, r"  2\. \[red [A-Z_,]+\] 2025年末余额为70\.00万元。")
        self.assertIn("CASES 1", text)
        self.assertIn("no cases under", none.getvalue())

    def test_one_account_with_what_its_refused_sentence_cites_and_the_tabs_lines(self):
        # 2026-12-07: two refusals of a book's run could not be told right or wrong from the sentence alone (which lines it named)
        import contextlib
        import io
        import issue_cases as IC
        fx = Fixture()
        with tempfile.TemporaryDirectory() as tmp:
            issues.capture(fx.source, Path(tmp), entity="Entity A")
            out, none = io.StringIO(), io.StringIO()
            with contextlib.redirect_stdout(out):
                IC.main(["replay", "--dir", tmp, "--account", "应付", "--account", "在建", "--facts"])
            with contextlib.redirect_stdout(none):
                IC.main(["replay", "--dir", tmp, "--account", "应付"])
        text = out.getvalue()
        self.assertRegex(text, r"cites F\d+ \(total\) 2025-12-31 64\.86万 \[total")
        self.assertRegex(text, r"line  F\d+ 仓库建造成本 2025-12-31 60\.00万 \[component")
        self.assertRegex(text, r"line  F\d+ 预提成本 2025-12-31 4\.86万 \[component")
        self.assertIn("an account named with '应付'", none.getvalue())


if __name__ == "__main__":
    unittest.main()
