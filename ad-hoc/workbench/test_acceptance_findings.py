"""acceptance_findings.py: which books it picks and Python's part of the line it reads off a findings run. No workbook, no model. Free."""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

import acceptance_findings as A  # noqa: E402


def _run(**over):
    run = {"error": "", "areas": {k: {"state": "finding"} for k in ("quality_of_earnings", "working_capital")},
           "findings": [{"title": "Margin fell", "checks": [{"status": "ok"}]}], "model_calls": 9}
    run.update(over)
    return run


class Pick(unittest.TestCase):
    BOOKS = [Path(n) for n in ("Project X Portfolio II.databook.Delta.xlsx", "Project X Portfolio II.databook.Alpha.xlsx",
                               "Project X Portfolio II.databook.Beta.xlsx", "Project X Portfolio II 主表.xlsx",
                               "Project X Portfolio I.databook.Gamma.xlsx", "Project X Portfolio I.databook.Eta.xlsx",
                               "Project X Portfolio I 主表.xlsx", "Other book.xlsx")]
    ROLLUPS = {Path("Project X Portfolio II 主表.xlsx"), Path("Project X Portfolio I 主表.xlsx")}

    def test_two_of_portfolio_two_and_one_of_portfolio_one_by_name_leaving_out_the_excluded_and_the_rollups(self):
        got = [p.name for p in A.pick(self.BOOKS, self.ROLLUPS, exclude=["Alpha"])]
        self.assertEqual(got, ["Project X Portfolio II.databook.Beta.xlsx", "Project X Portfolio II.databook.Delta.xlsx",
                               "Project X Portfolio I.databook.Eta.xlsx"])
        self.assertEqual([p.name for p in A.pick(self.BOOKS, self.ROLLUPS, exclude=["Alpha"])], got, "the same folder picks the same books")

    def test_books_named_are_run_instead(self):
        self.assertEqual([p.name for p in A.pick(self.BOOKS, self.ROLLUPS, only=["Gamma"])], ["Project X Portfolio I.databook.Gamma.xlsx"])


class Verdict(unittest.TestCase):
    def test_a_run_with_every_area_answered_and_nothing_flagged_passes(self):
        self.assertEqual(A.verdict(_run()), (True, []))

    def test_an_area_not_looked_at_no_finding_an_error_or_a_flag_each_fails(self):
        cases = {
            "not looked at: working_capital": _run(areas={"working_capital": {"state": "not_looked"}, "debt": {"state": "cleared"}}),
            "no finding": _run(findings=[]),
            "stopped: the model's reply": _run(error="the model's reply could not be read twice in a row"),
            "1 finding(s) with a figure": _run(findings=[{"title": "Mixed", "checks": [{"status": "mixed"}]}]),
        }
        for said, run in cases.items():
            passed, failed = A.verdict(run)
            self.assertFalse(passed, said)
            self.assertTrue(any(said in x for x in failed), (said, failed))
        passed, failed = A.verdict(_run(findings=[{"title": "Words", "checks": [{"status": "ok"}], "wording": ["3.5 is not a number you saw"]}]))
        self.assertFalse(passed)
        self.assertIn("“Words”", failed[0])


class Main(unittest.TestCase):
    def test_each_book_is_run_once_its_run_kept_and_the_summary_written(self):
        import json
        import os
        import tempfile
        calls = []

        def fake(argv):
            calls.append(argv)
            if argv[0] == "findings":
                bad = "Beta" in argv[1]
                with open("findings_run.json", "w", encoding="utf-8") as fh:
                    json.dump(_run(findings=[] if bad else _run()["findings"], usage={"charged_tokens": 12345}), fh)
                open("findings_run.txt", "w", encoding="utf-8").write("summary")
            return 0

        here, real = os.getcwd(), A._run
        with tempfile.TemporaryDirectory() as tmp:
            for n in ("Project X Portfolio II.databook.Alpha.xlsx", "Project X Portfolio II.databook.Beta.xlsx", "Project X Portfolio I.databook.Gamma.xlsx"):
                Path(tmp, n).write_bytes(b"")
            os.chdir(tmp)
            A._run = fake
            try:
                self.assertEqual(A.main(["--dir", tmp, "--comments", "3"]), 0)
                summary = Path("acceptance_summary.txt").read_text(encoding="utf-8")
                kept = sorted(p.name for p in Path(tmp).glob("acceptance_*"))
            finally:
                A._run = real
                os.chdir(here)
        self.assertEqual([c[0] for c in calls], ["findings"] * 3 + ["book"])
        self.assertTrue(all("--explore" in c for c in calls[:3]) and "--buyside" in calls[3] and "--no-deck" in calls[3])
        self.assertIn("1. Project X Portfolio II.databook.Alpha.xlsx: PASS (Python's part)  findings 1, replies 9, tokens 12,345", summary)
        self.assertIn("2. Project X Portfolio II.databook.Beta.xlsx: FAIL", summary)
        self.assertIn("   no finding", summary)
        self.assertEqual(kept, [f"acceptance_{n}.{e}" for n in (1, 2, 3) for e in ("json", "txt")] + ["acceptance_summary.txt"])

    def test_only_comments_runs_the_book_twice_with_and_without_the_adviser_and_no_findings(self):
        import os
        import tempfile
        calls = []
        here, real = os.getcwd(), A._run
        with tempfile.TemporaryDirectory() as tmp:
            for n in ("Project X Portfolio II.databook.Alpha.xlsx", "Project X Portfolio II.databook.Beta.xlsx"):
                Path(tmp, n).write_bytes(b"")
            os.chdir(tmp)
            A._run = lambda argv: calls.append(argv) or 0
            try:
                self.assertEqual(A.main(["--dir", tmp, "--books", "Beta", "--only-comments", "--comments", "12", "--before"]), 0)
                summary = Path("acceptance_summary.txt").read_text(encoding="utf-8")
            finally:
                A._run = real
                os.chdir(here)
        self.assertEqual([(c[0], "--buyside" in c, c[c.index("--paragraphs") + 1]) for c in calls],
                         [("book", True, "acceptance_comments.txt"), ("book", False, "acceptance_comments_before.txt")])
        self.assertTrue(all("Beta" in c[1] and "--no-deck" in c and "12" in c for c in calls))
        self.assertNotIn("Your part", summary)
        self.assertIn("acceptance_comments_before.txt, the first 12 accounts of Project X Portfolio II.databook.Beta.xlsx with the writer as it is.", summary)


if __name__ == "__main__":
    unittest.main()
