"""The QoE and NAV pages held against the team's own report (2026-12-15): `fdd_agent.py pages DATABOOK --original REPORT.pptx`. Free, no model, no real template.

    python ad-hoc/workbench/test_pages_compare.py

What this holds: a figure is an amount or a per cent compared after unit conversion, equal within half the last written digit of the coarser, sign left out, and years,
dates and note numbers are no figures; the report's page is found by its title and a long commentary that only mentions net assets is not taken for the NAV page;
what is counted is the report's commentary, not its table and not its summary band; the output says what ours quotes of the report's figures, what it does not, what
only ours has, and the two lengths; a report in which no title names the page is answered with the titles it does have; a file that is not there is a line, not a crash;
and the command prints all of it for a run and only what is read of the report for a dry run (which asks no model).

What it cannot show: how the team's real report is laid out (the one here is built in the test), or that a figure in other words ("11.6 million") is read the way the
team wrote it.
"""
from __future__ import annotations

import contextlib
import io
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from pptx import Presentation  # noqa: E402
from pptx.util import Inches  # noqa: E402

from fdd_utils.agent import book as BK  # noqa: E402
from fdd_utils.agent import pages_compare as PC  # noqa: E402

QOE_TEXT = "2024年度正常化EBITDA为123.0万元，较2023年度的88.5万元增长，报告EBITDA为130.0万元。"
NAV_TEXT = "2025年10月31日调整后净资产为770.0万元，较管理层账面净资产减少30.0万元。"


def report(path: str, *, titles=("财务概览 - 盈利质量分析", "财务概览 - 净资产")) -> str:
    """A report: a balance sheet page whose commentary mentions net assets, then a QoE page and a NAV page (as the titles say), each with a summary band, a commentary
    box and a table."""
    prs = Presentation()
    blank = prs.slide_layouts[6]

    def box(slide, name, text, top):
        shape = slide.shapes.add_textbox(Inches(0.5), Inches(top), Inches(8), Inches(1))
        shape.name = name
        shape.text_frame.text = text
        return shape

    bs = prs.slides.add_slide(blank)
    box(bs, "projTitle", "财务概览 - 资产负债表", 0.2)
    box(bs, "textMainBullets", "■ 应收账款 - 截至2025年10月31日，应收账款为500.0万元，占净资产的比例为10.0%，较上年末增加20.0万元，主要为新增客户的应收款。", 1.5)
    for title, text in zip(titles, (QOE_TEXT, NAV_TEXT)):
        slide = prs.slides.add_slide(blank)
        box(slide, "projTitle", title, 0.2)
        box(slide, "coSummaryShape", "2025年：EBITDA 7,441；调整 4,118 (人民币千元)。", 0.9)
        box(slide, "Text-commentary", "概览", 1.3)
        box(slide, "textMainBullets", text, 1.6)
        slide.shapes.add_table(2, 2, Inches(0.5), Inches(3), Inches(4), Inches(1)).table.cell(0, 0).text = "999.0万元"
    prs.save(path)
    return path


class Figures(unittest.TestCase):
    def raws(self, text):
        return [f["raw"] for f in PC.figures(text)]

    def test_amounts_and_per_cents_are_read_and_years_dates_and_notes_are_not(self):
        self.assertEqual(self.raws("2024年度为1,155.9万元，同比减少13.3%，2025年7月31日，附注3，1-7月，CNY 11.6 million"),
                         ["1,155.9万元", "CNY 11.6 million", "13.3%"])

    def test_units_are_converted(self):
        a, b = PC.figures("1.5亿元")[0], PC.figures("15,000万元")[0]
        self.assertTrue(PC.same(a, b))
        self.assertTrue(PC.same(PC.figures("CNY 11.6 million")[0], PC.figures("1,160万元")[0]))

    def test_the_same_to_half_the_last_digit_of_the_coarser_and_not_further(self):
        self.assertTrue(PC.same(PC.figures("1,156万元")[0], PC.figures("1,155.9万元")[0]))
        self.assertFalse(PC.same(PC.figures("1,150万元")[0], PC.figures("1,155.9万元")[0]))
        self.assertFalse(PC.same(PC.figures("13.3%")[0], PC.figures("13.3万元")[0]), "a per cent is not an amount")

    def test_the_sign_is_left_out(self):
        self.assertTrue(PC.same(PC.figures("-411.8万元")[0], PC.figures("411.8万元")[0]))


class Reading(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="pc_")
        self.path = report(os.path.join(self.dir, "report.pptx"))

    def test_the_pages_are_found_by_their_titles_and_a_commentary_that_mentions_net_assets_is_not_the_nav_page(self):
        pages, _titles = PC.read_pages(self.path)
        self.assertEqual(pages["QoE"]["slides"], [2])
        self.assertEqual(pages["NAV"]["slides"], [3])

    def test_what_is_read_is_the_commentary_and_not_the_title_the_band_or_the_table(self):
        pages, _ = PC.read_pages(self.path)
        self.assertEqual(pages["QoE"]["text"], [QOE_TEXT])
        self.assertEqual(pages["NAV"]["text"], [NAV_TEXT])

    def test_a_report_with_no_title_naming_the_page_is_answered_with_the_titles_it_has(self):
        path = report(os.path.join(self.dir, "other.pptx"), titles=("Project overview", "Appendix"))
        text = "\n".join(PC.original_lines(path))
        self.assertIn("QoE: no slide of the report has a title naming it", text)
        self.assertIn("slide 2: Project overview", text)

    def test_the_slide_titles_that_matched_are_said_and_a_slide_naming_both_pages_is_read_for_both(self):
        """2026-12-15, the team's report: slide 11 came out under QoE and under NAV and the lines gave only its number, so the figures it holds (10%) counted twice and nothing
        said why. The titles of the slides that matched are in the line now."""
        path = report(os.path.join(self.dir, "both.pptx"), titles=("财务概览 - 盈利质量分析", "其他考虑事项 - 盈利质量及净资产"))
        lines = PC.original_lines(path)
        qoe = next(line for line in lines if line.startswith("QoE: slide(s)"))
        nav = next(line for line in lines if line.startswith("NAV: slide(s)"))
        self.assertIn("2: 财务概览 - 盈利质量分析", qoe)
        self.assertIn("3: 其他考虑事项 - 盈利质量及净资产", qoe, "the slide that names both pages is read for QoE")
        self.assertIn("3: 其他考虑事项 - 盈利质量及净资产", nav, "and for NAV, which is how its figures come to be counted on both sides")

    def test_a_file_that_is_not_there_is_a_line(self):
        self.assertTrue(PC.original_lines(os.path.join(self.dir, "none.pptx"))[0].startswith("ERROR"))
        self.assertTrue(PC.compare_lines(os.path.join(self.dir, "none.pptx"), {})[0].startswith("ERROR"))


class Comparing(unittest.TestCase):
    def setUp(self):
        self.path = report(os.path.join(tempfile.mkdtemp(prefix="pc_"), "report.pptx"))

    def test_the_figures_of_the_report_ours_has_and_has_not_and_the_other_way_round(self):
        ours = {"QoE": ["2024年度正常化EBITDA为123.0万元。", "2023年度的正常化EBITDA为88.5万元，利润率为24.0%。"], "NAV": ["调整后净资产为770.0万元。"]}
        text = "\n".join(PC.compare_lines(self.path, ours))
        self.assertIn("QoE against the report: ours quotes 2 of its 3 figure(s); 1 it quotes and ours does not; 1 ours quotes and it does not", text)
        self.assertIn("not in ours: 130.0万元", text)
        self.assertIn("only in ours: 24.0%", text)
        self.assertIn("NAV against the report: ours quotes 1 of its 2 figure(s)", text)
        self.assertIn("not in ours: 30.0万元", text)
        self.assertIn("COVERAGE of the report's figures on the two pages: 3 of 5 (60%)", text)
        self.assertIn("length: report", text)

    def test_a_page_of_ours_with_nothing_quotes_none_of_the_reports_figures(self):
        text = "\n".join(PC.compare_lines(self.path, {}))
        self.assertIn("ours quotes 0 of its 3 figure(s)", text)
        self.assertIn("0 of 5 (0%)", text)

    def test_the_context_of_a_missing_figure_is_the_reports_own_words(self):
        text = "\n".join(PC.compare_lines(self.path, {}))
        self.assertIn("报告EBITDA为130.0万元", text)


class TheFiguresAsAList(unittest.TestCase):
    def test_each_distinct_figure_of_the_reports_two_pages_says_whether_ours_quotes_it(self):
        path = report(os.path.join(tempfile.mkdtemp(prefix="pc_"), "report.pptx"))
        hits = PC.figure_hits(path, {"QoE": ["2024年度正常化EBITDA为123.0万元。"], "NAV": []})
        self.assertEqual(hits, [("QoE", "123.0万元", True), ("QoE", "88.5万元", False), ("QoE", "130.0万元", False),
                                ("NAV", "770.0万元", False), ("NAV", "30.0万元", False)])


class TheCommand(unittest.TestCase):
    def setUp(self):
        self.path = report(os.path.join(tempfile.mkdtemp(prefix="pc_"), "report.pptx"))

    def call(self, *argv):
        import fdd_agent
        from test_nav_qoe_write import Script, ThePagesAlone, nav_claims, qoe_claims
        script = Script(lambda c: qoe_claims(c), nav_claims)
        work = ThePagesAlone.work_with(self, script)
        out = io.StringIO()
        with mock.patch.object(BK, "open_book", return_value=work), contextlib.redirect_stdout(out):
            code = fdd_agent.main(list(argv))
        return script, out.getvalue(), code

    def test_a_run_prints_the_pages_and_then_the_comparison(self):
        script, text, code = self.call("pages", "wb.xlsx", "--original", self.path)
        self.assertEqual(code, 0, text)
        self.assertIn("QoE against the report: ours quotes 2 of its 3 figure(s)", text)
        self.assertIn("COVERAGE of the report's figures", text)
        self.assertEqual(sorted(set(script.asked)), ["__NAV__", "__QoE__"])

    def test_a_dry_run_prints_only_what_is_read_of_the_report_and_asks_no_model(self):
        script, text, code = self.call("pages", "wb.xlsx", "--original", self.path, "--dry-run")
        self.assertEqual(script.asked, [])
        self.assertIn("QoE: slide(s) 2", text)
        self.assertIn("NAV: slide(s) 3", text)
        self.assertNotIn("COVERAGE", text)
        self.assertEqual(code, 0, text)

    def test_runs_writes_the_pages_that_many_times_and_says_how_often_each_figure_of_the_report_is_quoted(self):
        """2026-12-15: the same book gave 12, 12 and 10 of the report's 12 reachable figures on three runs of one version, so one run says little about a change to the brief."""
        script, text, code = self.call("pages", "wb.xlsx", "--original", self.path, "--runs", "3")
        self.assertEqual(code, 0, text)
        for n in (1, 2, 3):
            self.assertIn(f"run {n} of 3:", text)
        self.assertGreaterEqual(script.asked.count("__QoE__"), 3, "the pages are asked about in each run")
        self.assertIn("3 runs: QoE", text)
        self.assertIn("3 of 3: ", text)
        self.assertRegex(text, r"3 of 3: .*123\.0万元 \(QoE\)")
        self.assertRegex(text, r"0 of 3: .*130\.0万元 \(QoE\)", "the report's figure ours never writes is counted as none")
        self.assertEqual(text.count("the report: "), 0, "the report's own paragraphs are not printed once a run: only the count against them")

    def test_one_run_prints_as_it_did_and_runs_does_not_apply_to_a_dry_run(self):
        _script, text, _code = self.call("pages", "wb.xlsx", "--original", self.path)
        self.assertNotIn("run 1 of", text)
        script, text, _code = self.call("pages", "wb.xlsx", "--original", self.path, "--runs", "3", "--dry-run")
        self.assertEqual(script.asked, [])
        self.assertNotIn("run 1 of", text)

    def test_without_the_option_nothing_of_it_is_printed(self):
        _script, text, _code = self.call("pages", "wb.xlsx")
        self.assertNotIn("against the report", text)


class TheFolder(unittest.TestCase):
    """2026-12-15: the team's report is in the databook's folder (`nav_qoe/`), so `pages nav_qoe` finds it, holds the pages against it and leaves the whole result in the
    folder, where a person or a reviewer reading by path opens it. Nothing to name."""

    def folder_with(self, *names):
        folder = tempfile.mkdtemp(prefix="pcf_")
        for name in names:
            path = os.path.join(folder, name)
            if name.startswith("report") and name.endswith(".pptx"):
                report(path)
            else:
                Path(path).write_bytes(b"x")
        return folder

    def call(self, folder, *extra):
        import fdd_agent
        from test_nav_qoe_write import Script, ThePagesAlone, nav_claims, qoe_claims
        script = Script(lambda c: qoe_claims(c), nav_claims)
        work = ThePagesAlone.work_with(self, script)
        out = io.StringIO()
        with mock.patch.object(BK, "open_book", return_value=work) as opened, contextlib.redirect_stdout(out):
            code = fdd_agent.main(["pages", folder, *extra])
        return opened, script, out.getvalue(), code

    def test_the_report_in_the_folder_is_found_and_the_result_is_left_in_the_folder(self):
        folder = self.folder_with("Databook.xlsx", "report.pptx")
        opened, script, text, code = self.call(folder)
        self.assertEqual(opened.call_args.args[0], os.path.join(folder, "Databook.xlsx"))
        self.assertIn("original report: ", text)
        self.assertIn("QoE against the report: ours quotes 2 of its 3 figure(s)", text)
        self.assertEqual(code, 0, text)
        result = os.path.join(folder, "fdd_pages_result.txt")
        with open(result, encoding="utf-8") as fh:
            written = fh.read()
        self.assertIn("QoE against the report", written)
        self.assertIn("123.0万元", written)
        self.assertIn(result, text, "and the run says where it is")

    def test_a_dry_run_shows_what_was_found_and_read_and_asks_no_model(self):
        folder = self.folder_with("Databook.xlsx", "report.pptx")
        _opened, script, text, code = self.call(folder, "--dry-run")
        self.assertEqual(script.asked, [])
        self.assertIn("QoE: slide(s) 2", text)
        self.assertEqual(code, 0, text)

    def test_what_this_tool_wrote_into_the_folder_is_not_taken_for_the_report(self):
        folder = self.folder_with("Databook.xlsx", "report.pptx", "fdd_pages_check_DRAFT-BLOCKED.pptx")
        _opened, _script, text, _code = self.call(folder)
        self.assertIn("original report: " + os.path.join(folder, "report.pptx"), text)

    def test_a_deck_the_app_or_this_tool_made_is_not_taken_for_the_report(self):
        """The first real folder held the report and a deck the app had made (Weave_agent_20261214_212644_DRAFT-BLOCKED.pptx): two .pptx, no report chosen."""
        folder = self.folder_with("Databook.xlsx", "report.pptx", "Client_agent_20261214_212644_DRAFT-BLOCKED.pptx", "Client_20261214_090000.pptx",
                                  "Other_REVIEW.pptx", "Sidecar.pptx", "Sidecar.pptx.delivery.json")
        _opened, _script, text, _code = self.call(folder)
        self.assertIn("original report: " + os.path.join(folder, "report.pptx"), text)

    def test_a_write_to_the_result_after_it_is_closed_goes_on_to_the_screen_and_does_not_raise(self):
        """colorama writes a reset to the stream it wrapped when the process ends, which was ours by then: 'ValueError: I/O operation on closed file' (Windows, 2026-12-15)."""
        import fdd_agent
        screen = io.StringIO()
        tee = fdd_agent._Tee(screen, os.path.join(tempfile.mkdtemp(prefix="pct_"), "r.txt"))
        tee.write("a")
        tee.close()
        tee.write("b")
        tee.flush()
        self.assertEqual(screen.getvalue(), "ab")

    def test_several_pptx_are_listed_and_none_is_chosen(self):
        folder = self.folder_with("Databook.xlsx", "report.pptx", "report_old.pptx")
        _opened, _script, text, code = self.call(folder)
        self.assertIn("2 .pptx files", text)
        self.assertNotIn("against the report", text)
        self.assertEqual(code, 0, "the pages are still written")

    def test_no_pptx_says_so_and_the_pages_are_written_without_a_comparison(self):
        folder = self.folder_with("Databook.xlsx")
        _opened, _script, text, code = self.call(folder)
        self.assertIn("no .pptx in", text)
        self.assertNotIn("against the report", text)
        self.assertTrue(os.path.exists(os.path.join(folder, "fdd_pages_result.txt")))

    def test_a_named_report_wins_over_the_folders(self):
        folder = self.folder_with("Databook.xlsx", "report.pptx", "report_old.pptx")
        other = report(os.path.join(tempfile.mkdtemp(prefix="pco_"), "named.pptx"))
        _opened, _script, text, _code = self.call(folder, "--original", other)
        self.assertIn("QoE against the report", text)
        self.assertNotIn("2 .pptx files", text)

    def test_a_databook_that_is_a_file_leaves_no_result_file_behind(self):
        _opened, _script, text, _code = self.call(os.path.join(self.folder_with("Databook.xlsx"), "Databook.xlsx"))
        self.assertNotIn("all of this is also in", text)

    @unittest.skipUnless((ROOT / "fdd_utils" / "template.pptx").exists(), "the real template is not in the repo; the deck is exported with it")
    def test_the_deck_of_the_pages_goes_into_the_folder_too(self):
        folder = self.folder_with("Databook.xlsx", "report.pptx")
        _opened, _script, text, code = self.call(folder, "--deck")
        self.assertEqual(code, 0, text)
        decks = [f for f in os.listdir(folder) if f.startswith("fdd_pages_check") and f.endswith(".pptx")]
        self.assertEqual(len(decks), 1, os.listdir(folder))
        self.assertIn("QoE against the report", text)


if __name__ == "__main__":
    unittest.main(verbosity=2)
