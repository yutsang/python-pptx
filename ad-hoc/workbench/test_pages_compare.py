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

    def test_without_the_option_nothing_of_it_is_printed(self):
        _script, text, _code = self.call("pages", "wb.xlsx")
        self.assertNotIn("against the report", text)


if __name__ == "__main__":
    unittest.main(verbosity=2)
