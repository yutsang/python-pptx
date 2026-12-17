"""The QoE and NAV pages of the deck (2026-12-14, agent.nav_qoe, the first end-to-end slice): drawn from the bridge tables, added to the saved deck, reported
to the delivery, and absent unless both switches are on. Free, no model. The template is built here (the real one is not in the repo), the workbooks too.

    python ad-hoc/workbench/test_nav_qoe_pages.py

What this holds: every cell of a page is a cell of the databook (the figures as Excel shows them: 1,234 / (1,234) / - / 32.5%); rows the sheet hides are not drawn
and are listed; the order of the pages is data; a template that lacks a shape leaves the deck as it was; with the flag off or the box unticked nothing runs, nothing
is said and the deck is the same file; a table that is not found, found twice or not drawable is a finding and never an exception; the box is kept with the
session; and, where the real template is present, a scripted run of a book with the box ticked ends with the two pages after the others.

What it cannot show: how the pages look in real PowerPoint (a pass here is python-pptx reading its own file), or that the company's template has the
same five shapes on its first slide (the delivery says so in a finding when it has not).
"""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from pptx import Presentation  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

from fdd_utils import delivery as D  # noqa: E402
from fdd_utils.agent import flag as F  # noqa: E402
from fdd_utils.agent import nav_qoe as NQ  # noqa: E402
from fdd_utils.pptx import bridge_slides as BS  # noqa: E402
from fdd_utils.workbook import bridges as B  # noqa: E402
from test_bridges import build  # noqa: E402

TEMPLATE = ROOT / "fdd_utils" / "template.pptx"


def make_template(path: str, drop: str = "", bullets: bool = False) -> str:
    """A first slide with the five shapes the pages are cloned from, named as the real template names them, on a layout that has placeholders of its own. `bullets`: the
    commentary box's paragraph carries the square bullet the company's template gives it (Wingdings \"§\" in its own pPr); the local template has none."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    for placeholder in list(slide.shapes):
        placeholder._element.getparent().remove(placeholder._element)
    boxes = (("projTitle", 0.54, 0.48, 9.76, 0.78), ("coSummaryShape", 0.54, 0.92, 9.76, 0.55), ("Text-commentary", 5.52, 1.71, 4.78, 0.28),
             ("textMainBullets", 5.52, 1.99, 4.78, 4.6))
    for name, left, top, width, height in boxes:
        if name == drop:
            continue
        box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        box.name = name
        if name == "textMainBullets":
            # as the real template has it (read off fdd_utils/template.pptx, 2026-12-15): no run at all, only the paragraph's end mark at 2.17 pt. A fixture with a 10 pt run
            # in it hid that the commentary of a page came out with no size of its own, so at the default 18 pt where every other page's is 9
            end = box.text_frame.paragraphs[0]._p.get_or_add_endParaRPr()
            end.set("sz", "217")
            if bullets:
                from pptx.oxml import parse_xml
                ns = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
                pPr = box.text_frame.paragraphs[0]._p.get_or_add_pPr()
                pPr.set("marL", "171450")
                pPr.set("indent", "-171450")
                pPr.append(parse_xml(f'<a:buFont {ns} typeface="Wingdings" pitchFamily="2" charset="2"/>'))
                pPr.append(parse_xml(f'<a:buChar {ns} char="&#167;"/>'))
            continue
        run = box.text_frame.paragraphs[0].add_run()
        run.text = f"template {name}"
        run.font.size = Pt(2) if name == "coSummaryShape" else Pt(10)
    if drop != "Table Placeholder":
        table = slide.shapes.add_table(3, 2, Inches(0.54), Inches(1.71), Inches(4.78), Inches(4.88))
        table.name = "Table Placeholder"
    prs.save(path)
    return path


def tmp() -> str:
    return tempfile.mkdtemp(prefix="nqp_")


def table_of(slide):
    return next(s.table for s in slide.shapes if getattr(s, "has_table", False))


def rows_of(table):
    return [[table.cell(r, c).text for c in range(len(table.columns))] for r in range(len(table.rows))]


def texts_of(slide):
    return {s.name: s.text_frame.text for s in slide.shapes if getattr(s, "has_text_frame", False)}


class Cells(unittest.TestCase):
    def row(self, values, formats=None, texts=None, kind="line"):
        return B.BridgeRow(5, "label", "", values, {}, formats or {}, texts or {}, [], kind, False)

    def test_a_figure_is_shown_as_the_sheet_shows_it(self):
        row = self.row({"D": 1234.4, "E": -1234.6, "F": 0.0, "G": 0.4, "H": None, "I": -0.116})
        self.assertEqual([BS.format_value(row, c) for c in "DEFGHI"], ["1,234", "(1,235)", "-", "0", "", "(0)"],
                         "a zero is a dash, a figure that rounds to zero is what the sheet's format shows: the team's page has (0) for -0.116")

    def test_a_percent_format_is_shown_as_a_percent_and_not_a_figure(self):
        row = self.row({"D": 0.325}, formats={"D": "0.0%"})
        self.assertEqual(BS.format_value(row, "D"), "32.5%")

    def test_a_cell_that_holds_text_shows_the_text(self):
        row = self.row({"D": None}, texts={"D": "[ - ]"})
        self.assertEqual(BS.format_value(row, "D"), "[ - ]")

    def test_blank_and_check_rows_are_not_drawn_and_a_hidden_row_is_drawn_only_when_a_total_adds_it(self):
        """The fixture's hidden row 8 is in the sum of the adjusted total (=SUM(D4:D8)): a table without it does not foot, so it is drawn (the team's NAV draws its hidden
        (5) for the same reason, a deck with the pages, 2026-12-15). A hidden row no total reads stays out, and so does one under the "other considerations" heading."""
        bridge = B.read_bridge(build(os.path.join(tmp(), "b.xlsx")), "Tab C", "QoE")
        labels = [r.label for r in BS.display_rows(bridge)]
        self.assertIn("Detail kept out of the table", labels)
        self.assertNotIn("CHECK", labels)
        self.assertIn("Reported EBITDA", labels)
        lone = B.BridgeRow(40, "Hidden and in no total", "", {c: 7.0 for c in bridge.value_cols}, {}, {}, {}, [], "line", True)
        under = B.BridgeRow(41, "Hidden under the heading", "", {c: 7.0 for c in bridge.value_cols}, {}, {}, {}, [], "line", True)
        bridge.rows = list(bridge.rows) + [lone, under]
        self.assertNotIn("Hidden and in no total", [r.label for r in BS.display_rows(bridge)])
        self.assertEqual(BS.hidden_rows_the_totals_add(bridge), {8})

    def test_the_databooks_own_header_row_is_not_drawn_under_the_pages_header(self):
        """A databook that puts its unit and period labels in a row of the table (a label, "注释", the periods as text) had that row drawn as the table's first line, under
        the header the page draws from the same cells: the header twice (photos of a deck with the pages, 2026-12-15). A text cell that is not a period label stays."""
        bridge = B.read_bridge(build(os.path.join(tmp(), "b.xlsx")), "Tab C", "QoE")
        header = B.BridgeRow(3, "CNY'000", "Note", {c: None for c in bridge.value_cols}, {}, {}, dict(bridge.periods), [], "line", False)
        kept_text = B.BridgeRow(4, "Lease incentive", "5", {c: None for c in bridge.value_cols}, {}, {}, {c: "[ - ]" for c in bridge.value_cols}, [], "line", False)
        before = BS.display_rows(bridge)
        bridge.rows = [header, kept_text] + list(bridge.rows)
        after = BS.display_rows(bridge)
        self.assertNotIn(header, after)
        self.assertIn(kept_text, after)
        self.assertEqual(len(after), len(before) + 1)
        self.assertIn(header, bridge.visible_rows(), "only the page's own drawing leaves it out; what the contract reads is unchanged")

    def test_a_row_worked_out_from_the_rows_above_is_a_total_like_a_sum(self):
        bridge = B.read_bridge(build(os.path.join(tmp(), "b.xlsx")), "Tab C", "QoE")
        kinds = {r.label: r.kind for r in bridge.rows}
        self.assertEqual(kinds["Normalised EBITDA"], "subtotal", "=D9+D11 is made of its own sheet's cells only")
        self.assertEqual(kinds["Reported EBITDA"], "line", "=Financials!F100 is a link, not a total")
        self.assertEqual(kinds["Non-recurring revenue"], "line", "a typed-in figure")


class Drawing(unittest.TestCase):
    def setUp(self):
        self.dir = tmp()
        self.template = make_template(os.path.join(self.dir, "template.pptx"))
        self.deck = os.path.join(self.dir, "deck.pptx")
        shutil.copy(self.template, self.deck)
        self.located = B.locate(build(os.path.join(self.dir, "book.xlsx")))

    def add(self, **kw):
        return BS.append_bridge_slides(self.deck, self.template, self.located.bridges, **kw)

    def test_two_pages_follow_the_deck_in_order_and_every_cell_is_the_databooks(self):
        added = self.add(language="english", project_name="Demo")
        self.assertEqual([(a["kind"], a["slide"]) for a in added], [("QoE", 2), ("NAV", 3)])
        prs = Presentation(self.deck)
        self.assertEqual(len(prs.slides), 3)
        qoe = rows_of(table_of(prs.slides[1]))
        self.assertEqual(qoe[0][0], "Quality of earnings", "the navy band is the databook's own title row")
        self.assertEqual(qoe[1][1:], ["Note", "FY1", "FY2", "YTD"], "the header row under it")
        by_label = {r[0].strip(): r for r in qoe[2:]}
        self.assertEqual(by_label["Reported EBITDA"][2:], ["1,000", "1,200", "700"])
        self.assertEqual(by_label["Impairment of receivables"][1:], ["1", "(40)", "10", "5"])
        self.assertEqual(by_label["Normalised EBITDA"][2:], ["950", "1,175", "685"])
        nav = rows_of(table_of(prs.slides[2]))
        self.assertEqual(nav[1][1:], ["Note", "Latest balance sheet date"])
        self.assertEqual({r[0].strip(): r[2] for r in nav[2:]}["Illustratively adjusted net assets"], "7,600")

    def cell_of(self, slide, label):
        table = table_of(slide)
        r = next(r for r in range(len(table.rows)) if table.cell(r, 0).text.strip() == label)
        return table, r

    def test_the_table_is_drawn_as_the_teams_pages_draw_it(self):
        """A navy band with the table's own title merged across the columns, one blue header row (the note column named as the databook names it), a total in bold on grey, a
        line indented, a note number white on a blue square, a per cent row blue and italic (a deck of the team's, 2026-12-15)."""
        from pptx.dml.color import RGBColor
        self.add(language="english")
        table = table_of(Presentation(self.deck).slides[1])
        self.assertTrue(table.cell(0, 0).is_merge_origin)
        self.assertEqual(table.cell(0, 0).text, "Quality of earnings")
        self.assertEqual(table.cell(0, 0).fill.fore_color.rgb, RGBColor(*BS.DARK_BLUE))
        self.assertEqual({table.cell(1, c).fill.fore_color.rgb for c in range(len(table.columns))}, {RGBColor(*BS.HEADER_BLUE)}, "one blue header row")
        _t, total = self.cell_of(Presentation(self.deck).slides[1], "Illustratively adjusted EBITDA")
        for c in range(len(table.columns)):
            self.assertEqual(table.cell(total, c).fill.fore_color.rgb, RGBColor(*BS.GREY_TOTAL), "the databook fills the whole row")
        self.assertTrue(table.cell(total, 0).text_frame.paragraphs[0].runs[0].font.bold)
        _t, line = self.cell_of(Presentation(self.deck).slides[1], "Impairment of receivables")
        self.assertGreater(table.cell(line, 0).margin_left, table.cell(total, 0).margin_left, "indent is the cell's margin")
        note = table.cell(line, 1)
        self.assertEqual((note.text, note.fill.fore_color.rgb, note.text_frame.paragraphs[0].runs[0].font.color.rgb), ("1", RGBColor(*BS.NOTE_BLUE), RGBColor(255, 255, 255)))
        _t, italic = self.cell_of(Presentation(self.deck).slides[1], "Non-recurring revenue")
        run = table.cell(italic, 0).text_frame.paragraphs[0].runs[0]
        self.assertEqual((run.font.italic, run.font.color.rgb), (True, RGBColor(*BS.PERCENT_BLUE)), "the databook's italic blue font")

    def test_a_databook_with_no_formatting_is_drawn_by_what_its_rows_are(self):
        """No bold, italic, indent or fill anywhere: a heading is bold with no fill (the team's headings have none), a total of lines is bold on grey, a line under a heading is
        indented."""
        from pptx.dml.color import RGBColor
        for bridge in self.located.bridges.values():
            for row in bridge.rows:
                row.style = {}
        self.add(language="english")
        table = table_of(Presentation(self.deck).slides[1])
        _t, heading = self.cell_of(Presentation(self.deck).slides[1], "Illustrative accounting adjustments")
        self.assertTrue(table.cell(heading, 0).text_frame.paragraphs[0].runs[0].font.bold)
        self.assertEqual(table.cell(heading, 0).fill.fore_color.rgb, RGBColor(255, 255, 255), "a heading has no fill")
        _t, total = self.cell_of(Presentation(self.deck).slides[1], "Normalised EBITDA")
        self.assertEqual(table.cell(total, 0).fill.fore_color.rgb, RGBColor(*BS.GREY_TOTAL))

    def test_the_hidden_row_a_total_adds_is_drawn_and_said_and_one_no_total_adds_is_only_said(self):
        added = self.add(language="english")
        self.assertEqual(added[0]["hidden_drawn"], ["Detail kept out of the table"])
        self.assertEqual(added[0]["hidden_with_figures"], [])
        self.assertEqual(added[1]["hidden_drawn"], [])
        by_label = {r[0].strip(): r for r in rows_of(table_of(Presentation(self.deck).slides[1]))}
        self.assertEqual(by_label["Detail kept out of the table"][2:], ["(60)", "30", "5"], "the row is on the page with its own figures")
        lone = B.BridgeRow(40, "Hidden and in no total", "", {c: 7.0 for c in self.located.bridges["QoE"].value_cols}, {}, {}, {}, [], "line", True)
        self.located.bridges["QoE"].rows.append(lone)
        shutil.copy(self.template, self.deck)
        added = self.add(language="english")
        self.assertEqual(added[0]["hidden_with_figures"], ["Hidden and in no total"])
        flat = [cell for row in rows_of(table_of(Presentation(self.deck).slides[1])) for cell in row]
        self.assertFalse(any("Hidden and in no total" in cell for cell in flat))

    def test_the_title_the_band_and_the_commentary_say_what_the_page_is_and_that_there_is_no_commentary_yet(self):
        added = self.add(language="english", project_name="Demo")
        slide = Presentation(self.deck).slides[1]
        shapes = texts_of(slide)
        self.assertEqual(shapes["projTitle"], "Quality of Earnings")
        self.assertEqual(shapes["Text-commentary"], "Quality of earnings overview")
        self.assertIn("not been generated", shapes["textMainBullets"])
        self.assertTrue(added[0]["commentary_pending"])
        self.assertIn("Reported EBITDA 700", shapes["coSummaryShape"], "the last period, the first figure row, as the cells have it")
        names = [s.name for s in slide.shapes]
        self.assertEqual(names.count("BridgeTable"), 1)
        self.assertNotIn("Table Placeholder", names)

    def test_the_band_is_sized_and_not_left_at_the_templates_two_points(self):
        self.add(language="english")
        band = next(s for s in Presentation(self.deck).slides[1].shapes if s.name == "coSummaryShape")
        sizes = [r.font.size.pt for p in band.text_frame.paragraphs for r in p.runs]
        self.assertTrue(sizes and min(sizes) >= 6, sizes)

    def test_a_chinese_deck_is_titled_as_the_teams_pages_are(self):
        self.add(language="chinese", project_name="Demo")
        shapes = texts_of(Presentation(self.deck).slides[1])
        self.assertEqual(shapes["projTitle"], "盈利质量分析", "as the team's own page is titled: the name, no 财务概览 - and no entity")
        self.assertEqual(shapes["Text-commentary"], "盈利质量分析")
        self.assertIn("尚未生成", shapes["textMainBullets"])

    def test_the_title_is_the_name_whatever_the_project_name_is(self):
        """The title was `财务概览 - 净资产（甲项目）`; a databook's file name as the entity wrapped the 32 pt title to two lines over the summary band (photos of a deck with the
        pages, 2026-12-15). The team's own pages are titled with the name alone, and so is this one: it cannot wrap."""
        for entity in ("甲" * 80, "甲" * 12, None):
            shutil.copy(self.template, self.deck)
            self.add(language="chinese", project_name=entity)
            slides = Presentation(self.deck).slides
            self.assertEqual(texts_of(slides[1])["projTitle"], "盈利质量分析")
            self.assertEqual(texts_of(slides[2])["projTitle"], "净资产")

    def test_the_commentary_is_black_and_not_bold_whatever_the_templates_default_text_is(self):
        """The template's commentary box has no run, so a run put into it takes the theme's default text colour, and on the company's template that is white: the
        sentences were on the page and could not be read (photos of a deck with the pages, 2026-12-15). The local template's default is black, so the colour has
        to be read off the run and not off a render."""
        self.add(language="chinese", commentary={"QoE": ["第一句。", "第二句。", "第三句。", "第四句。"]})      # three make the band, the fourth is in the box
        slides = Presentation(self.deck).slides
        for index in (1, 2):                                          # QoE with its sentences, NAV with the placeholder line
            box = next(s for s in slides[index].shapes if s.name == "textMainBullets")
            runs = [r for p in box.text_frame.paragraphs for r in p.runs]
            self.assertTrue(runs)
            for run in runs:
                self.assertEqual(str(run.font.color.rgb), "000000")
                self.assertIn(run.font.bold, (True, False), "a run is bold because the page made it a heading or an item name, never because the template's default is")
            sentence = next(p for p in box.text_frame.paragraphs if p.text == "第四句。") if index == 1 else None
            if sentence is not None:
                self.assertIs(sentence.runs[0].font.bold, False, "a sentence of the model is not bold")

    def test_no_cell_of_a_table_holds_an_empty_run(self):
        """PowerPoint does not measure a run with an empty <a:t/> and grows the row to the theme's size. A third of the cells are empty (the note column, the figures of a
        heading row) and the real 23-row QoE table came out 5.3 in tall, 0.4 in more than the 4.88 in it was given, over the footer (photos of a deck with the pages,
        2026-12-15). A cell with nothing to say holds one space, the way the generator's cells do."""
        self.add(language="english", commentary={"QoE": ["A.", "B."]})
        for slide in list(Presentation(self.deck).slides)[1:]:
            table = table_of(slide)
            for r in range(len(table.rows)):
                for c in range(len(table.columns)):
                    if table.cell(r, c).is_spanned:                  # the cells the title band is merged over
                        continue
                    runs = [run for p in table.cell(r, c).text_frame.paragraphs for run in p.runs]
                    self.assertTrue(runs and all(run.text for run in runs), (r, c))

    def test_the_order_is_data(self):
        added = self.add(language="english", order=("NAV", "QoE"))
        self.assertEqual([a["kind"] for a in added], ["NAV", "QoE"])
        self.assertEqual(texts_of(Presentation(self.deck).slides[1])["projTitle"], "Net Assets")

    def test_a_kind_that_was_not_found_is_skipped_and_one_found_is_still_drawn(self):
        only = {"NAV": self.located.bridges["NAV"]}
        added = BS.append_bridge_slides(self.deck, self.template, only, language="english")
        self.assertEqual([a["kind"] for a in added], ["NAV"])
        self.assertEqual(len(Presentation(self.deck).slides), 2)

    def test_the_commentary_is_set_at_the_size_and_font_of_every_other_page(self):
        """The real template's commentary box has no run, so the text of a page had no size and came out at the default 18 pt (seen in a render, 2026-12-15)."""
        self.add(language="chinese", commentary={"QoE": ["第一句。", "第二句。", "第三句。"]})
        slides = Presentation(self.deck).slides
        for index in (1, 2):                                         # QoE with its sentences (the first is the band's), NAV with the placeholder line; both with the schedule under it
            box = next(s for s in slides[index].shapes if s.name == "textMainBullets")
            paragraphs = [p for p in box.text_frame.paragraphs if p.runs]
            self.assertGreater(len(paragraphs), 2 if index == 1 else 1)
            for paragraph in paragraphs:
                for run in paragraph.runs:
                    self.assertEqual((run.font.size.pt if run.font.size else None, run.font.name), (9.0, "Arial"))
                self.assertIsNotNone(paragraph.space_after)

    def test_commentary_that_is_given_replaces_the_placeholder_line_and_its_first_three_sentences_are_the_band(self):
        """The band under the title is the headline: the team's pages put a short paragraph there and only the items under the table. The first BAND_SENTENCES verified sentences
        are the band and are not said again in the box (until 2026-12-15 evening only the first was, and the box held four more that said again what the table's ratios say). No sentence
        leaves the band as the figures of the table (a strip of the first figures read as nothing and picked lines by position, a deck with the pages, 2026-12-15)."""
        added = self.add(language="english", commentary={"QoE": ["First sentence.", "Second sentence.", "Third sentence.", "Fourth sentence.", "Fifth sentence."], "NAV": ["Only sentence."]})
        slides = Presentation(self.deck).slides
        qoe, nav = texts_of(slides[1]), texts_of(slides[2])
        self.assertEqual(BS.BAND_SENTENCES, 3)
        self.assertEqual(qoe["coSummaryShape"], "First sentence. Second sentence. Third sentence.")
        self.assertTrue(qoe["textMainBullets"].startswith("Fourth sentence.\nFifth sentence.\n"), "what is left of the model's sentences first, the schedule under them")
        self.assertNotIn("First sentence.", qoe["textMainBullets"])
        self.assertEqual(nav["coSummaryShape"], "Only sentence.", "one sentence is the whole band")
        self.assertNotIn("Only sentence.", nav["textMainBullets"], "the box holds the schedule alone")
        self.assertNotIn("not been generated", nav["textMainBullets"], "a page with a sentence has no placeholder line")
        self.assertFalse(added[0]["commentary_pending"])
        self.assertFalse(added[1]["commentary_pending"])
        shutil.copy(self.template, self.deck)
        added = self.add(language="english")
        self.assertTrue(all(a["commentary_pending"] for a in added))
        self.assertIn("Adjusted net assets", texts_of(Presentation(self.deck).slides[2])["coSummaryShape"].replace("Illustratively a", "A"), "no sentence: the band keeps the figures")

    def test_no_bridge_no_page_and_the_deck_is_not_saved(self):
        before = Path(self.deck).read_bytes()
        self.assertEqual(BS.append_bridge_slides(self.deck, self.template, {}, language="english"), [])
        self.assertEqual(Path(self.deck).read_bytes(), before)

    def test_a_template_without_one_of_the_five_shapes_raises_and_leaves_the_deck_as_it_was(self):
        for missing in BS.SOURCE_SHAPES:
            with self.subTest(missing=missing):
                template = make_template(os.path.join(self.dir, f"no_{missing.replace(' ', '_')}.pptx"), drop=missing)
                before = Path(self.deck).read_bytes()
                with self.assertRaises(ValueError) as caught:
                    BS.append_bridge_slides(self.deck, template, self.located.bridges, language="english")
                self.assertIn(missing, str(caught.exception))
                self.assertEqual(Path(self.deck).read_bytes(), before)

    def test_a_long_table_is_drawn_and_said_to_be_long(self):
        bridge = self.located.bridges["QoE"]
        extra = [B.BridgeRow(100 + i, f"Extra {i}", "", {"D": float(i)}, {}, {}, {}, [], "line", False) for i in range(40)]
        long_bridge = B.Bridge(**{**bridge.__dict__, "rows": list(bridge.rows) + extra})
        added = BS.append_bridge_slides(self.deck, self.template, {"QoE": long_bridge}, language="english")
        self.assertTrue(added[0]["too_many_rows"])
        self.assertGreater(added[0]["rows"], BS.MAX_ROWS_ON_A_PAGE)

    def paragraphs(self, index=1):
        box = next(s for s in Presentation(self.deck).slides[index].shapes if s.name == "textMainBullets")
        return box.text_frame.paragraphs

    def test_the_schedule_lists_every_item_under_its_heading_and_keeps_the_databooks_figures_as_data(self):
        """2026-12-15, "内文也远远不够": the team's right panel is a heading, then 1. name: ..., 2. ...; the page had only the model's two or three sentences. The schedule is
        written from the cells (no sentence of a model in it), so every figure it holds is a figure of the table as the table shows it. 2026-12-17: it holds them as data (the
        comparison with a writer's sentence reads them); the box does not draw them (test_the_box_says_why_and_not_the_figures_of_the_table)."""
        schedule = BS.item_schedule(self.located.bridges["QoE"], "english")
        self.assertEqual([(p["type"], p["lead"]) for p in schedule],
                         [("heading", "Illustrative accounting adjustments"), ("item", "Impairment of receivables"),
                          ("item", "Cut-off accruals"), ("heading", "Normalisation adjustments"), ("item", "Non-recurring revenue")])
        self.assertEqual([p["no"] for p in schedule if p["type"] == "item"], ["1", "2", "3"])
        self.assertEqual([p["text"] for p in schedule if p["type"] == "item"], ["FY1: (40); FY2: 10; YTD: 5", "FY1: (50); FY2: 20; YTD: 5", "FY1: (25); YTD: 10"],
                         "a zero period is left out; a figure is shown as the cell shows it")

    def test_the_schedule_is_written_into_the_box_bold_lead_in_hanging_indent_and_the_sentences_above_it(self):
        self.add(language="english", commentary={"QoE": ["Headline.", "Second.", "Third.", "A sentence of the model."]})
        paragraphs = self.paragraphs(1)
        self.assertEqual(paragraphs[0].text, "A sentence of the model.")
        heading = next(p for p in paragraphs if p.text == "Illustrative accounting adjustments")
        self.assertTrue(heading.runs[0].font.bold)
        item = next(p for p in paragraphs if p.text.startswith("1. Impairment of receivables"))
        self.assertEqual(item.text, "1. Impairment of receivables: (to be added: why it was adjusted, how it was treated and its effect)")
        self.assertTrue(item.runs[0].font.bold, "the number and the name are bold")
        self.assertFalse(item.runs[1].font.bold, "what follows the name is not")
        pPr = item._p.pPr
        self.assertEqual((pPr.get("marL"), pPr.get("indent")), (str(int(Inches(0.2))), str(int(-Inches(0.2)))), "a wrapped line hangs under the name")
        for paragraph in paragraphs:
            for run in paragraph.runs:
                self.assertEqual((run.font.size.pt, run.font.name, str(run.font.color.rgb)), (9.0, "Arial", "000000"))

    def test_the_lines_under_other_considerations_are_listed_with_or_without_a_note_number_and_no_line_says_they_are_not_in_the_total(self):
        schedule = BS.item_schedule(self.located.bridges["NAV"], "english")
        types = [p["type"] for p in schedule]
        self.assertEqual(types[-2:], ["heading", "item"])
        self.assertEqual((schedule[-1]["lead"], schedule[-1]["no"], schedule[-1]["text"]), ("Property valuation premium", "", "500"), "one period: the header says which")
        chinese = BS.item_schedule(self.located.bridges["NAV"], "chinese")
        for part in schedule + chinese:
            self.assertNotIn("not included", part["text"])
            self.assertNotIn("不计入上述合计", part["text"], "the team's page does not say it (2026-12-17)")
        self.assertNotIn("note", types[-3:], "no italic line under the heading of the other considerations")

    def test_a_chinese_amount_is_in_wan_yuan_from_the_tables_unit_and_a_text_cell_is_quoted(self):
        bridge = self.located.bridges["QoE"]
        bridge.unit = "人民币千元"
        by_label = {r.label: r for r in bridge.rows}
        self.assertEqual(BS._item_text(by_label["Impairment of receivables"], bridge, "chinese"), "FY1为-4万元，FY2为1万元，YTD为5,000元", "-40千元 = -4万元; 5千元 is below ten thousand yuan")
        by_label["Cut-off accruals"].values = {c: None for c in bridge.value_cols}
        by_label["Cut-off accruals"].texts = {"D": "[ - ]"}
        self.assertEqual(BS._item_text(by_label["Cut-off accruals"], bridge, "chinese"), "表中为“[ - ]”")
        self.assertEqual(BS._item_text(by_label["Cut-off accruals"], bridge, "english"), "the table has '[ - ]'")

    def test_a_line_the_item_adds_up_from_follows_it_as_a_child(self):
        """Taxes were listed twice in 5 of 5 runs when the writer did the list (690b9f4): the sheet's own formulas say which line is a part of which."""
        bridge = self.located.bridges["QoE"]
        by_label = {r.label: r for r in bridge.rows}
        item, child = by_label["Illustratively adjusted EBITDA"], by_label["Cut-off accruals"]
        item.note, child.note = "9", ""
        item.kind = "subtotal"
        schedule = BS.item_schedule(bridge, "english")
        names = [(p["type"], p["lead"]) for p in schedule]
        self.assertIn(("item", "Illustratively adjusted EBITDA"), names)
        self.assertNotIn(("child", "Cut-off accruals"), names, "a line with no reason of its own is not repeated under the item: its figure is in the table")
        self.assertNotIn(("item", "Cut-off accruals"), names, "and it does not become an item of its own either")
        child.remark = "Cut-off of December accruals, reversed in January."
        schedule = BS.item_schedule(bridge, "english")
        names = [(p["type"], p["lead"]) for p in schedule]
        at = names.index(("item", "Illustratively adjusted EBITDA"))
        self.assertEqual(names[at + 1], ("child", "Cut-off accruals"), "with a reason of its own it follows the item")

    def long_commentary(self, n):
        return ["Headline.", "Second.", "Third."] + [f"Sentence {k} of the model, long enough to take a line or two of the box when it is set in nine point type." for k in range(n)]

    def test_a_commentary_that_does_not_fit_goes_on_to_a_second_page_as_the_teams_qoe_does(self):
        """A photo of the team's QoE: page 1 is the table and items 1-3, page 2 is titled (2/2), has no table and a header "盈利质量分析（续）" at the left, and goes on with items
        4-7 (2026-12-15, "qoe拆成2页是因为篇幅"). A page is cut where it is full, never at a heading, and nothing is lost or said twice."""
        added = self.add(language="english", commentary={"QoE": self.long_commentary(14)})
        qoe = added[0]
        self.assertEqual((qoe["pages"], qoe["slides"], qoe["left_out"]), (2, [2, 3], []))
        slides = list(Presentation(self.deck).slides)
        self.assertEqual(len(slides), 4, "QoE (1/2), QoE (2/2), NAV")
        self.assertEqual([texts_of(slides[i])["projTitle"] for i in (1, 2, 3)], ["Quality of Earnings (1/2)", "Quality of Earnings (2/2)", "Net Assets"])
        self.assertFalse([s for s in slides[2].shapes if getattr(s, "has_table", False)], "the second page has no table")
        names = {s.name: s for s in slides[2].shapes}
        self.assertEqual(texts_of(slides[2])["Text-commentary"], "Quality of earnings overview (cont'd)")
        self.assertEqual(names["Text-commentary"].left, names["textMainBullets"].left)
        first_box = next(s for s in slides[1].shapes if s.name == "textMainBullets")
        self.assertLess(names["textMainBullets"].left, first_box.left, "the text sits at the left, where the first page has its table")
        paragraphs = [p.text for i in (1, 2) for p in next(s for s in slides[i].shapes if s.name == "textMainBullets").text_frame.paragraphs]
        expected = self.long_commentary(14)[BS.BAND_SENTENCES:] + [p["lead"] if p["type"] == "heading" else (p["text"] if p["type"] == "note" else "") for p in BS.item_schedule(self.located.bridges["QoE"], "english") if p["type"] in ("heading", "note")]
        for text in expected:
            if text:
                self.assertEqual(paragraphs.count(text), 1, text)
        self.assertFalse([t for t in paragraphs if t.startswith("1. Impairment")][1:], "an item is on one page only")
        self.assertEqual(self.add_again_findings(added, "BRIDGE_COMMENTARY_CONTINUED"), ["BRIDGE_COMMENTARY_CONTINUED"])

    def test_a_page_never_ends_on_a_heading_and_an_item_stays_with_its_children(self):
        from pptx.util import Inches as _I
        plan = BS._plan([], BS.item_schedule(self.located.bridges["QoE"], "english"), False)
        box = SimpleNamespace(width=_I(4.78), height=_I(4.6))
        heights = [10.0] * len(plan)
        for room in (10, 15, 20, 25, 30, 35, 45):
            pages = BS._split_pages(plan, heights, float(room))
            self.assertEqual([p for page in pages for p in page], plan, "nothing lost, nothing twice")
            for page in pages[:-1]:
                self.assertNotIn(page[-1]["kind"], ("heading", "note"), room)
            for page in pages:
                self.assertNotEqual(page[0]["kind"], "child", room)
                self.assertNotEqual(page[0]["kind"], "note", room)

    def test_what_does_not_fit_even_the_pages_allowed_is_cut_from_the_end_and_said(self):
        """Beyond MAX_COMMENTARY_PAGES the model's last sentences go first (the schedule is the page's structure and its figures are the databook's own), and the page says what it
        left out."""
        added = self.add(language="english", commentary={"QoE": self.long_commentary(160)})
        self.assertEqual(added[0]["pages"], BS.MAX_COMMENTARY_PAGES)
        self.assertTrue(added[0]["left_out"], "a hundred and sixty sentences cannot be on three pages")
        self.assertTrue(added[0]["left_out"][0].startswith("Sentence 159"), "the last sentence of the model goes first")
        text = "\n".join(p.text for s in list(Presentation(self.deck).slides)[1:1 + BS.MAX_COMMENTARY_PAGES] for p in next(x for x in s.shapes if x.name == "textMainBullets").text_frame.paragraphs)
        self.assertIn("1. Impairment of receivables", text, "the schedule stays while a sentence of the model can go instead")
        self.assertNotIn("Sentence 159", text)
        self.assertEqual(self.add_again_findings(added), ["BRIDGE_COMMENTARY_TRIMMED"])

    def add_again_findings(self, added, code="BRIDGE_COMMENTARY_TRIMMED"):
        return sorted({c for c, _sev, _msg in NQ.findings_for(self.located, added) if c == code})

    def test_the_layout_probe_prints_the_schedule_and_the_pages_it_takes_without_a_model(self):
        """`probe_bridges.py <book> --layout`: the free way to see the body of the pages from the real databook (a reviewer on the machine that has it runs it)."""
        import contextlib
        import io
        sys.path.insert(0, str(HERE.parent / "databook-probes"))
        import probe_bridges as P
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            P.layout([os.path.join(self.dir, "book.xlsx")], "english", self.template)
        text = out.getvalue()
        self.assertIn("[item] 1. Impairment of receivables: " + "(to be added: why it was adjusted, how it was treated and its effect)", text, "the probe prints what the page draws")
        self.assertNotIn("[note] The items below are listed only", text)
        self.assertIn("reasons to add (3): Impairment of receivables; Cut-off accruals; Non-recurring revenue", text, "and what the databook gives no reason for")
        self.assertEqual(text.count("the schedule alone: 1 page(s)"), 2, "one line a table, with the points it takes of the box's room")

    def test_a_remark_the_databook_has_beside_a_row_is_shown_under_that_item_as_written_and_said_in_the_delivery(self):
        """2026-12-15, "右边几个cols可能会放notes的部分，如果有，可以放进来": text in a column to the right of the periods is the databook's own words about the row. It is read
        (a stray two-letter mark and a CHECK label are not remarks), shown after the item's figures as it is written, and the delivery says it is not the writer's sentence."""
        book = build(os.path.join(self.dir, "remarked.xlsx"), remark="Management says the receivable cannot be recovered.")
        located = B.locate(book)
        rows = {r.label: r for r in located.bridges["QoE"].rows}
        self.assertEqual(rows["Impairment of receivables"].remark, "Management says the receivable cannot be recovered.")
        self.assertEqual(rows["Cut-off accruals"].remark, "", "'ok' is no remark")
        schedule = BS.item_schedule(located.bridges["QoE"], "english")
        item = next(p for p in schedule if p["lead"] == "Impairment of receivables")
        self.assertEqual((item["why"], item["remark"]), ("Management says the receivable cannot be recovered.", True))
        shutil.copy(self.template, self.deck)
        added = BS.append_bridge_slides(self.deck, self.template, located.bridges, language="english")
        self.assertEqual(added[0]["remark_items"], 1)
        text = "\n".join(p.text for p in self.paragraphs(1))
        self.assertIn("1. Impairment of receivables: Management says the receivable cannot be recovered.", text, "the remark, as written, and not the table's figures before it")
        self.assertNotIn("FY1: (40)", text)
        from fdd_utils.agent import nav_qoe as NQ
        codes = {c: m for c, _s, m in NQ.findings_for(located, added, "")}
        self.assertIn("BRIDGE_ITEM_REMARKS_SHOWN", codes)
        self.assertIn("1 item(s)", codes["BRIDGE_ITEM_REMARKS_SHOWN"])

    def test_a_remark_beside_a_label_with_no_figure_is_shown_under_its_label_but_a_column_title_is_not(self):
        """2026-12-16, the paid run on a real databook: a label-only row below the items ("其他潜在截止性调整") has a long remark in a column to the right, which the trace probe
        found and the page did not show, because only rows with figures were asked for a remark. Now the label is a heading and the remark is under it as written; text to the
        right of a row above the first figures (a column title) is still not a remark."""
        said = "Cut-off errors were identified from the ledger only, so their total effect on EBITDA cannot be estimated."
        book = build(os.path.join(self.dir, "headremark.xlsx"), header_remark=said)
        located = B.locate(book)
        rows = {r.label: r for r in located.bridges["QoE"].rows}
        self.assertEqual(rows["Other cut-off effects"].remark, said)
        self.assertEqual(rows["Quality of earnings"].remark if "Quality of earnings" in rows else "", "")
        schedule = BS.item_schedule(located.bridges["QoE"], "english")
        at = next(i for i, p in enumerate(schedule) if p["type"] == "heading" and p["lead"].startswith("Other cut-off effects"))
        self.assertEqual((schedule[at + 1]["type"], schedule[at + 1]["text"], schedule[at + 1].get("remark")), ("note", said, True))
        self.assertFalse(any("Management comments" in str(p.get("text")) for p in schedule), "a column title is no remark")
        shutil.copy(self.template, self.deck)
        added = BS.append_bridge_slides(self.deck, self.template, located.bridges, language="english")
        self.assertEqual(added[0]["remark_items"], 1)
        self.assertIn(said, "\n".join(p.text for p in self.paragraphs(1)))

    def test_a_remark_beside_a_row_of_zeros_is_shown_as_an_item_with_no_number_and_a_remark_the_page_cannot_show_is_said(self):
        """2026-12-16, the run on the same databook after the label-only fix: the remark of 其他潜在截止性调整 was still not on the page. A row of zeros is a line to the reader (it
        has numbers), has no note number, and had no text to quote, so it was no item. Now a row the databook wrote a remark beside is listed whatever else it is, with
        "no amount in any period" for its figures; the remark of a row the sheet hides is not shown and the delivery says which row and why."""
        said = "Cut-off errors were identified from the ledger only, so their total effect on EBITDA cannot be estimated."
        book = build(os.path.join(self.dir, "zeroremark.xlsx"), header_remark=said, zero_row=True, hidden_remark="Kept out of the table on purpose.")
        located = B.locate(book)
        bridge = located.bridges["QoE"]
        row = next(r for r in bridge.rows if r.label == "Other cut-off effects")
        self.assertEqual((row.kind, row.remark), ("line", said), "the reader sees a line with numbers: a row of zeros is no label-only row")
        schedule = BS.item_schedule(bridge, "english")
        item = next(p for p in schedule if p.get("lead") == "Other cut-off effects")
        self.assertEqual((item["type"], item["no"], item["text"], item["why"], item["remark"]), ("item", "", "no amount in any period", said, True))
        self.assertFalse(any(p.get("lead") == "Detail kept out of the table" for p in schedule), "the row the sheet hides is drawn for the sum and is no item")
        self.assertEqual(BS.unshown_remarks(bridge, schedule), [(8, "Detail kept out of the table", "the sheet hides the row")])
        shutil.copy(self.template, self.deck)
        added = BS.append_bridge_slides(self.deck, self.template, located.bridges, language="english")
        self.assertEqual((added[0]["remark_items"], added[0]["remarks_not_shown"]), (1, [(8, "Detail kept out of the table", "the sheet hides the row")]))
        self.assertIn(said, "\n".join(p.text for p in self.paragraphs(1)))
        decision = D.DeliveryDecision()
        for code, severity, message in NQ.findings_for(located, added, ""):
            decision.add(code, severity, message)
        said_by_the_delivery = next(f for f in decision.findings if f.code == "BRIDGE_REMARK_NOT_SHOWN")
        self.assertIn("row 8 (Detail kept out of the table): the sheet hides the row", said_by_the_delivery.message)
        import contextlib
        import io
        sys.path.insert(0, str(HERE.parent / "databook-probes"))
        import probe_bridges as P
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            P.layout([book], "english", self.template)
        self.assertIn("remark not shown: row 8 (Detail kept out of the table): the sheet hides the row", out.getvalue(), "the free probe says it too, before a paid run")

    def test_a_ratio_row_with_a_remark_beside_it_is_no_item_and_the_delivery_says_the_remark_is_not_shown(self):
        bridge = self.located.bridges["QoE"]
        ratio = next(r for r in bridge.rows if r.label == "Illustratively adjusted EBITDA")
        ratio.formats, ratio.remark = {c: "0.0%" for c in bridge.value_cols}, "Margin as management defines it."
        schedule = BS.item_schedule(bridge, "english")
        self.assertFalse(any(p.get("lead") == "Illustratively adjusted EBITDA" for p in schedule), "a per cent row has no amount to list")
        self.assertEqual([(n, w) for n, _l, w in BS.unshown_remarks(bridge, schedule)], [(ratio.row, "the row is in the table but no paragraph of the page carries its remark")])

    def test_a_line_the_item_adds_up_from_shows_its_own_remark_under_it(self):
        bridge = self.located.bridges["QoE"]
        by_label = {r.label: r for r in bridge.rows}
        item, child = by_label["Illustratively adjusted EBITDA"], by_label["Cut-off accruals"]
        item.note, child.note, item.kind = "9", "", "subtotal"
        child.remark = "Booked when paid, not when incurred."
        schedule = BS.item_schedule(bridge, "english")
        kid = next(p for p in schedule if p["type"] == "child" and p["lead"] == "Cut-off accruals")
        self.assertEqual((kid["why"], kid["remark"]), ("Booked when paid, not when incurred.", True))
        self.assertEqual([p["lead"] for p in schedule].count("Cut-off accruals"), 1, "once, as a child, and not again as an item of its own")
        plan = BS._plan([], schedule, False)
        self.assertTrue(any("Cut-off accruals" in "".join(r[0] for r in p["runs"]) and "Booked when paid" in "".join(r[0] for r in p["runs"]) for p in plan if p["kind"] == "child"))

    def test_the_trace_probe_says_where_else_an_items_figure_and_words_are_and_what_stands_beside_the_table(self):
        """`probe_bridges.py <book> --trace` (2026-12-15, "原因我们能够从data内归因吗"): the free way to find out, on the machine that has the book, whether a cause of an item is in the
        databook: the text beside and under the table, the cell comments, the cells of other tabs that hold the item's figure (with the text of their row: a counterparty, an age), the
        cells that hold its words, and the tabs the label names. Here a made-up tab holds the premium's figure with a counterparty and an age beside it."""
        import contextlib
        import io
        import pandas as pd
        from unittest import mock
        sys.path.insert(0, str(HERE.parent / "databook-probes"))
        import probe_bridges as P
        book = os.path.join(self.dir, "book.xlsx")
        located = B.locate(book)
        for bridge in located.bridges.values():
            bridge.unit = "RMB'000"
        frames = dict(P.frames_of(book))
        frames["Tab X"] = pd.DataFrame([["Counterparty", "Amount", "Age"], ["Tenant A", 500000, "over 2 years"], ["Property valuation premium, see the agreement", None, None]])
        out = io.StringIO()
        with mock.patch.object(P.B, "locate", return_value=located), mock.patch.object(P, "frames_of", return_value=frames), contextlib.redirect_stdout(out):
            P.trace([book], "english")
        text = out.getvalue()
        self.assertIn("cell comments: none", text)
        self.assertIn("Property valuation premium  (latest 50万元)", text)
        self.assertIn("figure also at Tab X!B2  | Tenant A | over 2 years", text)
        self.assertIn("wording also at Tab X!A3  | Property valuation premium, see the agreement", text)
        self.assertIn("nothing for", text)
        self.assertEqual(P.find_figure({"T": pd.DataFrame([[5000.0]])}, 5000.0, 1000.0), [("T", "A1", [])], "a small figure counts only when it is exact, in yuan")
        self.assertEqual(P.find_figure({"T": pd.DataFrame([[5.0]])}, 5000.0, 1000.0), [], "and is not looked for in thousands")

    def test_the_deck_probe_writes_the_pages_with_no_model(self):
        """`probe_bridges.py <book> --deck`: the pages drawn from the tables with the schedule and the placeholder line, for a reviewer to open in PowerPoint when no model can be
        called (the gateway was down on 2026-12-15)."""
        import contextlib
        import io
        sys.path.insert(0, str(HERE.parent / "databook-probes"))
        import probe_bridges as P
        book = os.path.join(self.dir, "book.xlsx")
        with contextlib.redirect_stdout(io.StringIO()) as printed:
            P.deck([book], "english", self.template)
        out = os.path.join(self.dir, "fdd_pages_nomodel.pptx")
        self.assertIn(out, printed.getvalue())
        slides = list(Presentation(out).slides)
        self.assertEqual(len(slides), 3, "the template's slide, QoE, NAV")
        self.assertEqual([texts_of(s).get("projTitle") for s in slides[1:]], ["Quality of Earnings", "Net Assets"])
        nav = texts_of(slides[2])["textMainBullets"]
        self.assertIn("not been generated", nav)
        self.assertIn("Property valuation premium: " + "(to be added: why it was adjusted, how it was treated and its effect)", nav, "the schedule is on the page without a sentence of a model; the item says what is missing")

    def test_the_schedules_lines_have_no_bullet_and_the_models_sentences_keep_the_templates_with_a_hanging_indent(self):
        """The company's template puts a square bullet on every paragraph of the commentary box (photos of the pages in PowerPoint, 2026-12-15: "■ 1. 计提应收账款..."), the local
        one has none, so the schedule's lines are given `buNone` explicitly, in the place the schema wants it, and a sentence of the model hangs 0.15 in under its bullet."""
        from lxml import etree
        self.add(language="english", commentary={"QoE": ["Headline.", "Second.", "Third.", "A sentence of the model."]})
        paragraphs = self.paragraphs(1)
        local = lambda c: etree.QName(c).localname                      # noqa: E731
        for paragraph in paragraphs:
            names = [local(c) for c in paragraph._p.pPr]
            if paragraph.text == "A sentence of the model.":
                self.assertNotIn("buNone", names, "the sentence keeps the template's bullet")
                self.assertEqual((paragraph._p.pPr.get("marL"), paragraph._p.pPr.get("indent")), (str(int(Inches(0.15))), str(int(-Inches(0.15)))))
            else:
                self.assertIn("buNone", names, paragraph.text)
                before = [names.index(n) for n in ("lnSpc", "spcBef", "spcAft") if n in names]
                self.assertTrue(all(i < names.index("buNone") for i in before), f"schema order: {names}")

    def test_a_template_that_already_gives_the_paragraph_a_bullet_ends_with_one_bullet_choice_and_not_two(self):
        """2026-12-15, photos IMG_0824-0826: the deck made with buNone asked PowerPoint to repair it, and every line still had its "■". The company's commentary box carries
        `<a:buFont Wingdings/><a:buChar §/>` in its own pPr, every paragraph is a copy of that one, and buNone was added beside the buChar: two of the schema's bullet choice
        (buNone | buAutoNum | buChar | buBlip) in one pPr, which PowerPoint refuses and repairs by dropping what it cannot read. The local template has no bullet, so the test above
        could not see it; this one gives the box the company's."""
        from lxml import etree
        self.template = make_template(os.path.join(self.dir, "bulleted.pptx"), bullets=True)
        shutil.copy(self.template, self.deck)
        self.add(language="english", commentary={"QoE": ["Headline.", "Second.", "Third.", "A sentence of the model."]})
        local = lambda c: etree.QName(c).localname                      # noqa: E731
        choice = {"buNone", "buAutoNum", "buChar", "buBlip"}
        order = ["lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont", "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"]
        seen = {"sentence": 0, "schedule": 0}
        for paragraph in self.paragraphs(1):
            names = [local(c) for c in paragraph._p.pPr]
            bullet = [n for n in names if n in choice]
            self.assertEqual(len(bullet), 1, f"{paragraph.text!r}: {names}")
            self.assertEqual(names, sorted(names, key=order.index), f"schema order: {names}")
            if paragraph.text == "A sentence of the model.":
                self.assertEqual(bullet, ["buChar"], "the sentence keeps the template's square")
                seen["sentence"] += 1
            else:
                self.assertEqual(bullet, ["buNone"], paragraph.text)
                seen["schedule"] += 1
        self.assertTrue(seen["sentence"] and seen["schedule"], seen)

    def test_from_the_yi_threshold_a_chinese_amount_is_written_in_yi_to_two_decimals_and_without_the_setting_nothing_changes(self):
        """The team writes 亿元 from one hundred million yuan and 万元 below it (photos of the team's pages, 2026-12-15). agent.nav_qoe_yi_from is in yuan, 0 = never, as the
        pages were. The verifier already reads 亿元 against the cells (test_bridge_contract), so the page and the brief can say it."""
        self.assertEqual(BS._amount_text(427350000, 1e8), "4.27亿元")
        self.assertEqual(BS._amount_text(-153280000, 1e8), "-1.53亿元")
        self.assertEqual(BS._amount_text(99999000, 1e8), "9,999.9万元", "under the threshold it is 万元 as before")
        self.assertEqual(BS._amount_text(427500000, 1e8), "4.28亿元", "half up from the exact value, the way _wan rounds")
        self.assertEqual(BS._amount_text(427350000), "42,735万元")
        self.assertEqual(BS._amount_text(427350000, 0), BS._amount_text(427350000))
        # 2026-12-16: the team writes whole yuan for a small figure; with the setting a figure below ten thousand yuan is whole yuan, without it the cents stay
        self.assertEqual((BS._amount_text(-87.15, 1e8), BS._amount_text(7433.96, 1e8), BS._amount_text(-87.15)), ("-87元", "7,434元", "-87.15元"))
        bridge = self.located.bridges["NAV"]
        bridge.unit = "RMB'000"
        premium = next(r for r in bridge.rows if r.label == "Property valuation premium")
        for col in bridge.value_cols:
            premium.values[col] = 500000.0                                  # 500,000 thousand yuan
        text = lambda yi: next(p["text"] for p in BS.item_schedule(bridge, "chinese", yi) if p["lead"] == "Property valuation premium")      # noqa: E731
        self.assertEqual((text(0), text(1e8)), ("50,000万元", "5.00亿元"))
        english = next(p["text"] for p in BS.item_schedule(bridge, "english", 1e8) if p["lead"] == "Property valuation premium")
        self.assertEqual(english, "500,000", "English quotes the table's own figures whatever the setting")

    def test_a_sentence_the_verifier_passed_is_written_in_yi_where_the_schedule_is_and_only_there(self):
        """The company's run of dfefced: the NAV band said 30,912.9万元 above a schedule in 亿元. The brief had asked for 亿元 and the model did not write it, so Python writes the unit of
        a figure the verifier already passed (the same rounding the schedule has)."""
        self.assertEqual(BS.in_yi("调整后的净资产为30,912.9万元，较上期增加1,250.0万元", 1e8), "调整后的净资产为3.09亿元，较上期增加1,250.0万元", "only the amount that reaches the threshold")
        self.assertEqual(BS.in_yi("净资产减少15,328.0万元", 1e7), "净资产减少1.53亿元", "a decrease keeps its words")
        self.assertEqual(BS.in_yi("净资产为-15,328.0万元", 1e7), "净资产为-1.53亿元")
        self.assertEqual(BS.in_yi("净资产为30,912.9万元", 0), "净资产为30,912.9万元", "0 = never, the page as it was")
        self.assertEqual(BS.in_yi("net assets were 30,912.9万元", 1e8), "net assets were 3.09亿元")
        self.assertEqual(BS.in_yi("增长率为30,912.9%，金额9,999.9万元", 1e8), "增长率为30,912.9%，金额9,999.9万元", "a per cent is not an amount, and under the threshold nothing changes")
        self.assertEqual(BS.in_yi("EBITDA of CNY30.9 million", 1e8), "EBITDA of CNY30.9 million", "English amounts are not 万元")
        self.assertEqual(BS.in_yi("2024年度为42,735.0万元，2023年度为8,800.0万元", 1e8), "2024年度为4.27亿元，2023年度为8,800.0万元")

    # -- 2026-12-16, a photo of the team's NAV page: the table is the narrow column, the commentary the wide one, a source line under the table and a boxed notice under that ------------

    def shape_of(self, slide, name):
        return next((s for s in slide.shapes if s.name == name), None)

    def test_a_one_period_table_is_the_narrow_column_and_the_commentary_the_wide_one_beside_it(self):
        self.add(language="english")
        prs = Presentation(self.deck)
        template = {s.name: s for s in Presentation(self.template).slides[0].shapes}
        qoe, nav = prs.slides[1], prs.slides[2]
        table = self.shape_of(nav, "BridgeTable")
        self.assertEqual(table.width, BS.NARROW_TABLE_WIDTH)
        for name in ("Text-commentary", "textMainBullets"):
            box = self.shape_of(nav, name)
            self.assertEqual(box.left, table.left + table.width + BS.NARROW_GAP, name)
            self.assertEqual(box.left + box.width, template[name].left + template[name].width, "up to the right edge the template's box had")
            self.assertGreater(box.width, template[name].width, "wider than the template's half")
        self.assertEqual(self.shape_of(qoe, "BridgeTable").width, template["Table Placeholder"].width, "a table of three periods keeps the template's half")
        self.assertEqual(self.shape_of(qoe, "textMainBullets").left, template["textMainBullets"].left)

    def test_every_table_has_its_source_line_under_it_and_the_person_can_word_it(self):
        self.add(language="english")
        prs = Presentation(self.deck)
        for slide in (prs.slides[1], prs.slides[2]):
            table, source = self.shape_of(slide, "BridgeTable"), self.shape_of(slide, "BridgeSource")
            self.assertEqual(source.text_frame.text, "Source: Management information; independent analysis", "the statement tables' own default")
            self.assertGreaterEqual(source.top, table.top + sum(r.height for r in table.table.rows), "under the table, not over its last row")
            self.assertLessEqual(source.top + source.height, BS.AREA_BOTTOM, "above the footer")
            self.assertEqual(source.left, table.left)
        shutil.copy(self.template, self.deck)
        self.add(language="chinese", source_labels={"zh": "资料来源：管理层信息；某某分析", "en": "Source: X"})
        self.assertEqual(self.shape_of(Presentation(self.deck).slides[1], "BridgeSource").text_frame.text, "资料来源：管理层信息；某某分析")
        shutil.copy(self.template, self.deck)
        self.add(language="chinese")
        self.assertEqual(self.shape_of(Presentation(self.deck).slides[2], "BridgeSource").text_frame.text, "资料来源：管理层信息；独立分析", "no firm's name in the default")
        shutil.copy(self.template, self.deck)
        self.add(language="english", source_labels={"zh": "资料来源：管理层信息；某某分析"})
        self.assertEqual(self.shape_of(Presentation(self.deck).slides[1], "BridgeSource").text_frame.text, "Source: Management information; independent analysis", "the other language's label is not used")

    def test_the_notice_is_drawn_under_the_nav_table_only_when_the_config_has_words_for_it_and_it_fits_above_the_footer(self):
        added = self.add(language="chinese")
        self.assertFalse(any(self.shape_of(s, "BridgeNotice") for s in Presentation(self.deck).slides), "no words, no box: nothing about the project is in the code")
        self.assertEqual([a["notice"] for a in added], [False, False])
        shutil.copy(self.template, self.deck)
        paragraphs = ["我方基于目标公司的审计报告和管理层报表，识别了可能影响股权对价的事项。", "我方并未对目标公司的财务表现进行审计。"]
        added = self.add(language="chinese", notice=paragraphs)
        prs = Presentation(self.deck)
        self.assertIsNone(self.shape_of(prs.slides[1], "BridgeNotice"), "the QoE page has none")
        box, source = self.shape_of(prs.slides[2], "BridgeNotice"), self.shape_of(prs.slides[2], "BridgeSource")
        self.assertEqual([p.text for p in box.text_frame.paragraphs], ["重要提示："] + paragraphs)
        self.assertGreaterEqual(box.top, source.top + source.height, "under the source line")
        self.assertLessEqual(box.top + box.height, BS.AREA_BOTTOM)
        self.assertEqual(box.left, self.shape_of(prs.slides[2], "BridgeTable").left)
        self.assertEqual((added[1]["notice"], added[1]["notice_fits"]), (True, True))
        # a notice too long for the room is said not to fit (the page still draws it: the person sees it and shortens it)
        shutil.copy(self.template, self.deck)
        added = self.add(language="chinese", notice=["很长的提示" * 600])
        self.assertEqual((added[1]["notice"], added[1]["notice_fits"]), (True, False))

    def test_a_table_as_tall_as_the_real_qoe_still_has_its_source_line_under_it(self):
        """2026-12-16, the company's run of 9d7b668: the NAV page had its source line and the QoE page (23 rows) none: the table filled the template's whole area, so there was no room under it
        and the line was dropped without a word. A table leaves the room for it."""
        bridge = self.located.bridges["QoE"]
        extra = [B.BridgeRow(100 + i, f"Extra {i}", "", {"D": float(i), "E": float(i), "F": float(i)}, {}, {}, {}, [], "line", False) for i in range(23 - len(BS.display_rows(bridge)) - 2)]
        tall = B.Bridge(**{**bridge.__dict__, "rows": list(bridge.rows) + extra})
        self.assertEqual(len(BS.display_rows(tall)) + 2, 23)
        added = BS.append_bridge_slides(self.deck, self.template, {"QoE": tall}, language="chinese")
        slide = Presentation(self.deck).slides[1]
        table, source = self.shape_of(slide, "BridgeTable"), self.shape_of(slide, "BridgeSource")
        self.assertIsNotNone(source, "the line is there")
        self.assertGreaterEqual(source.top, table.top + sum(r.height for r in table.table.rows))
        self.assertLessEqual(source.top + source.height, BS.AREA_BOTTOM)
        self.assertEqual(added[0]["table_bottom"], table.top + sum(r.height for r in table.table.rows))

    def test_a_label_that_wraps_in_the_wide_table_makes_its_row_taller_so_the_source_line_is_under_it(self):
        """2026-12-16, a photo of the QoE page of 35c0719: the source line lay over the last row, because labels had wrapped in PowerPoint and grown their rows, and the wrap was only
        planned for the NAV's narrow column. The wide table plans it too; a table that then does not fit the room with its source line is set a size smaller before the line is lost."""
        bridge = self.located.bridges["QoE"]
        long = "A very long adjustment label that the databook wrote out in full and that cannot stay on one line of the label column of a table of three periods " * 2
        rows = [B.BridgeRow(**{**r.__dict__, "label": long}) if r.label == "Impairment of receivables" else r for r in bridge.rows]
        wrapped = B.Bridge(**{**bridge.__dict__, "rows": rows})
        BS.append_bridge_slides(self.deck, self.template, {"QoE": wrapped}, language="english")
        slide = Presentation(self.deck).slides[1]
        table, source = self.shape_of(slide, "BridgeTable"), self.shape_of(slide, "BridgeSource")
        heights = {r.cells[0].text_frame.text: r.height for r in table.table.rows}
        self.assertGreater(heights[long], heights["Cut-off accruals"] * 1.5, "the long label's row is planned as the lines it takes")
        self.assertIsNotNone(source)
        self.assertGreaterEqual(source.top, table.top + sum(r.height for r in table.table.rows))
        # the 23-row table with three labels that wrap keeps the room for its line: the rows that do not wrap give up the height the wrapped ones need
        extra = [B.BridgeRow(100 + i, f"Extra {i}", "", {"D": float(i), "E": float(i), "F": float(i)}, {}, {}, {}, [], "line", False) for i in range(23 - len(BS.display_rows(bridge)) - 2)]
        mid = "Provision for impairment of trade receivables and other receivables recognised"       # three lines in the label column of the template's table
        three = [B.BridgeRow(**{**r.__dict__, "label": mid}) if r.label in ("Impairment of receivables", "Cut-off accruals", "Non-recurring revenue") else r for r in bridge.rows]
        shutil.copy(self.template, self.deck)
        packed = B.Bridge(**{**bridge.__dict__, "rows": three + extra})
        self.assertEqual(len(BS.display_rows(packed)) + 2, 23)
        BS.append_bridge_slides(self.deck, self.template, {"QoE": packed}, language="english")
        slide = Presentation(self.deck).slides[1]
        table, source = self.shape_of(slide, "BridgeTable"), self.shape_of(slide, "BridgeSource")
        self.assertIsNotNone(source, "the source line is not dropped for want of room")
        self.assertGreaterEqual(source.top, table.top + sum(r.height for r in table.table.rows))
        self.assertLessEqual(source.top + source.height, BS.AREA_BOTTOM)
        # a table that cannot keep the room even so says the line was not drawn, and the delivery says it (it was dropped without a word before)
        shutil.copy(self.template, self.deck)
        crowded = B.Bridge(**{**bridge.__dict__, "rows": [B.BridgeRow(**{**r.__dict__, "label": long}) if r.kind == "line" else r for r in three + extra]})
        added = BS.append_bridge_slides(self.deck, self.template, {"QoE": crowded}, language="english")
        self.assertIs(added[0]["source_line"], False)
        said = {code for code, _sev, _msg in NQ.findings_for(SimpleNamespace(ambiguous={}, bridges={"QoE": crowded}, candidates=[]), added)}
        self.assertIn("BRIDGE_SOURCE_LINE_DROPPED", said)

    def test_the_pages_take_their_source_and_notice_from_the_config(self):
        from fdd_utils.agent import nav_qoe as NQ
        ns = lambda config: SimpleNamespace(workspace=SimpleNamespace(config=config))      # noqa: E731
        self.assertEqual(NQ.page_text_of(ns({})), {"source_labels": {}, "notice": []})
        self.assertEqual(NQ.page_text_of(ns({"pptx": {"source_labels": {"zh": "S", "en": ""}, "bridge_pages": {"nav_notice": ["a", "b"]}}})), {"source_labels": {"zh": "S"}, "notice": ["a", "b"]})
        self.assertEqual(NQ.page_text_of(ns({"pptx": {"bridge_pages": {"nav_notice": "one"}}}))["notice"], ["one"])

    def test_a_reason_joins_the_remark_with_one_full_stop(self):
        """2026-12-16, the company's run: the fixed tax sentence ends in 。 and a reason was joined with another, '。。'."""
        self.assertEqual(BS._with_cause("系税务风险。", "原因是甲", True), "系税务风险。原因是甲")
        self.assertEqual(BS._with_cause("Tax risk.", "caused by A", False), "Tax risk. caused by A")
        self.assertEqual(BS._with_cause("系税务风险", "原因是甲", True), "系税务风险。原因是甲")
        self.assertEqual((BS._with_cause("系税务风险。", "", True), BS._with_cause("", "原因是甲", True)), ("系税务风险。", "原因是甲"), "one of them alone is as it was")

    def test_the_yi_setting_of_the_config_reaches_the_pages_and_the_brief(self):
        from fdd_utils.agent import nav_qoe as NQ
        on = SimpleNamespace(workspace=SimpleNamespace(config={"agent": {"nav_qoe": True, "nav_qoe_yi_from": 100000000}}))
        unset = SimpleNamespace(workspace=SimpleNamespace(config={"agent": {"nav_qoe": True}}))
        off = SimpleNamespace(workspace=SimpleNamespace(config={"agent": {"nav_qoe": True, "nav_qoe_yi_from": 0}}))
        self.assertEqual((NQ.yi_from_of(on), NQ.yi_from_of(unset), NQ.yi_from_of(off)), (1e8, 1e8, 0), "no key is the team's reading (2026-12-16); 0 is never")
        self.assertNotIn("亿元", NQ.request_for("NAV", "Chi"), "off, the brief is what it was")
        self.assertIn("亿元", NQ.request_for("NAV", "Chi", 1e8))
        self.assertEqual(NQ.request_for("NAV", "Eng", 1e8), NQ.request_for("NAV", "Eng"), "English amounts are CNY1.23 million whatever the setting")

    def test_a_tax_exposure_item_gets_the_fixed_sentence_with_the_taxes_it_adds_up_from(self):
        """The owner, 2026-12-15: the tax analysis is the same as the project team's, only the taxes differ, so it is written in the code. The taxes are the labels of the lines the
        item adds up from (the hidden ones too, which the QoE's tax lines are), joined as the team joins them."""
        bridge = self.located.bridges["QoE"]
        by_label = {r.label: r for r in bridge.rows}
        by_label["Non-recurring revenue"].label = "Potential tax risk"
        original = bridge.rows_adding_up_to
        with mock.patch.object(bridge, "rows_adding_up_to", side_effect=lambda total_row: [6, 7, 8] if total_row == 11 else original(total_row)):
            english = [p for p in BS.item_schedule(bridge, "english") if p["type"] == "item"]
            chinese = [p for p in BS.item_schedule(bridge, "chinese") if p["type"] == "item"]
        self.assertEqual([p["why"] for p in english][:2], ["", ""], "an ordinary item has none")
        self.assertEqual(english[2]["why"], "During the due diligence period the target company's tax exposure mainly relates to "
                                            "Impairment of receivables, Cut-off accruals and Detail kept out of the table; see the key tax findings.")
        self.assertEqual(chinese[2]["why"], "尽调期间，目标公司主要存在Impairment of receivables、Cut-off accruals以及Detail kept out of the table的税务风险敞口，详见税务主要发现。")
        self.assertEqual(BS._joined(["房产税", "增值税"], True), "房产税以及增值税")
        self.assertEqual(BS._joined(["房产税"], True), "房产税")
        with mock.patch.object(bridge, "rows_adding_up_to", side_effect=lambda total_row: [6, 7, 8] if total_row == 11 else original(total_row)):
            self.add(language="english", commentary={"QoE": ["Headline.", "A sentence."]})
        item = next(p for p in self.paragraphs(1) if p.text.startswith("3. Potential tax risk"))
        self.assertTrue(item.text.startswith("3. Potential tax risk: During the due diligence period"), "the fixed sentence follows the name, with no figure of the table before it")
        self.assertNotIn("FY1: (25)", item.text)

    def test_an_item_with_no_line_under_it_that_holds_a_figure_gets_no_sentence(self):
        bridge = self.located.bridges["QoE"]
        {r.label: r for r in bridge.rows}["Non-recurring revenue"].label = "Tax exposure"
        original = bridge.rows_adding_up_to
        with mock.patch.object(bridge, "rows_adding_up_to", side_effect=lambda total_row: [] if total_row == 11 else original(total_row)):
            self.assertEqual([p["why"] for p in BS.item_schedule(bridge, "english") if p["type"] == "item"], ["", "", ""])

    def test_a_box_about_nine_tenths_full_by_the_measure_is_one_page(self):
        """A photo of the pages in PowerPoint (2026-12-15): the measure said 270 pt and the render came to 267, and at a safety factor of 1.15 the seventh item went alone on a second
        page with 0.7 in of the box unused."""
        from pptx.util import Inches as _I
        box = SimpleNamespace(width=_I(4.78), height=_I(4.6))
        plan = [{"kind": "line", "runs": [(f"Sentence {n}.", False, False)], "marL": 0.0, "hang": 0.0, "name": str(n)} for n in range(20)]
        with mock.patch.object(BS, "_paragraph_heights_pt", return_value=[14.8] * 20), mock.patch.object(BS, "_room_pt", return_value=BS._COMMENTARY_SAFETY and 330.0 / BS._COMMENTARY_SAFETY):
            pages, left_out = BS._paginate(plan, box, False)
        self.assertEqual((len(pages), left_out), (1, []), "296 pt in a box of 330 pt")

    def test_a_page_whose_box_has_room_leaves_nothing_out(self):
        added = self.add(language="english", commentary={"QoE": ["Headline.", "One sentence."]})
        self.assertEqual([a["left_out"] for a in added], [[], []])
        self.assertEqual([a["schedule_items"] for a in added], [3, 3])


class TheBand(unittest.TestCase):
    """agent.nav_qoe_band (2026-12-16): the three sentences under a page's title written from the table's cells, with no model, in the order of the team's own page. A model wrote
    three different third sentences in three runs (a subtotal and the tax exposure called adjustments; the management figure dropped), and the verifier cannot see either."""

    def setUp(self):
        self.dir = tmp()
        self.located = B.locate(build(os.path.join(self.dir, "book.xlsx")))
        for bridge in self.located.bridges.values():
            bridge.unit = "RMB'000"

    def band(self, kind, language="chinese", yi_from=1e8):
        return BS.python_band(self.located.bridges[kind], kind, language, yi_from)

    def test_the_qoe_band_is_the_table_then_the_ebitda_of_every_period_then_the_adjustments_it_lists(self):
        self.assertEqual(self.band("QoE"), ["下表列示了目标公司经调整后的经营表现。",
                                            "FY1、FY2和YTD，目标公司Normalised EBITDA为95万元、117.5万元以及68.5万元。",
                                            "示意性会计调整包括Impairment of receivables以及Cut-off accruals。"])

    def test_the_adjustments_named_are_the_first_heading_of_the_schedule_and_no_subtotal(self):
        third = self.band("QoE")[2]
        for name in ("Illustratively adjusted EBITDA", "Normalised EBITDA", "Reported EBITDA", "Non-recurring revenue"):
            self.assertNotIn(name, third, "a subtotal (or an item of the second heading) is not one of the illustrative accounting adjustments")

    def test_the_nav_band_is_the_adjustments_then_the_net_assets_before_and_after_then_the_other_considerations(self):
        band = self.band("NAV")
        self.assertEqual(band, ["我方基于管理层账面净资产，提出了Write-down of equipment以及Deferred expenses的会计示意性调整。",
                                "截至Latest balance sheet date，管理层账面净资产为800万元，经示意性调整后的净资产为760万元（未考虑目标物业的商定资产价格）。",
                                "建议贵方在净资产中考虑Property valuation premium等其他考虑事项。"])
        self.assertNotIn("Property valuation premium", band[0], "the other considerations are not adjustments")

    def test_a_figure_is_the_cells_and_a_zero_decimal_is_not_written(self):
        self.assertIn("管理层账面净资产为800万元", self.band("NAV")[1], "no 800.0万元")
        self.assertIn("95万元、117.5万元", self.band("QoE")[1])

    def test_english_quotes_the_tables_own_figures_with_the_unit_once(self):
        english = self.band("QoE", "english")
        self.assertEqual(english[0], "The table below presents the target's performance after adjustments.")
        self.assertIn("Normalised EBITDA was 950, 1,175 and 685 (RMB'000).", english[1])
        self.assertEqual(english[2], "The adjustments listed include Impairment of receivables and Cut-off accruals.")

    def test_a_table_with_no_unit_has_no_chinese_band_and_the_writers_sentences_stand(self):
        self.located.bridges["QoE"].unit = ""
        self.assertEqual(self.band("QoE"), [])
        self.assertTrue(self.band("QoE", "english"), "English quotes the table's figures and needs no unit")

    def test_the_nav_schedule_opens_with_the_adjustments_paragraph_under_the_one_heading(self):
        schedule = BS.item_schedule(self.located.bridges["NAV"], "chinese", 1e8)
        self.assertEqual([p["type"] for p in schedule[:4]], ["heading", "note", "item", "item"])
        self.assertEqual(schedule[1]["text"], "截至Latest balance sheet date，目标公司管理层账面净资产为800万元，经示意性调整后的净资产为760万元，我方识别出的影响Latest balance sheet date净资产金额的示意性调整包括："
                                              "1）Write-down of equipment；2）Deferred expenses。")
        self.assertIs(schedule[1].get("italic"), False)
        self.assertEqual([p["lead"] for p in schedule if p["type"] == "heading"].count("Illustrative accounting adjustments"), 1, "the heading is not said twice")

    def test_the_qoe_schedule_has_no_such_paragraph(self):
        schedule = BS.item_schedule(self.located.bridges["QoE"], "chinese", 1e8)
        self.assertEqual([p["type"] for p in schedule[:3]], ["heading", "item", "item"])


class Switches(unittest.TestCase):
    """nav_qoe.append_to_deck: both the flag and the tick, or nothing at all."""

    def setUp(self):
        self.dir = tmp()
        self.template = make_template(os.path.join(self.dir, "template.pptx"))
        self.deck = os.path.join(self.dir, "deck.pptx")
        shutil.copy(self.template, self.deck)
        self.book = build(os.path.join(self.dir, "book.xlsx"))

    def session(self, *, tick=True, flag=True, book=None):
        config = {"agent": {"nav_qoe": True}} if flag else {"agent": {"nav_qoe": False}}
        return SimpleNamespace(include_bridges=tick, workspace=SimpleNamespace(config=config), workbook_path=book or self.book, financials_sheet="Financials",
                               bridges={}, bridge_located=None, contracts={}, candidates={}, source_version="v1")

    def run_it(self, session, template=None):
        decision = D.DeliveryDecision()
        added = NQ.append_to_deck(session, self.deck, template or self.template, decision, "english", project_name="Demo")
        return added, decision

    def codes(self, decision):
        return sorted(f.code for f in decision.findings)

    def test_the_flag_is_on_by_default_and_off_when_the_config_says_false(self):
        self.assertTrue(F.nav_qoe({"agent": {}}))
        self.assertFalse(F.nav_qoe({"agent": {"nav_qoe": False}}))
        self.assertRegex((ROOT / "fdd_utils" / "config.example.yml").read_text(encoding="utf-8"), r"(?m)^\s*nav_qoe:\s*true")

    def test_what_the_page_says_in_words_includes_the_schedule_it_lists_itself(self):
        """2026-12-16: the figures of the team's report were counted against the writer's sentences alone, so the page that quoted 11 of 19 (schedule included) was reported
        as 8 of 19 once the band stopped repeating the table. `commentary_with_schedule` is what a reader finds on the page: the sentences that passed, then the schedule's
        paragraphs, in the language of the run."""
        session = self.session()
        words = NQ.commentary_with_schedule(session, "english")
        self.assertEqual(sorted(words), ["NAV", "QoE"], "no sentence of the writer, and the schedule is still the page's words")
        self.assertTrue(any(line.startswith("1. Impairment of receivables: ") for line in words["QoE"]), words["QoE"])
        self.assertFalse(any(line == "Illustrative accounting adjustments" for line in words["QoE"]), "a heading says nothing a figure could be held against")
        self.assertIn("3. Non-recurring revenue: " + "(to be added: why it was adjusted, how it was treated and its effect)", words["QoE"])
        session.contracts, session.candidates = {}, {}
        session.candidates["__QoE__"] = SimpleNamespace(claims=[], outcome={}, source_version="v1")
        self.assertEqual(NQ.commentary_with_schedule(session, "english")["QoE"], words["QoE"], "a draft with no sentence adds none")

    def test_a_sentence_after_the_band_that_says_only_figures_the_band_or_the_schedule_has_is_left_out(self):
        """2026-12-16, the paid run on a real databook: the brief asks for three sentences, the writer wrote a fourth (the tax exposure of each period, "仅列示不计入合计") and it
        stood above the schedule, whose seventh item says the same three figures. A sentence after the band whose figures are all figures the band or the schedule already
        has says nothing the page does not, and so does one with no figure at all (the next run's third sentence said the considerations are not summed, which the schedule's own
        note says); one with a figure the page lacks and a cause are kept."""
        session = self.session()
        session.language = "Chinese"
        NQ.ensure_bridges(session).bridges["QoE"].unit = "人民币千元"
        said = ["调整后EBITDA为123.0万元。", "调整后EBITDA率为40.0%。", "调整包括减值。"]
        repeat = "减值在FY1为-4.0万元，FY2为1.0万元，仅列示。"
        fresh = "减值在FY1为-4.0万元，FY2为9.9万元。"
        words = "以下项目仅列示，不计入调整后EBITDA。"
        reason = "减值在FY1为-4.0万元，因为客户破产。"
        passed = said + [repeat, fresh, words, reason]
        kinds = ["amount", "ratio", "amount", "amount", "amount", "amount", "cause"]
        kept, left = NQ.without_repeats(session, "QoE", passed, kinds)
        self.assertEqual(left, [repeat, words])
        self.assertEqual(kept, said + [fresh, reason])
        self.assertEqual(NQ.without_repeats(session, "QoE", said, kinds[:3]), (said, []), "three sentences are the band, and the band is never cut")
        again = NQ.without_repeats(session, "QoE", [repeat] * 4, ["amount"] * 4)
        self.assertEqual((again[0], again[1]), ([repeat] * 3, [repeat]), "the first three are the band even when they repeat the schedule")
        session.language = "english"
        self.assertEqual(NQ.without_repeats(session, "QoE", passed, kinds), ([p for p in passed if p != words], [words]),
                         "an English page quotes the table's own figures, which no sentence of the model matches: only the sentence with no figure goes")

    def test_both_switches_on_gives_two_pages_and_their_findings(self):
        added, decision = self.run_it(self.session())
        self.assertEqual([a["kind"] for a in added], ["QoE", "NAV"])
        self.assertEqual(self.codes(decision), ["BRIDGE_COMMENTARY_PENDING", "BRIDGE_COMMENTARY_PENDING", "BRIDGE_HIDDEN_ROWS_DRAWN",
                                             "BRIDGE_ITEM_CAUSES_NOT_WRITTEN", "BRIDGE_ITEM_CAUSES_NOT_WRITTEN"])
        self.assertEqual(decision.status, D.STATUS_READY, "what the person should know, not a reason to call the deck a draft")
        hidden = next(f for f in decision.findings if f.code == "BRIDGE_HIDDEN_ROWS_DRAWN")
        self.assertIn("Detail kept out of the table", hidden.message)

    def test_the_box_unticked_leaves_the_deck_the_same_file_and_says_nothing(self):
        before = Path(self.deck).read_bytes()
        session = self.session(tick=False)
        with mock.patch.object(B, "locate", side_effect=AssertionError("a book nobody asked about is not searched")):
            added, decision = self.run_it(session)
        self.assertEqual((added, decision.findings), ([], []))
        self.assertEqual(Path(self.deck).read_bytes(), before)
        self.assertIsNone(session.bridge_located)

    def test_the_flag_off_with_the_box_ticked_leaves_the_deck_the_same_file_and_says_nothing(self):
        before = Path(self.deck).read_bytes()
        with mock.patch.object(B, "locate", side_effect=AssertionError("the flag is the kill switch")):
            added, decision = self.run_it(self.session(flag=False))
        self.assertEqual((added, decision.findings), ([], []))
        self.assertEqual(Path(self.deck).read_bytes(), before)

    def test_a_book_without_the_tables_says_so_for_each_and_the_deck_is_not_touched(self):
        plain = build(os.path.join(self.dir, "plain.xlsx"), with_tables=False)
        before = Path(self.deck).read_bytes()
        added, decision = self.run_it(self.session(book=plain))
        self.assertEqual(added, [])
        self.assertEqual(self.codes(decision), ["BRIDGE_NOT_FOUND", "BRIDGE_NOT_FOUND"])
        self.assertEqual(decision.status, D.STATUS_READY, "the box is ticked by default and most workbooks have neither table: said in an info line, the deck is not put under review")
        self.assertEqual({f.severity for f in decision.findings}, {"info"})
        self.assertEqual(Path(self.deck).read_bytes(), before)

    def test_two_tabs_that_both_tie_are_said_and_neither_is_drawn_for_that_kind(self):
        two = build(os.path.join(self.dir, "two.xlsx"), second_qoe=True)
        added, decision = self.run_it(self.session(book=two))
        self.assertEqual([a["kind"] for a in added], ["NAV"])
        self.assertIn("BRIDGE_AMBIGUOUS", self.codes(decision))
        self.assertNotIn("BRIDGE_NOT_FOUND", self.codes(decision))

    def test_a_template_that_cannot_make_the_pages_is_a_finding_and_not_an_exception(self):
        broken = make_template(os.path.join(self.dir, "broken.pptx"), drop="textMainBullets")
        before = Path(self.deck).read_bytes()
        added, decision = self.run_it(self.session(), template=broken)
        self.assertEqual(added, [])
        failed = [f for f in decision.findings if f.code == "BRIDGE_PAGES_FAILED"]
        self.assertEqual(len(failed), 1)
        self.assertIn("textMainBullets", failed[0].message)
        self.assertEqual(decision.status, D.STATUS_REVIEW)
        self.assertEqual(Path(self.deck).read_bytes(), before)

    def test_a_workbook_that_cannot_be_read_has_no_tables_and_does_not_raise(self):
        added, decision = self.run_it(self.session(book=os.path.join(self.dir, "missing.xlsx")))
        self.assertEqual(added, [])
        self.assertEqual(self.codes(decision), ["BRIDGE_NOT_FOUND", "BRIDGE_NOT_FOUND"])

    def test_the_search_is_made_once_per_reading_of_the_book(self):
        session = self.session()
        with mock.patch.object(B, "locate", wraps=B.locate) as locate:
            self.run_it(session)
            shutil.copy(self.template, self.deck)
            self.run_it(session)
        self.assertEqual(locate.call_count, 1)


class Kept(unittest.TestCase):
    """The tick belongs to the book: it is saved with the session and restored, and a session nobody ticked is saved as it always was."""

    def test_the_tick_survives_a_save_and_a_reload_and_unticked_saves_nothing(self):
        from test_book import finishes_one_account, two_account_work
        work = two_account_work(finishes_one_account)
        self.assertFalse(work.source.include_bridges)
        self.assertNotIn("include_bridges", work.to_dict())
        work.source.include_bridges = True
        data = work.to_dict()
        self.assertTrue(data["include_bridges"])
        work.source.include_bridges = False
        work._restore(data)
        self.assertTrue(work.source.include_bridges)

    def test_the_run_the_page_starts_hands_the_box_to_the_book(self):
        from fdd_utils.ui import agent_run
        opened = SimpleNamespace(source=SimpleNamespace(include_bridges=False), entity_accounts=lambda: [])
        with mock.patch("fdd_utils.agent.book.open_book", return_value=opened), mock.patch.object(agent_run, "_run", return_value="ran") as run:
            self.assertEqual(agent_run.run_for_state({"temp_path": "wb.xlsx", "include_nav_qoe": True}), "ran")
            self.assertTrue(opened.source.include_bridges)
            agent_run.run_for_state({"temp_path": "wb.xlsx"})
            self.assertFalse(opened.source.include_bridges, "a box that is not ticked is not a leftover of the last book")
        self.assertEqual(run.call_count, 2)


@unittest.skipUnless(TEMPLATE.exists(), "needs fdd_utils/template.pptx (not in the repo)")
class InTheDeck(unittest.TestCase):
    """A scripted run (no model) of a two-account book, exported with the real template: the pages come after the others and the delivery says what is missing."""

    def export(self, *, tick, flag, located=None):
        from fdd_utils.agent import book as B2
        from test_book import finishes_one_account, two_account_work
        work = two_account_work(finishes_one_account, config={"agent": {"nav_qoe": bool(flag)}})
        work.source.include_bridges = tick
        if located is not None:
            work.source.bridge_located = located
        out = os.path.join(tmp(), "deck.pptx")
        result = B2.run_book(work, work.entity_accounts(), overview=False, deck=True, issues_dir=None, out_path=out)
        return result, work

    def titles(self, path):
        return [texts_of(slide).get("projTitle", "") for slide in Presentation(path).slides]

    def test_ticked_and_on_the_deck_ends_with_the_two_pages_and_nothing_else_changes(self):
        located = B.locate(build(os.path.join(tmp(), "book.xlsx")))
        with_pages, work = self.export(tick=True, flag=True, located=located)
        without, _ = self.export(tick=False, flag=True, located=located)
        flag_off, _ = self.export(tick=True, flag=False, located=located)
        self.assertTrue(with_pages.deck_path and without.deck_path and flag_off.deck_path)
        base, extended = self.titles(without.deck_path), self.titles(with_pages.deck_path)
        self.assertEqual(extended[:len(base)], base, "no slide above the new pages moved or changed its title")
        self.assertEqual(len(extended), len(base) + 2)
        self.assertTrue(extended[-2].endswith("Quality of Earnings") or "盈利质量" in extended[-2], extended[-2:])
        self.assertTrue(extended[-1].endswith("Net Assets") or "净资产" in extended[-1], extended[-2:])
        self.assertEqual(self.titles(flag_off.deck_path), base, "the flag is the kill switch: ticked with it off is the deck without the pages")
        self.assertIn("BRIDGE_COMMENTARY_PENDING", {f["code"] for f in with_pages.delivery["findings"]})
        for plain in (without, flag_off):
            self.assertFalse([f for f in plain.delivery["findings"] if f["code"].startswith("BRIDGE_")])
        self.assertEqual(work.source.exports[-1]["bridge_pages"][0]["kind"], "QoE")


if __name__ == "__main__":
    unittest.main(verbosity=2)
