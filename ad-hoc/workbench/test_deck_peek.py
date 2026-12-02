"""deck_peek.py: which deck it picks, what it reads from a table (the corner cell, the largest figure), and which text boxes it calls empty or small.

    python ad-hoc/workbench/test_deck_peek.py

Builds a two-slide deck with python-pptx; no workbook, no template, no model.
"""
from __future__ import annotations

import os
import sys
import tempfile
import time
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import deck_peek as dp  # noqa: E402


def build(path: Path) -> None:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    deck = Presentation()
    blank = deck.slide_layouts[6]
    one = deck.slides.add_slide(blank)
    grid = one.shapes.add_table(3, 3, Inches(0.5), Inches(0.5), Inches(6), Inches(2)).table
    for r, row in enumerate([["Description", "2023年12月31日", "2024年12月31日"], ["货币资金", "214,000,000", "(3,500)"], ["占比", "12.5%", "7"]]):
        for c, text in enumerate(row):
            grid.cell(r, c).text = text
    two = deck.slides.add_slide(blank)
    box = two.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(4), Inches(1))
    para = box.text_frame.paragraphs[0]
    for text, size in (("正常的段落", 9), ("小字的一段话", 5.66)):
        run = para.add_run()
        run.text = text
        run.font.size = Pt(size)
    two.shapes.add_textbox(Inches(5), Inches(0.5), Inches(4), Inches(1))               # a box that holds nothing
    deck.save(str(path))


class Reading(unittest.TestCase):
    def test_a_figure_is_a_number_cell_and_nothing_else(self):
        self.assertEqual(dp.figure_of("214,000,000"), 214000000.0)
        self.assertEqual(dp.figure_of("(3,500)"), 3500.0)
        for text in ("12.5%", "2023年12月31日", "Description", "", " "):
            self.assertIsNone(dp.figure_of(text), text)

    def test_the_corner_cell_and_the_scale_of_the_figures_are_printed(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "d.pptx"
            build(path)
            text = "\n".join(dp.peek(path))
        self.assertIn("corner cell: 'Description'", text)
        self.assertIn("largest figure: 214,000,000 (9 digits)", text)

    def test_an_empty_box_and_type_under_seven_points_are_named(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "d.pptx"
            build(path)
            text = "\n".join(dp.peek(path))
        self.assertIn("EMPTY", text)
        self.assertIn("type 5.66 to 9 pt", text)
        self.assertIn("under 7 pt (5.66): '小字的一段话'", text)

    def test_rows_and_columns_are_as_many_as_asked(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "d.pptx"
            build(path)
            short = "\n".join(dp.peek(path, rows=1, cols=1))
            full = "\n".join(dp.peek(path, rows=9, cols=9))
        self.assertNotIn("'货币资金'", short)
        self.assertIn("'货币资金' | '214,000,000' | '(3,500)'", full)
        self.assertIn("'Description' | '2023年12月31日' | '2024年12月31日'", full)

    def test_slides_past_the_limit_are_left_out(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "d.pptx"
            build(path)
            text = "\n".join(dp.peek(path, slides=1))
        self.assertIn("slide 1", text)
        self.assertNotIn("slide 2", text)


class Finding(unittest.TestCase):
    def test_the_newest_deck_whose_name_holds_the_text_is_chosen(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            old, new, other = folder / "a甲地_agent_1.pptx", folder / "a甲地_agent_2.pptx", folder / "b乙地_agent_1.pptx"
            for index, p in enumerate((old, new, other)):
                p.write_bytes(b"x")
                os.utime(p, (time.time() - 100 + index, time.time() - 100 + index))
            os.utime(old, (time.time() - 50, time.time() - 50))
            self.assertEqual(dp.find_deck("甲地", folder), old)                          # old was touched last: mtime decides, not the name
            os.utime(new, (time.time() + 5, time.time() + 5))
            self.assertEqual(dp.find_deck("甲地", folder), new)
            self.assertEqual(dp.find_deck("乙地", folder), other)
            self.assertIsNone(dp.find_deck("丙地", folder))
            self.assertEqual(dp.find_deck(str(other), folder), other)                  # a path that exists is taken as it is


if __name__ == "__main__":
    unittest.main()
