"""The balance sheet and income statement on page 1 of a deck carry the deck's own unit, also when the book has no Financials sheet.

    FDD_FLOW_WORKBOOK=<a databook .xlsx> python ad-hoc/workbench/test_overview_unit.py

Skipped without a workbook (name one in FDD_FLOW_WORKBOOK, or leave databook.xlsx in the repo folder) and fdd_utils/template.pptx. It writes the
book with a scripted writer, once as it is and once with its statements synthesized from the schedule tabs and no sheet name (a
Portfolio I entity: 2026-12-02 a real deck showed page 1 in yuan under the header "Description" while every detail table said 人民币千元
and showed 千元, because the unit was read from `sheet_name=None`, which pandas answers with a dict of all the sheets).
"""
from __future__ import annotations

import contextlib
import io
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(HERE))

WORKBOOK = os.environ.get("FDD_FLOW_WORKBOOK") or str(ROOT / "databook.xlsx")
TEMPLATE = ROOT / "fdd_utils" / "template.pptx"


def first_table(deck_path: str):
    from pptx import Presentation
    from deck_peek import shapes_of
    for shape in shapes_of(Presentation(deck_path).slides[0].shapes):
        if getattr(shape, "has_table", False) and shape.has_table:
            return [[cell.text for cell in row.cells] for row in shape.table.rows]
    return []


@unittest.skipUnless(os.path.exists(WORKBOOK) and TEMPLATE.exists(), "needs a databook (FDD_FLOW_WORKBOOK) and fdd_utils/template.pptx")
class SynthesizedStatements(unittest.TestCase):
    def deck(self, synthesized: bool):
        import entity_trial
        from fdd_utils.agent import book as B
        from fdd_utils.workbook.statements import synthesize_balance_sheet_and_income_statement
        tmp = tempfile.mkdtemp(prefix="overview_unit_")
        try:
            copy = Path(tmp) / "flash.xlsx"
            shutil.copyfile(WORKBOOK, copy)
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                work = B.open_book(str(copy), model=entity_trial.ScriptedWriter("flash"), model_name="scripted-flash")
                source = work.source
                if synthesized:
                    source.financials_sheet = None
                    source.bs_is_results = synthesize_balance_sheet_and_income_statement(source.dfs, source.mappings)
                frame = source.bs_is_results["balance_sheet"].copy()
                result = B.run_book(work, issues_dir=None, out_path=str(Path(tmp) / "book.pptx"))
            return first_table(result.deck_path), frame
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_page_one_says_thousands_and_shows_thousands_when_there_is_no_sheet_to_read_a_unit_from(self):
        table, frame = self.deck(synthesized=True)
        self.assertTrue(table, "no table on page 1")
        corner_row = next((row for row in table if row[0] in ("人民币千元", "CNY'000", "Description")), None)
        self.assertIsNotNone(corner_row, "no header row with a unit cell")
        self.assertIn(corner_row[0], ("人民币千元", "CNY'000"), "the header row kept the frame's column name")
        cells = {text for row in table for text in row}
        row = frame[frame["Description"].astype(str).str.strip() == "Total assets"]
        if not row.empty:                                   # the frame is in yuan; the deck shows it in thousands
            last = float(row.iloc[0][[c for c in frame.columns if c != "Description"][-1]])
            self.assertIn(f"{round(last / 1000):,}", cells, "the figure was not divided by 1000")


if __name__ == "__main__":
    unittest.main()
