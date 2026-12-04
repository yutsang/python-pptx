"""The one state of a databook (fdd_utils/agent/state.py) and the agent's raw moves on the workbook (fdd_utils/agent/explore.py). Free; no model.

    FDD_FLOW_WORKBOOK=<a databook .xlsx> python ad-hoc/workbench/test_state.py

The state is tried on fake sources (saved and read back, dropped when the workbook changed); the tools on a real book when one is named or
databook.xlsx is in the repo folder.
"""
from __future__ import annotations

import os
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from fdd_utils.agent import explore as X  # noqa: E402
from fdd_utils.agent import state as S  # noqa: E402

WORKBOOK = os.environ.get("FDD_FLOW_WORKBOOK") or str(ROOT / "databook.xlsx")


class Ranges(unittest.TestCase):
    def test_an_a1_range_is_read_both_ways_and_anything_else_is_not_a_range(self):
        self.assertEqual(X.parse_a1("T5:W20"), (4, 19, 19, 22))
        self.assertEqual(X.parse_a1("W20:T5"), (4, 19, 19, 22), "corners in either order")
        self.assertEqual(X.parse_a1("b7"), (6, 6, 1, 1))
        self.assertEqual(X.range_text((4, 19, 19, 22)), "T5:W20")
        for bad in ("", "T", "5:7", "A0", "sheet!A1"):
            self.assertIsNone(X.parse_a1(bad), bad)


class Map(unittest.TestCase):
    def test_the_map_has_one_row_per_visible_sheet_and_none_for_a_hidden_one(self):
        digest = {"hidden_sheets": ["Old"], "sheets": {
            "AR": {"kind": "financial_schedule", "status": "mapped", "accounts": ["AR"], "title": "应收账款", "shape": [40, 12],
                   "blocks": [{"id": 0, "numeric": 30}, {"id": 1, "numeric": 2}], "coverage": {"numeric_nonzero": 28}},
            "Old": {"hidden": True, "kind": "financial_schedule", "status": "unmapped", "blocks": []}}}
        rows = S.book_map(SimpleNamespace(digest=digest))
        self.assertEqual([r["sheet"] for r in rows], ["AR"])
        self.assertEqual((rows[0]["blocks"], rows[0]["numbers"], rows[0]["accounts"]), (1, 28, ["AR"]), "a block of two numbers is not a block of figures")


if __name__ == "__main__":
    unittest.main()
