"""Free regression checks for real worksheet source inputs; no provider/OCR calls.

Run: .venv/bin/python ad-hoc/workbench/test_same_tab_support.py
"""
from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

import pandas as pd

from fdd_utils.workbook.schedules import _extract_adjacent_detail_columns, normalize_financial_schedule
from fdd_utils.workbook.supporting import collect_source_inputs, find_same_tab_candidates, read_block


P1 = "2024-12-31"
P2 = "2025-12-31"


class RightHandBoundary(unittest.TestCase):
    def scan(self, raw, max_columns=10):
        return _extract_adjacent_detail_columns(
            raw, "Receivables", 0, [{"col_idx": 3}], 1, 2, 3, len(raw), max_columns=max_columns)

    def test_ten_columns_scan_the_last_row_not_a_sample(self):
        grid = [[None] * 16 for _ in range(150)]
        for c in range(4, 15):
            grid[-1][c] = f"late note {c}"
        found = self.scan(pd.DataFrame(grid))
        self.assertEqual([c["col_idx"] for c in found], list(range(4, 14)))
        self.assertEqual([c["col_idx"] for c in self.scan(pd.DataFrame(grid), 50)], list(range(4, 14)))
        self.assertEqual(len(self.scan(pd.DataFrame(grid), 2)), 2)

    def test_first_wholly_empty_column_ends_the_scan(self):
        grid = [[None] * 10 for _ in range(150)]
        grid[-1][4] = "late note"
        grid[3][5] = pd.NA
        grid[4][5] = "   "
        grid[-1][6] = "separate block, not a remark"
        self.assertEqual([c["col_idx"] for c in self.scan(pd.DataFrame(grid))], [4])

    def test_header_only_column_is_not_an_empty_separator_and_zero_is_filled(self):
        grid = [[None] * 10 for _ in range(150)]
        grid[2][4] = "Remark"
        grid[-1][5] = 0
        grid[-1][7] = "past the separator"
        self.assertEqual([c["col_idx"] for c in self.scan(pd.DataFrame(grid))], [4, 5])

    def test_normalized_source_inputs_keep_unlabelled_rhs_cells_with_coordinates(self):
        grid = [[None] * 8 for _ in range(130)]
        grid[0][0] = "Receivables"
        grid[1][1:4] = ["Audited", None, "Indicative adjusted"]
        grid[2][0:4] = ["CNY'000", P1, P2, P2]
        grid[3][0:4] = ["Customer A", 40, 45, 60]
        grid[4][0:4] = ["Customer B", 20, 25, 40]
        grid[-1][0:4] = ["Total", 60, 70, 100]
        grid[100][4] = "note on an otherwise empty main-table row"
        grid[-1][4] = "note on the very last table row"
        grid[-1][6] = "unrelated text beyond blank F"
        result = normalize_financial_schedule("", "AR", sheet_df=pd.DataFrame(grid))
        attrs = result["projection_df"].attrs
        source = attrs["source_inputs"]
        self.assertEqual([c["col_idx"] for c in attrs["adjacent_detail_columns"]], [4])
        self.assertEqual({c["cell"] for c in source["adjacent_cells"]}, {"E101", "E130"})
        self.assertEqual(source["adjacent_range"]["source"], "'AR'!E1:E130")
        self.assertTrue(any(c["text"] == grid[-1][6] for b in source["supporting_candidates"] for c in b["cells"]))
        self.assertEqual(attrs["integrity"]["effective_stage"], "Indicative adjusted")
        self.assertEqual(float(result["projection_df"].iloc[-1, -1]), 100_000)
        self.assertNotIn("supporting_candidates", attrs)

    def test_duplicate_financial_measure_is_not_misread_as_rhs(self):
        grid = [[None] * 8 for _ in range(7)]
        grid[0][0] = "Receivables"
        grid[1][1:4] = ["Audited", "Indicative adjusted", None]
        grid[2][0:4] = ["CNY'000", P2, P2, P2]
        grid[3][0:4] = ["Customer A", 50, 60, 60]
        grid[4][0:4] = ["Customer B", 30, 40, 40]
        grid[5][0:4] = ["Total", 80, 100, 100]
        grid[5][4] = "real RHS note"
        result = normalize_financial_schedule("", "AR", sheet_df=pd.DataFrame(grid))
        attrs = result["projection_df"].attrs
        self.assertEqual([c["col_idx"] for c in attrs["adjacent_detail_columns"]], [4])
        self.assertEqual(attrs["main_source_region"][-1], 3)
        self.assertEqual(float(result["projection_df"].iloc[-1, -1]), 100_000)

    def test_title_only_rhs_cell_counts_for_whole_table_height(self):
        grid = [[None] * 8 for _ in range(7)]
        grid[0][0] = "Receivables"
        grid[0][4] = "RHS heading above the stage row"
        grid[1][1:4] = ["Audited", None, "Indicative adjusted"]
        grid[2][0:4] = ["CNY'000", P1, P2, P2]
        grid[3][0:4] = ["Customer A", 40, 45, 60]
        grid[4][0:4] = ["Customer B", 20, 25, 40]
        grid[5][0:4] = ["Total", 60, 70, 100]
        result = normalize_financial_schedule("", "AR", sheet_df=pd.DataFrame(grid))
        attrs = result["projection_df"].attrs
        self.assertEqual([c["col_idx"] for c in attrs["adjacent_detail_columns"]], [4])
        self.assertIn("E1", {c["cell"] for c in attrs["source_inputs"]["adjacent_cells"]})

    def test_transposed_rollforward_never_claims_synthetic_coordinates_are_sheet_cells(self):
        raw = pd.DataFrame([
            ["Asset", None, None],
            ["CNY'000", "Buildings", "Equipment"],
            ["Carrying amounts", None, None],
            [P1, 100, 20],
            [P2, 90, 15],
        ])
        result = normalize_financial_schedule("", "Assets", sheet_df=raw)
        attrs = result["projection_df"].attrs
        source = attrs["source_inputs"]
        self.assertIsNone(source["main_table"])
        self.assertTrue(source["requires_main_range_binding"])
        self.assertNotIn("main_source_region", attrs)
        cells = [c for b in source["supporting_candidates"] for c in b["cells"]]
        self.assertTrue(any(c["cell"] == "C5" and c["number"] == 15 for c in cells))
        self.assertTrue(all(c["sheet"] == "Assets" for c in cells))

    def test_string_inference_has_the_same_rhs_boundary(self):
        try:
            pd.get_option("future.infer_string")
        except pd.errors.OptionError:
            self.skipTest("pandas has no future.infer_string option")
        with pd.option_context("future.infer_string", True):
            raw = pd.DataFrame([[None] * 9 for _ in range(100)])
            raw.iat[99, 4] = "late note"
            raw.iat[99, 6] = "separate note"
            self.assertEqual([c["col_idx"] for c in self.scan(raw)], [4])


class SameBoundTabCandidates(unittest.TestCase):
    @staticmethod
    def put_table(grid, row, col, title, rows=3, columns=2):
        grid[row][col] = title
        grid[row + 1][col:col + columns + 1] = ["Item"] + [f"Measure {i}" for i in range(columns)]
        for i in range(rows):
            grid[row + 2 + i][col:col + columns + 1] = [f"Component {i}"] + [10 + i + j for j in range(columns)]

    def test_every_location_and_no_top_four_or_top_twentyfive_budget(self):
        grid = [[None] * 55 for _ in range(220)]
        self.put_table(grid, 1, 0, "Above the main schedule")
        self.put_table(grid, 40, 0, "Left of the main schedule")
        self.put_table(grid, 40, 20, "Adjacent supporting table")
        self.put_table(grid, 40, 24, "Separate table across a blank column")
        self.put_table(grid, 80, 5, "Long supporting table", rows=45, columns=8)
        self.put_table(grid, 180, 40, "Far below and far right")
        raw = pd.DataFrame(grid)
        found = find_same_tab_candidates(raw, [(35, 55, 6, 9)], sheet_name="Bound tab", periods=[P1, P2])
        tables = [b for b in found if b["table"]]
        self.assertEqual(len(tables), 6)
        long = next(b for b in tables if b["title"] == "Long supporting table")
        self.assertEqual(len(long["table"]["rows"]), 45)
        self.assertEqual(len(long["table"]["columns"]), 8)
        self.assertTrue(any(b["where"] == "AO181:AQ185" for b in tables))
        self.assertTrue(all(b["sheet"] == "Bound tab" for b in found))
        self.assertTrue(all(b["requires_binding"] and not b["eligible_as_account_detail"] for b in found))
        self.assertEqual({b["title"] for b in tables if b["where"].startswith(("U", "Y"))},
                         {"Adjacent supporting table", "Separate table across a blank column"})

    def test_one_blank_row_keeps_two_blocks_disjoint(self):
        grid = [[None] * 5 for _ in range(15)]
        self.put_table(grid, 0, 0, "First")
        self.put_table(grid, 6, 0, "Second")
        found = find_same_tab_candidates(pd.DataFrame(grid), [], sheet_name="Own", periods=[P2])
        self.assertEqual([b["where"] for b in found], ["A1:C5", "A7:C11"])

    def test_adjusted_stage_wins_in_parsed_table_but_all_source_cells_remain(self):
        grid = [[None] * 8 for _ in range(7)]
        grid[0][0] = "Adjusted supporting view"
        grid[1][0:4] = ["Item", "Mgt acc", "Audited", "Indicative adjusted"]
        grid[2][1:4] = [P2, P2, P2]
        grid[3][0:4] = ["Customer A", 60, 65, 70]
        grid[4][0:4] = ["Customer B", 40, 45, 50]
        grid[5][0:4] = ["Total", 100, 110, 120]
        found = find_same_tab_candidates(pd.DataFrame(grid), [], sheet_name="O'Brien", periods=[P2], multiplier=1000)
        self.assertEqual(len(found), 1)
        block = found[0]
        self.assertEqual([c["stage"] for c in block["table"]["columns"]], ["Indicative adjusted"])
        self.assertEqual(block["table"]["rows"][-1]["values"], {3: 120_000})
        self.assertIn("B6", {c["cell"] for c in block["cells"]})
        self.assertEqual(block["provenance"]["source"], "'O''Brien'!A1:D6")
        self.assertEqual(block["binding_status"], "candidate")

    def test_other_entity_and_text_only_notes_are_not_silently_promoted(self):
        grid = [[None] * 12 for _ in range(15)]
        self.put_table(grid, 0, 0, "Unrelated - Other Company")
        grid[10][10] = "A preparer's explanation without a numeric table"
        found = find_same_tab_candidates(pd.DataFrame(grid), [], sheet_name="Bound", periods=[P2], entity="Own Group")
        self.assertTrue(next(b for b in found if b["table"])["other_entity"])
        note = next(b for b in found if b["table"] is None)
        self.assertEqual(note["where"], "K11:K11")
        self.assertTrue(all(not b["eligible_as_account_detail"] for b in found))

    def test_excluded_main_cells_never_appear_in_candidates(self):
        grid = [[None] * 8 for _ in range(7)]
        self.put_table(grid, 0, 0, "Main")
        grid[3][5] = "Separate note"
        found = find_same_tab_candidates(pd.DataFrame(grid), [(0, 4, 0, 2)], sheet_name="Bound", periods=[P2])
        self.assertEqual([b["where"] for b in found], ["F4:F4"])
        self.assertEqual([c["cell"] for b in found for c in b["cells"]], ["F4"])

    def test_legacy_read_block_default_limits_are_unchanged(self):
        grid = [[None] * 10 for _ in range(50)]
        self.put_table(grid, 0, 0, "Long", rows=45, columns=8)
        raw = pd.DataFrame(grid)
        legacy = read_block(raw, (0, 46, 0, 8), periods=[P2], multiplier=1)
        complete = read_block(raw, (0, 46, 0, 8), periods=[P2], multiplier=1, max_rows=None, max_columns=None)
        self.assertEqual((len(legacy["rows"]), len(legacy["columns"])), (25, 6))
        self.assertEqual((len(complete["rows"]), len(complete["columns"])), (45, 8))


class RealWorkbookA(unittest.TestCase):
    @unittest.skipUnless((ROOT / "real-book-a.databook.xlsx").is_file(), "real workbook unavailable")
    def test_ar_blank_w_is_a_separator_not_a_bridge_to_x_or_ah(self):
        from fdd_utils.workbook.inspector import load_workbook_frames, profile_workbook
        book = str(ROOT / "real-book-a.databook.xlsx")
        raw = load_workbook_frames(book)["AR"]
        result = normalize_financial_schedule(book, "AR", profile=profile_workbook(book)["AR"], sheet_df=raw)
        attrs = result["projection_df"].attrs
        self.assertEqual(attrs["adjacent_detail_columns"], [])
        source = attrs["source_inputs"]
        self.assertTrue(any(c["cell"] == "AH13" for b in source["supporting_candidates"] for c in b["cells"]))
        self.assertTrue(all(b["sheet"] == "AR" and b["requires_binding"] for b in source["supporting_candidates"]))
        before = result["projection_df"].copy()
        rebuilt = collect_source_inputs(raw, attrs)
        self.assertEqual(rebuilt, source)
        pd.testing.assert_frame_equal(before, result["projection_df"])
        self.assertEqual(attrs["integrity"]["effective_stage"], "Indicative adjusted")


if __name__ == "__main__":
    unittest.main(verbosity=2)
