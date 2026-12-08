"""The dataframe variants process_workbook_data builds (2026-12-08, the speed work order, items B and C).

    python ad-hoc/workbench/test_variants_build.py

Before: six variants were built for every tab, then six again when Financials changed a total, and three steps of each build copied a
frame the build had just copied (a copy of a frame whose attrs hold other frames copies those too). Only four variants are returned.
Now the primary variant is built first (the authority step reads it), the other three once the totals are settled, and the three steps
take copy=False from the builder, which owns the frame. The output is the same: checked against the code before the change on four real
books (every returned table, its columns, index, values and attrs) when it was written; the tests here hold the reasons it can be.
The first group needs no workbook; the others use FDD_FLOW_WORKBOOK or databook.xlsx in the repo folder and are skipped without one.
"""
from __future__ import annotations

import copy
import hashlib
import json
import os
import sys
import unittest
from pathlib import Path
from unittest import mock

import pandas as pd

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from fdd_utils.financial_display_format import add_language_display_columns, handle_retained_earnings  # noqa: E402
from fdd_utils.workbook.databook import filter_detail_accounts, filter_zero_value_rows  # noqa: E402

WORKBOOK = os.environ.get("FDD_FLOW_WORKBOOK") or str(ROOT / "databook.xlsx")


def canon(x, depth=0):
    """A frame, a dict or a list as something comparable: columns, index, every value as text, and the attrs the same way (frames in them too)."""
    if depth > 12:
        return "<deep>"
    if isinstance(x, pd.DataFrame):
        return {"__df__": [list(map(str, x.columns)), list(map(str, x.index)), [[str(v) for v in row] for row in x.to_numpy(dtype=object).tolist()],
                           canon(dict(x.attrs), depth + 1)]}
    if isinstance(x, dict):
        return {str(k): canon(v, depth + 1) for k, v in sorted(x.items(), key=lambda kv: str(kv[0]))}
    if isinstance(x, (list, tuple)):
        return [canon(v, depth + 1) for v in x]
    if x is None or isinstance(x, (bool, int, float, str)):
        return x
    return repr(x)


def digest(x) -> str:
    return hashlib.sha256(json.dumps(canon(x), sort_keys=True, default=str, ensure_ascii=False).encode()).hexdigest()[:16]


def frame() -> pd.DataFrame:
    """A tab as the builder meets it: a description column, the bookkeeping row index, two periods, and attrs that hold another frame."""
    df = pd.DataFrame({"Description": ["Cash at bank", "  Sub item", "Detail_part", "Retained earnings", "Quiet line", "Total"],
                       "__source_row_idx": [3, 4, 5, 6, 7, 8],
                       "2025-12-31": [1_200_000.0, 300_000.0, 20_000.0, -5_000_000.0, 0.0, 1_220_000.0],
                       "2024-12-31": [1_000_000.0, 100_000.0, 0.0, -4_000_000.0, 0.0, 1_000_000.0]})
    df.attrs.update({
        "row_types_by_description": {"Total": "total", "Sub item": "breakdown"},
        "any_period_nonzero_by_description": {"Quiet line": False, "Cash at bank": True},
        "integrity": {"statement_type": "BS"},
        "prompt_analysis_df": pd.DataFrame({"x": [1, 2]}),
    })
    return df


class CopyFlag(unittest.TestCase):
    def test_each_step_gives_the_same_frame_with_or_without_the_copy(self):
        for name, step in {
            "zero rows": lambda d, **k: filter_zero_value_rows(d, **k),
            "detail accounts": lambda d, **k: filter_detail_accounts(d, **k),
            "language columns": lambda d, **k: add_language_display_columns(d, "Eng", **k),
            "language columns, Chinese": lambda d, **k: add_language_display_columns(d, "Chi", **k),
            "retained earnings": lambda d, **k: handle_retained_earnings(d, "Eng", **k),
        }.items():
            with self.subTest(name):
                self.assertEqual(digest(step(frame())), digest(step(frame(), copy=False)))

    def test_the_steps_chained_as_the_builder_chains_them_give_the_same_frame(self):
        def chain(**kw):
            d = frame().copy()
            d = filter_zero_value_rows(d, **kw)
            d = filter_detail_accounts(d, **kw)
            return add_language_display_columns(d, "Eng", **kw)
        self.assertEqual(digest(chain()), digest(chain(copy=False)))

    def test_the_two_filters_leave_the_frame_they_were_given_alone_even_without_the_copy(self):
        for name, step in {"zero rows": filter_zero_value_rows, "detail accounts": filter_detail_accounts}.items():
            with self.subTest(name):
                given = frame()
                before = digest(given)
                step(given, copy=False)
                self.assertEqual(digest(given), before)

    def test_with_the_default_the_frame_given_is_never_written_to(self):
        for name, step in {"language columns": lambda d: add_language_display_columns(d, "Eng"),
                           "retained earnings": lambda d: handle_retained_earnings(d, "Eng"),
                           "zero rows": filter_zero_value_rows, "detail accounts": filter_detail_accounts}.items():
            with self.subTest(name):
                given = frame()
                before = digest(given)
                step(given)
                self.assertEqual(digest(given), before)

    def test_without_the_copy_the_language_columns_are_added_to_the_frame_given(self):
        given = frame()
        out = add_language_display_columns(given, "Eng", copy=False)
        self.assertIs(out, given)
        self.assertIn("2025-12-31_formatted", given.columns)
        self.assertIn("display_unit_label", given.attrs)


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK) or databook.xlsx in the repo folder")
class OnARealBook(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import warnings
        warnings.filterwarnings("ignore")
        from fdd_utils.workbook import extract_normalized_data_from_excel
        cls.normalized, cls.sheets, _, cls.language, _ = extract_normalized_data_from_excel(
            databook_path=WORKBOOK, entity_name="", mode="All", mapping_overrides=None, layout_overrides=None)

    SPECS = [{"name": f"{view}_{variant}", "variant": variant, "filter_details": details, "keep_zero_rows": False}
             for view, details in (("display", False), ("detail", True)) for variant in ("original", "default", "analysis")]

    def build(self, specs):
        from fdd_utils.workbook.databook import build_dataframe_variants_from_normalized_results
        return build_dataframe_variants_from_normalized_results(
            normalized_results=self.normalized, workbook_list=self.sheets, report_language=self.language, variant_specs=specs)

    def test_a_variant_built_alone_is_the_one_built_with_the_others(self):
        together = self.build(self.SPECS)
        for spec in self.SPECS:
            with self.subTest(spec["name"]):
                alone = self.build([spec])
                self.assertEqual(digest(alone[spec["name"]]), digest(together[spec["name"]]))

    def test_building_does_not_change_what_it_is_built_from(self):
        before = digest({k: v for k, v in self.normalized.items()})
        self.build(self.SPECS)
        self.assertEqual(digest({k: v for k, v in self.normalized.items()}), before)

    def counted(self, empty_analysis=False):
        import fdd_utils.workbook.flow as flow
        real = flow.build_dataframe_variants_from_normalized_results
        names = []

        def counting(**kwargs):
            specs = kwargs["variant_specs"]
            names.append([s["name"] for s in specs])
            if empty_analysis and [s["name"] for s in specs] == ["detail_analysis"]:
                return {"detail_analysis": {"dfs": {}, "workbook_list": []}}
            return real(**kwargs)

        patch = mock.patch.object(flow, "build_dataframe_variants_from_normalized_results", side_effect=counting)
        patch.start()
        self.addCleanup(patch.stop)
        return names

    def process(self):
        from fdd_utils.agent.session import find_financials_sheet
        from fdd_utils.workbook import process_workbook_data
        return process_workbook_data(temp_path=WORKBOOK, entity_name="", selected_sheet=find_financials_sheet(WORKBOOK))

    def test_only_the_variants_that_are_returned_are_built_and_the_second_round_is_the_primary_alone(self):
        names = self.counted()
        state = self.process()
        flat = [n for group in names for n in group]
        self.assertNotIn("display_analysis", flat)
        self.assertNotIn("detail_default", flat, "detail_default only stands in when the analysis variant is empty")
        self.assertEqual(sorted(set(flat)), ["detail_analysis", "detail_original", "display_default", "display_original"])
        self.assertIn(len(flat), (4, 5), "the primary once more only when Financials changed a total (4 and 5, it was 6 and 12)")
        self.assertEqual(names[0], ["detail_analysis"])
        self.assertEqual(sorted(names[-1]), ["detail_original", "display_default", "display_original"])
        self.assertEqual(len(flat) == 5, bool(state["financials_authority"]))
        self.assertTrue(state["dfs"] and state["dfs_variants"]["original"] and state["display_dfs"] and state["display_dfs_original"])

    def test_when_the_analysis_variant_is_empty_the_default_one_stands_in(self):
        names = self.counted(empty_analysis=True)
        state = self.process()
        flat = [n for group in names for n in group]
        self.assertIn("detail_default", flat)
        self.assertTrue(state["dfs"], "the frames the agent reads are the default variant's")
        default = self.build([s for s in self.SPECS if s["name"] == "detail_default"])["detail_default"]
        self.assertEqual(list(state["dfs"]), default["workbook_list"])


if __name__ == "__main__":
    unittest.main()
