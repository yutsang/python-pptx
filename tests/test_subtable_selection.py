"""Which accounts get a table in the deck (pptx/helpers._select_presentation_tables, 2026-12-09): tiers, the never list, the lines that are not a
tail, the size of an account in its statement, the cap of three. Synthetic tables only; the real books were run through it by hand when the
rule was written (four books: 0 to 2 tables a deck, the revenue and cost breakdowns where there are any, never the tax lines or the finance
cost), which is the shape of the two reference reports.

    python -m unittest tests.test_subtable_selection
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from fdd_utils.pptx import helpers as H  # noqa: E402
from fdd_utils.workbook.schedules import _nest_component_rows  # noqa: E402

P = "2025-12-31"


def table(*amounts, total=None):
    """A breakdown of lines with one period; total defaults to their sum."""
    rows = [{"label": f"line {i}", "values": {P: v}} for i, v in enumerate(amounts)]
    return {"periods": [P], "rows": rows, "total_row": {"label": "合计", "values": {P: sum(amounts) if total is None else total}}}


def item(key, statement):
    return {"mapping_key": key, "account_name": key, "_statement_type": statement}


def select(candidates, totals=None, **settings):
    kept, dropped = H._select_presentation_tables(candidates, {"presentation_tables": settings}, totals)
    return [i["mapping_key"] for i, _t in kept], {i["mapping_key"]: why for i, why in dropped}


BIG = 400_000.0      # a substantial line of an account of a few million


class Tiers(unittest.TestCase):
    def test_revenue_and_cost_need_three_substantial_lines_and_nothing_else(self):
        self.assertEqual(select([(item("OI", "IS"), table(BIG, BIG, BIG))])[0], ["OI"])
        kept, why = select([(item("OI", "IS"), table(BIG, BIG))])
        self.assertEqual(kept, [])
        self.assertIn("2 substantial", why["OI"])

    def test_the_tail_is_not_counted_so_a_long_list_of_small_lines_is_not_a_table(self):
        # 管理费用 as it was drawn: eleven lines of a few thousand yuan, 20.5万 in all
        small = table(*([18_000.0] * 11) + [7_000.0])
        kept, why = select([(item("GA", "IS"), small)], {"revenue": 5_000_000.0, "cost": 4_000_000.0})
        self.assertEqual(kept, [])
        self.assertIn("0 substantial", why["GA"])
        # three large lines and eight small ones: the three are what counts
        self.assertEqual(select([(item("OC", "IS"), table(BIG, BIG, BIG, *([9_000.0] * 8)))])[0], ["OC"])

    def test_a_line_under_three_percent_of_the_account_is_a_tail_even_when_it_is_over_the_floor(self):
        # one 150M line and many of 4M: each of the small ones is over 50,000 and under 3% of 190M
        big_and_tail = table(150_000_000.0, *([4_000_000.0] * 10))
        kept, why = select([(item("OP", "BS"), big_and_tail)], {"liabilities": 300_000_000.0})
        self.assertEqual(kept, [])
        self.assertIn("1 substantial", why["OP"])

    def test_the_accounts_that_are_never_a_table_are_not_even_with_many_large_lines(self):
        many = table(*([BIG] * 6))
        for key in ("Tax and Surcharges", "Tax payable", "Fin Exp", "Cash", "Prepayments", "Other CL"):
            kept, why = select([(item(key, "IS"), many)])
            self.assertEqual(kept, [], key)
            self.assertIn("never", why[key])

    def test_an_account_in_no_tier_gets_no_table_and_the_reason_names_the_tiers(self):
        kept, why = select([(item("Advances", "BS"), table(*([BIG] * 6)))])
        self.assertEqual(kept, [])
        self.assertIn("no tier", why["Advances"])
        self.assertIn("OI", why["Advances"])

    def test_the_never_list_can_be_set(self):
        # leaving 财务费用 off the list does not put it in a tier: it still has none
        kept, why = select([(item("Fin Exp", "IS"), table(*([BIG] * 6)))], never=[])
        self.assertEqual(kept, [])
        self.assertIn("no tier", why["Fin Exp"])
        # and listing a tier 1 account takes it out
        kept, why = select([(item("OI", "IS"), table(BIG, BIG, BIG))], never=["OI"])
        self.assertEqual(kept, [])
        self.assertIn("never", why["OI"])


class Size(unittest.TestCase):
    AP = table(*([2_000_000.0] * 6))             # 12M

    def test_a_payable_is_a_table_only_when_it_is_a_share_of_the_liabilities(self):
        self.assertEqual(select([(item("AP", "BS"), self.AP)], {"liabilities": 100_000_000.0})[0], ["AP"])        # 12%
        kept, why = select([(item("AP", "BS"), self.AP)], {"liabilities": 1_000_000_000.0})                        # 1.2%
        self.assertEqual(kept, [])
        self.assertIn("liabilities", why["AP"])
        self.assertIn("share_balance", why["AP"])

    def test_a_receivable_is_read_against_the_assets_and_not_the_liabilities(self):
        ar = table(*([2_000_000.0] * 6))
        self.assertEqual(select([(item("AR", "BS"), ar)], {"assets": 100_000_000.0, "liabilities": 1_000_000_000.0})[0], ["AR"])
        self.assertEqual(select([(item("AR", "BS"), ar)], {"assets": 1_000_000_000.0, "liabilities": 100_000_000.0})[0], [])

    def test_an_expense_is_read_against_revenue_or_cost_whichever_it_reaches(self):
        ga = table(*([300_000.0] * 5))            # 1.5M
        self.assertEqual(select([(item("GA", "IS"), ga)], {"revenue": 20_000_000.0, "cost": 10_000_000.0})[0], ["GA"])      # 15% of cost
        kept, why = select([(item("GA", "IS"), ga)], {"revenue": 20_000_000.0, "cost": 30_000_000.0})                        # 7.5%, 5%
        self.assertEqual(kept, [])
        self.assertIn("share_income", why["GA"])

    def test_without_the_statements_the_lines_are_the_only_test_and_the_share_settings_are_not_applied(self):
        self.assertEqual(select([(item("AP", "BS"), self.AP)])[0], ["AP"])
        self.assertEqual(select([(item("AP", "BS"), self.AP)], {})[0], ["AP"])

    def test_fixed_assets_need_neither_the_share_nor_five_lines(self):
        self.assertEqual(select([(item("NCA", "BS"), table(*([BIG] * 4)))], {"assets": 10 ** 12})[0], ["NCA"])
        self.assertEqual(select([(item("NCA", "BS"), table(*([BIG] * 3)))])[0], [])


class Cap(unittest.TestCase):
    def setUp(self):
        self.pool = [(item("AR", "BS"), table(*([BIG] * 6))), (item("NCA", "BS"), table(*([BIG] * 4))),
                     (item("OI", "IS"), table(BIG, BIG, BIG)), (item("OC", "IS"), table(BIG, BIG, BIG))]

    def test_three_a_deck_by_tier_and_the_rest_say_why(self):
        kept, why = select(self.pool)
        self.assertEqual(sorted(kept), ["NCA", "OC", "OI"])
        self.assertIn("max_per_deck=3", why["AR"])

    def test_the_statements_own_reading_order_is_kept_not_the_ranking(self):
        kept, _why = select(self.pool)
        self.assertEqual(kept, ["NCA", "OI", "OC"])

    def test_max_per_deck_is_a_setting_and_zero_draws_none(self):
        self.assertEqual(len(select(self.pool, max_per_deck=4)[0]), 4)
        kept, why = select(self.pool, max_per_deck=0)
        self.assertEqual(kept, [])
        self.assertEqual(set(why), {"AR", "NCA", "OI", "OC"})

    def test_the_lines_a_table_needs_are_settings_too(self):
        self.assertEqual(select([(item("OI", "IS"), table(BIG, BIG))], min_rows=2)[0], ["OI"])
        self.assertEqual(select([(item("AR", "BS"), table(*([BIG] * 4)))], min_rows_conditional=4)[0], ["AR"])
        self.assertEqual(select([(item("OI", "IS"), table(30_000.0, 30_000.0, 30_000.0))], row_floor=10_000.0)[0], ["OI"])

    def test_the_deck_level_pass_tags_every_account_and_hands_the_statements_to_the_test(self):
        ap, oi = item("AP", "BS"), item("OI", "IS")
        for account, tbl in ((ap, table(*([2_000_000.0] * 6))), (oi, table(BIG, BIG, BIG))):
            account["financial_data"] = pd.DataFrame({"x": [1]})
            account["financial_data"].attrs["presentation_detail_table"] = tbl
        rejected = H._select_deck_subtables([("BS", [ap]), ("IS", [oi])], {"presentation_tables": {}}, {"liabilities": 10 ** 10})
        self.assertFalse(ap[H._SUBTABLE_DECISION_KEY])
        self.assertTrue(oi[H._SUBTABLE_DECISION_KEY])
        self.assertEqual([i["mapping_key"] for i, _why in rejected], ["AP"])


class Totals(unittest.TestCase):
    def test_the_totals_are_the_largest_figure_of_the_line_over_its_periods(self):
        bs = pd.DataFrame({"Description": ["流动资产合计", "资产总计", "Total liabilities", "未分配利润"],
                           "2024-12-31": [10.0, 100.0, 60.0, 5.0], "2025-12-31": [20.0, -150.0, 40.0, 7.0]})
        is_ = pd.DataFrame({"Description": ["营业收入：", "Operating cost", "管理费用"], "2024-12-31": [0.0, -30.0, -5.0],
                            "2025-12-31": [80.0, -45.0, -6.0]})
        self.assertEqual(H.statement_totals({"balance_sheet": bs, "income_statement": is_}),
                         {"assets": 150.0, "liabilities": 60.0, "revenue": 80.0, "cost": 45.0})

    def test_a_line_the_statement_does_not_carry_is_absent_and_a_missing_statement_is_nothing(self):
        bs = pd.DataFrame({"Description": ["资产总计"], "2025-12-31": [100.0]})
        self.assertEqual(H.statement_totals({"balance_sheet": bs, "income_statement": None}), {"assets": 100.0})
        self.assertEqual(H.statement_totals(None), {})
        self.assertEqual(H.statement_totals({}), {})


class Levels(unittest.TestCase):
    """Which lines of a breakdown stand under which. The hand-over of 671045f, F14: a parent of four children took the first three, 2% being near enough, and the
    fourth was printed again beside it."""

    def nested(self, *lines):
        rows = [{"label": name, "values": dict(zip(("2023", "2024", "2025", "6M26"), values))} for name, *values in lines]
        return [(row["label"], [c["label"] for c in row["children"] or []]) for row in _nest_component_rows(rows, 0.02)]

    def test_the_last_small_child_stays_under_its_parent(self):
        four = [("Buildings", 7000, 7070, 7140, 3530), ("Land", 2000, 2020, 2040, 1010), ("Lease", 950, 959, 969, 480), ("Other", 50, 51, 51, 30)]
        after = ("Repairs", 3000, 3100, 3050, 1200)
        self.assertEqual(self.nested(("Depreciation", 10000, 10100, 10200, 5050), *four, after), [("Depreciation", ["Buildings", "Land", "Lease", "Other"]), ("Repairs", [])])
        # where nothing comes to the parent to the yuan, the run that leaves the least over
        self.assertEqual(self.nested(("Depreciation", 10014, 10114, 10310, 5088), *four, after), [("Depreciation", ["Buildings", "Land", "Lease", "Other"]), ("Repairs", [])])

    def test_what_is_beside_a_parent_stays_beside_it(self):
        three = [("Buildings", 7000, 7070, 7140, 3530), ("Land", 2000, 2020, 2040, 1010), ("Lease", 1000, 1010, 1020, 510)]
        self.assertEqual(self.nested(("Depreciation", 10000, 10100, 10200, 5050), *three, ("Stamp duty", 40, 41, 42, 20), ("Repairs", 3000, 3100, 3050, 1200)),
                         [("Depreciation", ["Buildings", "Land", "Lease"]), ("Stamp duty", []), ("Repairs", [])])
        self.assertEqual(self.nested(("Services", 5000, 5100, 5200, 2600), ("Utilities", 900, 910, 950, 400), ("Repairs", 3000, 3100, 3050, 1200)),
                         [("Services", []), ("Utilities", []), ("Repairs", [])])


if __name__ == "__main__":
    unittest.main()
