"""The QoE and NAV tables as evidence contracts, and what the verifier makes of sentences written about them (2026-12-14, agent.nav_qoe). Free, no model.

    python ad-hoc/workbench/test_bridge_contract.py

The tables are built by hand here (every label and figure is made up, and consistent: the lines add up to the total, the way a bridge does). What this holds: a
column header is read as the period it ends; the unit makes the figures yuan; only the rows a reader sees are facts; the starting line and the adjustments are the
components of the last total and the lines under it are support, not detail; a hidden row that holds a figure makes the drawn lines not add up and the contract says
so; a table that cannot be read as periods, has no unit, is not in yuan or has no total is blocked with the reason; the person's remarks are notes; and the
verifier, which is the repo's own, passes a right sentence about such a table and refuses a wrong figure, a reason nothing supports and a movement across periods of
different length. The last group is the measurement of 2026-12-14 that found the English amounts must be written the house way (CNY1.23 million, CNY40k) and the
period before its amount; it pins what the verifier does with these tables so that a change to it that breaks the pages is seen.
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

from fdd_utils.ai import bridge_contract as BC  # noqa: E402
from fdd_utils.ai import claims as CL  # noqa: E402
from fdd_utils.workbook import bridges as B  # noqa: E402

COLS = list("DEF")


def row(n, label, values, kind="line", fmt=None, note="", hidden=False):
    return B.BridgeRow(n, label, note, dict(zip(COLS, values)), {}, fmt or {}, {}, [], kind, hidden)


def qoe_rows(hidden_extra=False):
    rows = [
        row(4, "Reported EBITDA", (1000, 1200, 700)),
        row(5, "Illustrative accounting adjustments", (None, None, None), "header"),
        row(6, "Impairment of receivables", (-40, 10, 5), note="1"),
        row(7, "Cut-off accruals", (-50, 20, 5), note="2"),
        row(8, "Illustratively adjusted EBITDA", (910, 1230, 710), "subtotal"),
        row(9, "Normalisation adjustments", (None, None, None), "header"),
        row(10, "Non-recurring revenue", (-25, 0, 10), note="3"),
        row(11, "Normalised EBITDA", (885, 1230, 720), "subtotal"),
        row(12, "Other considerations", (None, None, None), "header"),
        row(13, "Tax exposure not provided", (300, 300, 300)),
        row(14, "Normalised EBITDA margin", (0.2, 0.25, 0.24), fmt={c: "0.0%" for c in COLS}),
    ]
    if hidden_extra:
        rows.insert(4, row(7, "Detail kept out of the table", (-9, -9, -9), hidden=True))
    return rows


def bridge(kind="QoE", rows=None, periods=None, unit="RMB'000", check_ok=True):
    periods = periods or {"D": "FY2023", "E": "FY2024", "F": "10M2025"}
    return B.Bridge(kind, kind, "B", "C", [c for c in COLS if c in periods], periods, rows if rows is not None else qoe_rows(), [], check_ok,
                    ["Financials"], [], unit)


P23, P24, P25 = "2023-12-31", "2024-12-31", "2025-10-31"


def ref_of(contract, period, line):
    return next(f["ref"] for f in contract.facts if f["period"] == period and (f["line"] == line or (line == "TOTAL" and f["role"] == "total")))


def derived_ref(contract, kind, period):
    return next(d["ref"] for d in contract.derived if d["kind"] == kind and d["period"] == period)


class Periods(unittest.TestCase):
    def test_a_header_is_read_as_the_date_the_column_ends_and_the_months_it_covers(self):
        cases = {
            "2024-12-31 00:00:00": ("2024-12-31", None), "FY2024": ("2024-12-31", 12.0), "FY24": ("2024-12-31", 12.0), "2024": ("2024-12-31", 12.0),
            "2024年度": ("2024-12-31", 12.0), "FY2024A": ("2024-12-31", 12.0), "10M2025": ("2025-10-31", 10.0), "10M25": ("2025-10-31", 10.0),
            "YTD Oct-24": ("2024-10-31", 10.0), "Oct-24": ("2024-10-31", None), "Oct 2024": ("2024-10-31", None), "LTM Sep-24": ("2024-09-30", 12.0),
            "2024年1-10月": ("2024-10-31", 10.0), "2024年10月": ("2024-10-31", None), "2025年1至3月": ("2025-03-31", 3.0),
            "31/12/2023": ("2023-12-31", None), "12/31/2023": ("2023-12-31", None), "31.12.2023": ("2023-12-31", None), "2024/12/31": ("2024-12-31", None),
            "2025.10.31": ("2025-10-31", None), "2024年12月31日": ("2024-12-31", None), "2024-12": ("2024-12-31", None), "2024/10": ("2024-10-31", None),
            "31-Dec-23": ("2023-12-31", None), "Dec'23": ("2023-12-31", None), "Year ended 31 Dec 2023": ("2023-12-31", None), "As at 31 Oct 2025": ("2025-10-31", None),
        }
        for label, expected in cases.items():
            with self.subTest(label=label):
                self.assertEqual(BC.period_of(label), expected)

    def test_a_header_that_is_no_period_is_none(self):
        for label in ("Latest balance sheet date", "Note", "", None, "Total", "Q1", "FY1", "YTD", "YTD 2025", "01/02/2024", "1-10月", "2024-13"):
            with self.subTest(label=label):
                self.assertIsNone(BC.period_of(label))

    def test_the_unit_makes_a_figure_yuan(self):
        for unit, expected in (("RMB'000", 1000.0), ("CNY'000", 1000.0), ("人民币千元", 1000.0), ("RMB in thousands", 1000.0), ("人民币万元", 10000.0),
                               ("RMB million", 1_000_000.0), ("百万元", 1_000_000.0), ("CNY", 1.0), ("元", 1.0), ("", None), (None, None), ("Amount", None)):
            with self.subTest(unit=unit):
                self.assertEqual(BC.unit_multiplier(unit), expected)


class Contract(unittest.TestCase):
    def setUp(self):
        self.c = BC.build_bridge_contract(bridge(), "QoE")

    def test_the_figures_are_yuan_with_their_period_sheet_and_cell(self):
        self.assertEqual(self.c.periods, [P23, P24, P25])
        fact = next(f for f in self.c.facts if f["period"] == P24 and f["line"] == "Reported EBITDA")
        self.assertEqual((fact["value"], fact["unit"], fact["sheet"], fact["address"]), (1_200_000.0, "yuan", "QoE", "E4"))
        self.assertEqual(self.c.period_meta[P25], {"months": 10.0, "full_period": False})

    def test_the_starting_line_and_the_adjustments_are_the_components_of_the_last_total(self):
        by_role = {}
        for f in self.c.facts:
            if f["period"] == P24:
                by_role.setdefault(f["role"], []).append(f["line"] or "(total)")
        self.assertEqual(sorted(by_role["component"]), ["Cut-off accruals", "Impairment of receivables", "Non-recurring revenue", "Reported EBITDA"])
        self.assertEqual(by_role["total"], ["(total)"])
        self.assertEqual(sorted(by_role["supporting"]), ["Illustratively adjusted EBITDA", "Tax exposure not provided"])
        self.assertEqual(self.c.total(P24), 1_230_000.0)
        starting = [f["line"] for f in self.c.facts if f.get("stage") == "starting point" and f["period"] == P24]
        self.assertEqual(starting, ["Reported EBITDA"])

    def test_the_lines_that_add_up_make_the_detail_check_pass(self):
        self.assertEqual({k["period"]: k["status"] for k in self.c.checks if k["kind"] == "detail_vs_total"}, {P23: "pass", P24: "pass", P25: "pass"})
        self.assertTrue(all(p["explain_with_detail"] and p["detail_basis"] == "tied" for p in self.c.permissions.values()))
        self.assertTrue(all(k["status"] == "pass" for k in self.c.checks if k["kind"] == "total_vs_financials"))

    def test_a_hidden_row_is_not_a_fact_and_makes_the_drawn_lines_not_add_up(self):
        hidden = BC.build_bridge_contract(bridge(rows=qoe_rows(hidden_extra=True)), "QoE")
        self.assertFalse([f for f in hidden.facts if "Detail kept out" in f["line"]])
        same = BC.build_bridge_contract(bridge(rows=[r for r in qoe_rows(hidden_extra=True) if not r.hidden]), "QoE")
        self.assertEqual(len(hidden.facts), len(same.facts))
        # the sheet's own total has the hidden -9 in it (so the drawn lines, which leave it out, miss it by 9); the made-up totals above do not
        rows = qoe_rows(hidden_extra=True)
        for r in rows:
            if r.label == "Normalised EBITDA":
                r.values = {"D": 876, "E": 1221, "F": 711}
        untied = BC.build_bridge_contract(bridge(rows=rows), "QoE")
        self.assertEqual({k["period"]: k["status"] for k in untied.checks if k["kind"] == "detail_vs_total"}, {P23: "mismatch", P24: "mismatch", P25: "mismatch"})
        self.assertTrue(all(not p["explain_with_detail"] and p["detail_basis"] == "untied" for p in untied.permissions.values()))

    def test_a_movement_is_computed_only_between_columns_of_the_same_length(self):
        self.assertEqual([(d["periods"], d["valid"]) for d in self.c.derived if d["kind"] == "movement"], [([P23, P24], True), ([P24, P25], False)])
        self.assertIn("different length", self.c.permissions[P25]["movement_block"])
        self.assertTrue(self.c.permissions[P24]["compute_movement"])

    def test_two_flow_columns_that_say_no_length_are_one_year_apart_only_when_they_end_in_the_same_month(self):
        same = BC.build_bridge_contract(bridge(periods={"D": "Dec-22", "E": "Dec-23", "F": "Dec-24"}), "QoE")
        self.assertEqual([same.permissions[k]["compute_movement"] for k in ("2023-12-31", "2024-12-31")], [True, True])
        mixed = BC.build_bridge_contract(bridge(periods={"D": "Dec-23", "E": "Dec-24", "F": "Oct-25"}), "QoE")
        self.assertTrue(mixed.permissions["2024-12-31"]["compute_movement"])
        self.assertFalse(mixed.permissions["2025-10-31"]["compute_movement"], "Oct-25 may be ten months or one; the table does not say")
        self.assertIn("does not say", mixed.permissions["2025-10-31"]["movement_block"])
        one_says = BC.build_bridge_contract(bridge(periods={"D": "FY2023", "E": "FY2024", "F": "Oct-25"}), "QoE")
        self.assertFalse(one_says.permissions["2025-10-31"]["compute_movement"], "one column says its length and the other does not")

    def test_a_balance_may_be_compared_between_any_two_dates(self):
        rows = [row(4, "Management net assets", (8000, 7000, 7500)), row(5, "Adjustments", (None,) * 3, "header"), row(6, "Write-down of equipment", (-300, -200, -100)),
                row(8, "Adjusted net assets", (7700, 6800, 7400), "subtotal")]
        nav = BC.build_bridge_contract(bridge("NAV", rows=rows, periods={"D": "Dec-23", "E": "Dec-24", "F": "Oct-25"}), "NAV")
        self.assertTrue(all(p["compute_movement"] for k, p in nav.permissions.items() if k != "2023-12-31"))

    def test_the_lines_under_the_total_are_notes_with_their_figures_and_the_ratio_row_is_a_derived_figure(self):
        self.assertEqual([n["kind"] for n in self.c.notes], ["other_consideration"])
        self.assertIn("Tax exposure not provided", self.c.notes[0]["text"])
        self.assertIn("300,000 yuan", self.c.notes[0]["text"])
        self.assertEqual(self.c.issues, [], "the ratio row is citable now and no longer an issue")
        self.assertFalse([d for d in self.c.derived if d["kind"] == "share"], "a ratio the table states is no share of the total")
        self.assertEqual([(d["period"], d["pct"], d["valid"]) for d in self.c.derived if d["kind"] == "ratio"], [(P23, 0.2, True), (P24, 0.25, True), (P25, 0.24, True)])

    def test_the_people_remarks_are_notes_one_a_line(self):
        c = BC.build_bridge_contract(bridge(), "QoE", remarks="The impairment relates to a customer that went insolvent in 2024.\n\n  \nThe Tax DD found no exposure above 300k.")
        person = [n for n in c.notes if n["kind"] == "person_remark"]
        self.assertEqual(len(person), 2)
        self.assertTrue(all(n["origin"] == "person" and n["ref"].startswith("N") for n in person))

    def test_a_flow_is_written_as_a_flow_and_a_balance_as_a_balance(self):
        self.assertEqual(self.c.statement_type, "IS_BRIDGE")
        nav = BC.build_bridge_contract(bridge("NAV", rows=[row(4, "Management net assets", (8000, None, None)), row(5, "Adjustments", (None,) * 3, "header"),
                                                           row(6, "Write-down of equipment", (-300, None, None)),
                                                           row(8, "Adjusted net assets", (7700, None, None), "subtotal")],
                                         periods={"D": "2025-10-31"}), "NAV")
        self.assertEqual(nav.statement_type, "BS_BRIDGE")
        self.assertEqual(nav.periods, [P25])

    def test_the_facts_are_the_same_whatever_the_order_they_are_built_in(self):
        again = BC.build_bridge_contract(bridge(), "QoE")
        self.assertEqual([(f["ref"], f["id"], f["value"]) for f in self.c.facts], [(f["ref"], f["id"], f["value"]) for f in again.facts])


def exposure_rows(heading=True):
    """The shape of the real example (neon's reading of it, 2026-12-14): the adjusted figure is a total, a revenue line and the margins follow it, and under the
    "other considerations" heading come lines named in two or three characters and a total of their own (a SUM) that the table does not add to the adjusted figure."""
    rows = [
        row(4, "Reported EBITDA", (1000, 1200, 700)),
        row(5, "Adjustments", (None, None, None), "header"),
        row(6, "Impairment of receivables", (-40, 10, 5)),
        row(7, "Cut-off accruals", (-50, 20, 5)),
        row(8, "Adjusted EBITDA", (910, 1230, 710), "subtotal"),
        row(9, "Adjusted revenue", (9000, 9500, 6000)),
        row(10, "Adjusted EBITDA margin", (0.1, 0.13, 0.12), fmt={c: "0.0%" for c in COLS}),
    ]
    if heading:
        rows.append(row(11, "Other considerations", (None, None, None), "header"))
    rows += [
        row(12, "增值税", (50, 60, 70)),
        row(13, "企业所得税", (20, 25, 30)),
        row(14, "Total tax exposure", (70, 85, 100), "subtotal"),
    ]
    return rows


class TheTotalAndTheConsiderations(unittest.TestCase):
    """neon, 2026-12-14, on the real example: the last total of the sheet was the tax exposure under "other considerations", so the adjusted EBITDA became support, the
    lines between the two components and the detail check a mismatch in every period."""

    def setUp(self):
        self.c = BC.build_bridge_contract(bridge(rows=exposure_rows()), "QoE")

    def lines(self, role, period=P24):
        return sorted(f["line"] or "(total)" for f in self.c.facts if f["period"] == period and f["role"] == role)

    def test_the_total_is_the_last_one_above_the_heading_and_not_the_exposure_under_it(self):
        self.assertEqual(self.c.total(P24), 1_230_000.0)
        total = next(f for f in self.c.facts if f["period"] == P24 and f["role"] == "total")
        self.assertEqual((total["name"], total["address"]), ("Adjusted EBITDA", "E8"))

    def test_the_lines_above_the_total_are_its_components_and_the_detail_check_passes(self):
        self.assertEqual(self.lines("component"), ["Cut-off accruals", "Impairment of receivables", "Reported EBITDA"])
        self.assertEqual({k["period"]: k["status"] for k in self.c.checks if k["kind"] == "detail_vs_total"}, {P23: "pass", P24: "pass", P25: "pass"})

    def test_what_is_under_the_total_is_support_the_exposures_own_total_included(self):
        self.assertEqual(self.lines("supporting"), ["Adjusted revenue", "Total tax exposure", "企业所得税", "增值税"])
        self.assertTrue(all(f["stage"] == "not summed" for f in self.c.facts if f["role"] == "supporting"), "nothing under the total is a subtotal of the table's sum")

    def test_the_lines_under_the_heading_are_the_considerations_short_names_and_their_total_too_and_the_revenue_above_it_is_not(self):
        texts = [n["text"] for n in self.c.notes if n["kind"] == "other_consideration"]
        self.assertEqual(sorted(t.split(" (")[0] for t in texts), ["Total tax exposure", "企业所得税", "增值税"])
        self.assertFalse([t for t in texts if "revenue" in t])

    def total_of(self, rows):
        c = BC.build_bridge_contract(bridge(rows=rows), "QoE")
        return next(f["name"] for f in c.facts if f["period"] == P24 and f["role"] == "total")

    def test_a_table_with_no_heading_takes_the_last_total_that_names_the_measure(self):
        """No heading to divide the table at: the exposure's total is passed over because its label does not say EBITDA; with no label that does, the last total is the one."""
        self.assertEqual(self.total_of(exposure_rows(heading=False)), "Adjusted EBITDA")
        rows = exposure_rows(heading=False)
        for r in rows:
            r.label = {"Adjusted EBITDA": "Adjusted result"}.get(r.label, r.label)
        self.assertEqual(self.total_of(rows), "Total tax exposure")

    def test_a_total_of_something_else_between_the_adjusted_figure_and_the_heading_is_not_the_total(self):
        """neon on 42dae4e, the real QoE: the revenue is worked out by a formula of its own sheet too, so it is a subtotal to the reader, and "normalised revenue" stood between
        the adjusted EBITDA and the heading and was taken for the total."""
        rows = exposure_rows()
        rows.insert(5, row(9, "Normalised adjusted revenue", (8990, 9500, 5995), "subtotal"))
        self.assertEqual(self.total_of(rows), "Adjusted EBITDA")

    def test_a_heading_with_no_total_above_it_leaves_the_last_total_of_the_table_the_total(self):
        rows = [row(4, "Other considerations", (None, None, None), "header"), row(5, "Reported EBITDA", (100, 110, 60)), row(6, "Adjustment", (-10, -10, -5)),
                row(7, "Adjusted EBITDA", (90, 100, 55), "subtotal")]
        c = BC.build_bridge_contract(bridge(rows=rows), "QoE")
        self.assertEqual(next(f["name"] for f in c.facts if f["period"] == P24 and f["role"] == "total"), "Adjusted EBITDA")


def frow(n, label, values, kind="line", formula=None, fmt=None, only=None):
    """A row with the formula its cells have ("=D10+D14" is written for the column D as given, and for E and F with the letter changed); `only` lists the columns that have one."""
    formulas = {c: formula.replace("D", c) for c in (only or COLS)} if formula else {}
    return B.BridgeRow(n, label, "", dict(zip(COLS, values)), formulas, fmt or {}, {}, [], kind, False)


def interleaved_rows():
    """The shape of the real QoE as neon read it on 42dae4e (2026-12-14): the revenue the margin is of sits among the lines above the adjusted EBITDA and is worked out by a
    formula of its own after it ("normalised revenue", a subtotal to the reader and the last one above the heading), and a normalisation line is a formula (=-F7) in one column."""
    pct = {c: "0.0%" for c in COLS}
    return [
        frow(4, "Reported EBITDA", (1000, 1200, 700)),
        frow(5, "Reported EBITDA margin", (0.1, 0.12, 0.11), fmt=pct),
        frow(6, "Illustrative accounting adjustments", (None, None, None), "header"),
        frow(7, "Impairment of receivables", (-40, 10, 5)),
        frow(8, "Cut-off accruals", (-50, 20, 5)),
        frow(9, "Other accounting adjustment", (20, -5, 0)),
        frow(10, "Illustratively adjusted EBITDA", (930, 1225, 710), "subtotal", "=D4+SUM(D7:D9)"),
        frow(11, "Adjusted revenue", (9000, 9500, 6000), formula="=Financials!D9"),
        frow(12, "Illustratively adjusted EBITDA margin", (0.103, 0.129, 0.118), "subtotal", "=D10/D11", fmt=pct),
        frow(13, "Normalisation adjustments", (None, None, None), "header"),
        frow(14, "Reversal of a one-off item", (-10, 0, -5), "subtotal", "=-D7", only=["F"]),
        frow(15, "Normalised adjusted EBITDA", (920, 1225, 705), "subtotal", "=D10+D14"),
        frow(16, "Normalised adjusted revenue", (8990, 9500, 5995), "subtotal", "=D11+D14"),
        frow(17, "Normalised EBITDA margin", (0.102, 0.129, 0.118), "subtotal", "=D15/D16", fmt=pct),
        frow(18, "Other considerations", (None, None, None), "header"),
        frow(19, "增值税", (50, 60, 70)),
        frow(20, "企业所得税", (20, 25, 30)),
        frow(21, "Total tax exposure", (70, 85, 100), "subtotal", "=SUM(D19:D20)"),
    ]


class TheRealQoEShape(unittest.TestCase):
    def contract(self, rows=None):
        return BC.build_bridge_contract(bridge(rows=rows or interleaved_rows()), "QoE")

    def rows_of(self, c, role, period=P24):
        return sorted(f["row"] for f in c.facts if f["period"] == period and f["role"] == role)

    def test_the_total_is_the_normalised_ebitda_and_not_the_revenue_after_it(self):
        self.assertEqual(self.rows_of(self.contract(), "total"), [15])

    def test_the_components_are_what_the_totals_formulas_read_down_to_the_lines_and_the_revenue_is_not_one(self):
        c = self.contract()
        self.assertEqual(self.rows_of(c, "component"), [4, 7, 8, 9, 14], "the typed line, the three adjustments and the normalisation line that is a formula of its own")
        self.assertIn(11, self.rows_of(c, "supporting"), "the revenue is a fact a sentence may cite, and is not part of the sum")
        self.assertEqual({k["period"]: k["status"] for k in c.checks if k["kind"] == "detail_vs_total"}, {P23: "pass", P24: "pass", P25: "pass"})
        self.assertEqual(next(f["line"] for f in c.facts if f.get("stage") == "starting point" and f["period"] == P24), "Reported EBITDA")

    def test_the_subtotal_in_the_middle_is_a_supporting_line_and_the_exposures_total_is_not_summed(self):
        c = self.contract()
        self.assertEqual(next(f["stage"] for f in c.facts if f["period"] == P24 and f["row"] == 10), "subtotal")
        self.assertEqual(next(f["stage"] for f in c.facts if f["period"] == P24 and f["row"] == 21), "not summed")

    def test_lines_that_do_not_add_up_to_the_total_fall_back_to_the_position_and_the_detail_check_says_so(self):
        """The formulas name lines whose figures do not add up (a typed total that is not their sum): they are not taken for the make-up, and the check is not made true."""
        rows = interleaved_rows()
        rows[0].values = {"D": 1100, "E": 1200, "F": 700}
        c = self.contract(rows)
        self.assertEqual({k["period"]: k["status"] for k in c.checks if k["kind"] == "detail_vs_total"}[P23], "mismatch")
        self.assertIn(11, self.rows_of(c, "component", P23), "by position every line above the total is one: the old reading, and a mismatch is what it says")


class TheStatedRatios(unittest.TestCase):
    """A margin the table states (the EBITDA% rows of the real QoE) is a derived figure of the contract: the cell's figure, worked again from the two rows the sheet divides
    when they are facts, and valid only when they agree. What a sentence may do with it is in test_verifier_corpus.py (the rows named for the review of 42dae4e)."""

    def ratios(self, rows=None):
        c = BC.build_bridge_contract(bridge(rows=rows or interleaved_rows()), "QoE")
        return c, [d for d in c.derived if d["kind"] == "ratio"]

    def test_each_per_cent_row_gives_one_figure_a_period_and_the_movements_keep_their_numbers(self):
        c, ratios = self.ratios()
        self.assertEqual(len(ratios), 9)
        self.assertEqual([d["ref"] for d in c.derived if d["kind"] == "movement"], ["D1", "D2"])
        self.assertEqual(ratios[0]["ref"], "D3")

    def test_a_ratio_the_sheet_divides_two_rows_for_is_worked_again_from_them(self):
        c, ratios = self.ratios()
        d = next(d for d in ratios if d["line"] == "Normalised EBITDA margin" and d["period"] == P24)
        by_id = {f["id"]: f for f in c.facts}
        self.assertEqual([(by_id[i]["row"], by_id[i]["period"]) for i in d["inputs"]], [(15, P24), (16, P24)])
        self.assertTrue(d["valid"])
        self.assertIn("Normalised adjusted EBITDA / Normalised adjusted revenue", d["formula"])

    def test_a_ratio_typed_into_the_sheet_is_the_cells_and_has_no_inputs(self):
        _c, ratios = self.ratios()
        d = next(d for d in ratios if d["line"] == "Reported EBITDA margin" and d["period"] == P24)
        self.assertEqual((d["inputs"], d["valid"], d["pct"]), ([], True, 0.12))

    def test_a_ratio_that_is_not_what_its_rows_give_is_not_valid_and_says_by_how_much(self):
        rows = interleaved_rows()
        next(r for r in rows if r.label == "Normalised EBITDA margin").values = {"D": 0.2, "E": 0.129, "F": 0.118}
        _c, ratios = self.ratios(rows)
        d = next(d for d in ratios if d["line"] == "Normalised EBITDA margin" and d["period"] == P23)
        self.assertFalse(d["valid"])
        self.assertIn("20.0%", d["invalid_reason"])
        self.assertIn("10.2%", d["invalid_reason"])
        self.assertTrue(next(d for d in ratios if d["line"] == "Normalised EBITDA margin" and d["period"] == P24)["valid"], "the other periods are their own")

    def test_the_writer_sees_the_ratio_written_as_the_table_has_it_without_a_sign(self):
        c, _ratios = self.ratios()
        view = CL.evidence_view(c)
        d = next(x for x in view["derived"] if x["kind"] == "ratio" and "Normalised EBITDA margin(2024-12-31)" in x["formula"])
        self.assertEqual(d["pct_text"], "12.9%")


class TheReviewersCommand(unittest.TestCase):
    """`probe_bridges.py <book> --review` (2026-12-14): the one command a reviewer on the machine that has the real databook runs. Its verdict is what neon was asked to
    look for by eye in 1c1ffe9..ab8a8d1: the total is the adjusted figure, the lines above it add up to it, the CHECK row ties it."""

    def verdicts(self, rows, **kw):
        sys.path.insert(0, str(HERE.parent / "databook-probes"))
        import probe_bridges as P
        return P.verdicts(B.Located(bridges={"QoE": bridge(rows=rows, **kw)}))

    def test_a_table_whose_total_is_the_adjusted_figure_and_adds_up_has_nothing_to_report(self):
        self.assertEqual(self.verdicts(exposure_rows()), [("QoE", [], [])])

    def test_the_failure_of_the_real_example_is_a_problem_in_every_period(self):
        """With no heading found the last total of the table is the exposure's, which is what the real example did before 42dae4e: the verdict says the lines do not add up."""
        rows = exposure_rows(heading=False)
        rows[-1].label = "Total EBITDA exposure"                      # a label that names the measure, so the only thing left to go by is the heading, and there is none
        (_kind, problems, notes), = self.verdicts(rows)
        self.assertEqual(sorted({p.split(" at ")[1].split(":")[0] for p in problems if "do not add up" in p}), [P23, P24, P25])
        self.assertTrue(any("no 'other considerations' heading" in n for n in notes))

    def test_a_blocked_table_and_a_table_with_no_check_row_are_problems_and_a_hidden_figure_is_a_note(self):
        (_k, blocked, _n), = self.verdicts(exposure_rows(), unit="")
        self.assertEqual(blocked, ["blocked BRIDGE_UNIT_UNKNOWN"])
        (_k, untied, _n), = self.verdicts(exposure_rows(), check_ok=False)
        self.assertEqual(len([p for p in untied if "CHECK row does not tie" in p]), 3)
        (_k, problems, notes), = self.verdicts(exposure_rows() + [row(20, "Kept out of sight", (5, 5, 5), hidden=True)])
        self.assertEqual(problems, [])
        self.assertTrue(any("hidden row" in n for n in notes))

    def test_the_reviewer_is_told_where_it_ran(self):
        sys.path.insert(0, str(HERE.parent / "databook-probes"))
        import probe_bridges as P
        self.assertRegex(P.code_line(), r"^code: commit \w+.*, fingerprint \w+")


class Blocked(unittest.TestCase):
    def reason(self, **kw):
        c = BC.build_bridge_contract(bridge(**kw), "QoE")
        return [i["code"] for i in c.issues if i["severity"] == "blocked"], c

    def test_a_header_that_is_no_period_blocks_the_page_and_says_which(self):
        codes, c = self.reason(periods={"D": "FY2023", "E": "Latest date", "F": "10M2025"})
        self.assertEqual(codes, ["BRIDGE_PERIOD_UNREADABLE"])
        self.assertIn("Latest date", c.issues[0]["message"])
        self.assertEqual(c.facts, [])

    def test_two_columns_that_read_as_the_same_period_block_it(self):
        self.assertEqual(self.reason(periods={"D": "FY2024", "E": "FY24", "F": "10M2025"})[0], ["BRIDGE_PERIOD_DUPLICATE"])

    def test_a_table_with_no_unit_blocks_it_because_a_figure_could_be_a_thousand_times_what_is_said(self):
        self.assertEqual(self.reason(unit="")[0], ["BRIDGE_UNIT_UNKNOWN"])
        self.assertEqual(self.reason(unit=None)[0], ["BRIDGE_UNIT_UNKNOWN"])

    def test_a_table_in_another_currency_blocks_it(self):
        self.assertEqual(self.reason(unit="USD'000")[0], ["BRIDGE_CURRENCY_NOT_SUPPORTED"])
        self.assertEqual(self.reason(unit="港币千元")[0], ["BRIDGE_CURRENCY_NOT_SUPPORTED"])

    def test_a_table_with_no_total_row_blocks_it(self):
        rows = [r for r in qoe_rows() if r.kind != "subtotal"]
        self.assertEqual(self.reason(rows=rows)[0], ["BRIDGE_NO_TOTAL"])


class WhatTheVerifierMakesOfIt(unittest.TestCase):
    """Sentences about the table, through claims.verify_claim as the agent's own are. Chinese amounts are written 万元, English the house way (CNY1.23 million, CNY40k)
    with the period BEFORE the figure it names; both are what the writer's brief and the verifier's own messages teach it."""

    def setUp(self):
        self.c = BC.build_bridge_contract(bridge(), "QoE")

    def verdict(self, text, periods, cites, kind="amount", contract=None, cause_cites=()):
        c = contract or self.c
        result = CL.verify_claim({"kind": kind, "text": text, "periods": periods, "cites": cites, "cause_cites": list(cause_cites), "account": c.account,
                                  "source_version": c.source_version}, {c.account: c})
        return result["verdict"], sorted({f["code"] for f in result["findings"] if f["severity"] != "info"})

    def test_a_right_total_in_chinese_and_in_english_is_verified(self):
        total = ref_of(self.c, P24, "TOTAL")
        self.assertEqual(self.verdict("2024年度正常化EBITDA为123.0万元", [P24], [total]), ("verified", []))
        self.assertEqual(self.verdict("Normalised EBITDA for FY2024 was CNY1.23 million.", [P24], [total]), ("verified", []))

    def test_a_right_adjustment_with_its_sign_in_words_is_verified(self):
        ref = ref_of(self.c, P23, "Impairment of receivables")
        self.assertEqual(self.verdict("In FY2023 the impairment of receivables adjustment reduced EBITDA by CNY40k.", [P23], [ref]), ("verified", []))

    def test_a_wrong_figure_is_refused(self):
        ref = ref_of(self.c, P24, "Reported EBITDA")
        verdict, codes = self.verdict("Reported EBITDA for FY2024 was CNY1.30 million.", [P24], [ref])
        self.assertEqual((verdict, codes), ("failed", ["AMOUNT_UNMATCHED"]))

    def test_a_movement_between_periods_of_the_same_length_is_verified_in_chinese(self):
        cites = [ref_of(self.c, P23, "TOTAL"), ref_of(self.c, P24, "TOTAL"), derived_ref(self.c, "movement", P24)]
        self.assertEqual(self.verdict("正常化EBITDA由2023年度的88.5万元增至2024年度的123.0万元", [P23, P24], cites, "movement"), ("verified", []))

    def test_yi_is_read_against_the_cells_two_sided_and_a_summary_of_three_periods_and_a_sentence_of_names_are_verified(self):
        """2026-12-15 (the team writes 亿元 amounts and a band of three periods' EBITDA and the names of the adjustments): the writer's brief now asks for both, so what the verifier
        does with them is pinned here. 5.17亿 for 516,700 thousand passes, 5.18亿 does not; three amounts of three periods in one sentence pass, a wrong one fails; a sentence that
        names the adjustments and holds no figure passes."""
        rows = [row(4, "Net assets, management", (521000,) * 3), row(5, "Adjustments", (None,) * 3, "header"), row(6, "Impairment of receivables", (-4100,) * 3, note="1"),
                row(7, "Cut-off", (-200,) * 3, note="2"), row(8, "Net assets, adjusted", (516700,) * 3, "subtotal")]
        big = BC.build_bridge_contract(bridge("NAV", rows), "NAV")
        total = ref_of(big, P25, "TOTAL")
        for text, expected in (("2025年10月31日，调整后的净资产为5.17亿元。", ("verified", [])), ("2025年10月31日，调整后的净资产为5.18亿元。", ("failed", ["AMOUNT_UNMATCHED"])),
                               ("2025年10月31日，调整后的净资产为51,670.0万元。", ("verified", []))):
            self.assertEqual(self.verdict(text, [P25], [total], contract=big), expected, text)
        totals = [ref_of(self.c, p, "TOTAL") for p in (P23, P24, P25)]
        three = "2023年度、2024年度和2025年1-10月正常化EBITDA为{}万元、{}万元以及{}万元。"
        self.assertEqual(self.verdict(three.format("88.5", "123.0", "72.0"), [P23, P24, P25], totals), ("verified", []))
        self.assertEqual(self.verdict(three.format("88.5", "129.0", "72.0"), [P23, P24, P25], totals), ("failed", ["AMOUNT_UNMATCHED"]))
        self.assertEqual(self.verdict("示意性会计调整包括应收账款减值准备及截止性调整。", [P25], [], kind="context"), ("verified", []))

    def test_an_english_movement_is_verified_when_each_period_comes_before_its_amount(self):
        cites = [ref_of(self.c, P23, "TOTAL"), ref_of(self.c, P24, "TOTAL"), derived_ref(self.c, "movement", P24)]
        text = "In FY2023 normalised EBITDA was CNY0.89 million and in FY2024 it was CNY1.23 million, an increase of CNY345k."
        self.assertEqual(self.verdict(text, [P23, P24], cites, "movement"), ("verified", []))

    def test_a_movement_across_a_ten_month_column_and_a_year_is_not_permitted(self):
        d = next(d for d in self.c.derived if d["period"] == P25)
        verdict, codes = self.verdict("正常化EBITDA由2024年度的123.0万元降至2025年1-10月的72.0万元", [P24, P25],
                                      [ref_of(self.c, P24, "TOTAL"), ref_of(self.c, P25, "TOTAL"), d["ref"]], "movement")
        self.assertEqual(verdict, "failed")
        self.assertIn("MOVEMENT_NOT_PERMITTED", codes)

    def test_a_line_under_the_total_may_be_quoted_with_its_figure(self):
        ref = ref_of(self.c, P24, "Tax exposure not provided")
        self.assertEqual(self.verdict("Tax exposure not provided of CNY300k is an other consideration and is not included in normalised EBITDA.", [P24], [ref]), ("verified", []))

    def test_the_lines_may_be_called_the_make_up_of_the_total_when_they_add_up(self):
        cites = [ref_of(self.c, P24, "TOTAL"), ref_of(self.c, P24, "Reported EBITDA"), ref_of(self.c, P24, "Impairment of receivables"),
                 ref_of(self.c, P24, "Cut-off accruals")]
        text = "Normalised EBITDA of CNY1.23 million for FY2024 comprises reported EBITDA of CNY1.20 million and adjustments of CNY30k."
        self.assertEqual(self.verdict(text, [P24], cites, "composition"), ("verified", []))

    def test_a_reason_nothing_supports_is_refused_and_the_same_reason_cites_the_persons_remark_passes(self):
        ref = ref_of(self.c, P24, "Impairment of receivables")
        text = "该调整系管理层预计相关应收款无法收回所致"
        self.assertEqual(self.verdict(text, [P24], [ref], "cause"), ("failed", ["CAUSE_UNSUPPORTED"]))
        with_remark = BC.build_bridge_contract(bridge(), "QoE", remarks="管理层预计相关应收款无法收回，因客户在2024年进入破产程序。")
        note = next(n for n in with_remark.notes if n["kind"] == "person_remark")
        ref2 = ref_of(with_remark, P24, "Impairment of receivables")
        verdict, codes = self.verdict(text, [P24], [ref2], "cause", contract=with_remark, cause_cites=[note["ref"]])
        self.assertEqual((verdict, codes), ("verified", []), "a person's remark is a note the sentence cites as its cause")

    def test_a_ratio_the_table_states_cannot_be_quoted(self):
        ref = ref_of(self.c, P24, "TOTAL")
        verdict, codes = self.verdict("The normalised EBITDA margin was 25.0% in FY2024.", [P24], [ref])
        self.assertNotEqual(verdict, "verified", "a sentence with a per cent that no cited figure gives is not passed")

    def test_a_figure_of_another_period_under_this_one_is_refused(self):
        ref = ref_of(self.c, P24, "TOTAL")
        verdict, codes = self.verdict("2023年度正常化EBITDA为123.0万元", [P23], [ref])
        self.assertEqual(verdict, "failed")


class TheListedItemsThatAreParts(unittest.TestCase):
    """2026-12-15, two company-machine runs in a row: the NAV page listed the tax exposure (17,505.9万元) and then 房产税, 增值税 and 印花税 "另有", beside the 所得税 it had put under
    the exposure. The four taxes add up to the exposure to the last digit, so they are its parts, and the writer is told so (nested_in) instead of being left to see five items."""

    def contract(self, rows=None):
        return BC.build_bridge_contract(bridge(rows=rows or interleaved_rows()), "QoE")

    def by_label(self, c, label, period=P24):
        return next(f for f in c.facts if f["period"] == period and f["line"] == label)

    def test_items_that_add_up_to_the_item_after_them_are_its_parts_in_every_period(self):
        c = self.contract()
        for period in (P23, P24, "2025-10-31"):
            parent = self.by_label(c, "Total tax exposure", period)
            self.assertNotIn("nested_in", parent)
            for part in ("增值税", "企业所得税"):
                self.assertEqual(self.by_label(c, part, period).get("nested_in"), parent["ref"], f"{part} {period}")

    def test_the_writers_view_says_so_in_the_row_of_each_part_and_of_no_other_row(self):
        rows = {r["line"]: r for t in CL.evidence_view(self.contract())["supporting_tables"] for r in t["rows"]}
        self.assertEqual(rows["增值税"]["nested_in"], "Total tax exposure")
        self.assertEqual(rows["企业所得税"]["nested_in"], "Total tax exposure")
        self.assertNotIn("nested_in", rows["Total tax exposure"])
        self.assertNotIn("nested_in", rows["Adjusted revenue"])

    def test_items_that_do_not_add_up_are_nothing_to_each_other(self):
        rows = interleaved_rows()
        next(r for r in rows if r.label == "企业所得税").values = {"D": 20, "E": 26, "F": 30}         # 60 + 26 is not 85
        c = self.contract(rows)
        self.assertEqual([f["line"] for f in c.facts if f.get("nested_in") and f["period"] == P24], [], "one period does not tie: no part in that period")
        self.assertTrue(self.by_label(c, "增值税", P23).get("nested_in"), "the periods that tie are still read")

    def test_the_note_of_each_item_says_which_it_is_a_part_of_and_the_parents_says_what_it_is_made_of(self):
        """The writer reads the items under 'other considerations' as notes, and as supporting rows only the larger ones: five runs of the real NAV marked the one large part
        (所得税) as '其中' and listed the three small taxes, which were notes, beside the exposure every time."""
        c = self.contract(interleaved_rows() + [frow(22, "Unrelated item", (5, 5, 5))])
        notes = {n["text"].split(" (")[0]: n["text"] for n in c.notes if n["kind"] == "other_consideration"}
        for part in ("增值税", "企业所得税"):
            self.assertIn("a part of Total tax exposure", notes[part])
            self.assertIn("never beside it", notes[part])
        self.assertIn("made up of", notes["Total tax exposure"])
        self.assertTrue("增值税" in notes["Total tax exposure"] and "企业所得税" in notes["Total tax exposure"])
        self.assertNotIn("a part of", notes["Unrelated item"], "an item that is no part of another says nothing of the kind")
        self.assertNotIn("made up of", notes["Unrelated item"])

    def test_the_reviewers_probe_names_them_by_row_number_and_no_label(self):
        sys.path.insert(0, str(HERE.parent / "databook-probes"))
        import probe_bridges as P
        line = next(l for l in P.contract_lines(B.Located(bridges={"QoE": bridge(rows=interleaved_rows())})) if "sum of the items under them" in l)
        self.assertIn("{21: [19, 20]}", line)
        self.assertNotIn("增值税", line)

    def test_a_table_with_no_list_under_its_heading_has_no_nesting(self):
        self.assertFalse([f for f in BC.build_bridge_contract(bridge(), "QoE").facts if f.get("nested_in")])


class TheLinesThatMissTheTotalByAHiddenRow(unittest.TestCase):
    """The detail check allows 0.5% of the total (154.6万元 on the real NAV's 31,346.8万元), so a hidden row of 0.5万元 read 'tied' and the page said "经A、B后得出" with
    the two lines 0.5万元 short of the table's own figure. The tie stays; what the lines miss by more than the table's rounding is told to the writer."""

    def nav(self, hidden_gap=-5.0, total=309129.0):
        rows = [row(4, "Net assets per management", (313468, 313468, 313468)), row(5, "Adjustments", (None,) * 3, "header"),
                row(6, "Impairment of receivables", (-4118, -4118, -4118), note="1"), row(7, "Cut-off of taxes", (-216, -216, -216), note="2"),
                row(8, "Kept out of the table", (hidden_gap,) * 3, hidden=True), row(9, "Adjusted net assets", (total,) * 3, "subtotal")]
        return BC.build_bridge_contract(bridge("NAV", rows=rows), "NAV")

    def why(self, c, period=P25):
        return [w for w in CL.evidence_view(c)["permissions"][period]["why"] if "do not quite add up" in w]

    def test_a_hidden_row_inside_the_tie_is_told_to_the_writer_and_the_tie_stays(self):
        c = self.nav()
        self.assertTrue(all(p["detail_basis"] == "tied" and p["explain_with_detail"] for p in c.permissions.values()), "tightening the tie would refuse the sentences")
        for period in (P23, P24, P25):
            note = self.why(c, period)
            self.assertEqual(len(note), 1, period)
            self.assertIn("'after A and B'", note[0])
            self.assertNotIn("main adjustments include", note[0], "it says what is so, not how to write it: told how, four of five QoE runs wrote 主要调整包括 and listed a subtotal as an item")
            self.assertFalse([ch for ch in c.checks if ch["kind"] == "detail_vs_total" and ch["status"] != "pass"])
        self.assertFalse(any(ch.isdigit() for ch in "".join(self.why(c)).replace("A and B", "")), "no figure in it: the writer has none to quote")

    def test_lines_that_add_up_say_nothing_of_the_kind(self):
        self.assertFalse(self.why(BC.build_bridge_contract(bridge(), "QoE"), P24), "the lines of the made-up QoE add up to the yuan")
        self.assertFalse(self.why(self.nav(hidden_gap=0.0, total=309134.0)))

    def test_a_difference_within_the_rounding_of_the_tables_own_unit_says_nothing(self):
        """RMB'000: three lines, half a unit each = 1.5 units; 1 unit short is rounding, 5 is a row."""
        self.assertFalse(self.why(self.nav(hidden_gap=0.0, total=309133.0)), "1 unit")
        self.assertTrue(self.why(self.nav(hidden_gap=0.0, total=309129.0)), "5 units")

    def test_a_table_whose_lines_miss_by_more_than_the_tie_is_still_untied_as_before(self):
        c = self.nav(hidden_gap=0.0, total=290000.0)
        self.assertTrue(all(p["detail_basis"] == "untied" for p in c.permissions.values()))
        self.assertFalse(self.why(c), "an untied period already says the lines may not be written as the make-up")



def cutoff_rows(hidden=False):
    """The shape of the real QoE as read on 2026-12-15: a subtotal among the lines above the adjusted EBITDA that is the sum of adjustment lines, itself read by the total
    (row 8 = rows 9+10+11 there). With `hidden`, one of the lines it adds is a row the sheet hides."""
    rows = [
        frow(4, "Reported EBITDA", (1000, 1200, 700)),
        frow(5, "Adjustments", (None, None, None), "header"),
        frow(6, "Impairment of receivables", (-40, 10, 5)),
        frow(7, "Tax cut-off", (30, 20, 5)),
        frow(8, "Other cut-off", (10, 5, 0)),
    ]
    if hidden:
        rows.append(frow(9, "Kept out of the table", (2, 1, 1)))
        rows[-1].hidden = True
    n = len(rows) + 4 - 1                                  # the sheet row of the last line so far
    rows.append(frow(n + 1, "Cost cut-off adjustments total", (40 + (2 if hidden else 0), 25 + (1 if hidden else 0), 5 + (1 if hidden else 0)), "subtotal", f"=SUM(D7:D{n})"))
    rows.append(frow(n + 2, "Adjusted EBITDA", (1000 + (2 if hidden else 0), 1235 + (1 if hidden else 0), 710 + (1 if hidden else 0)), "subtotal", f"=D4+D6+D{n + 1}"))
    return rows


class TheSubtotalThatAddsOnlyAdjustments(unittest.TestCase):
    """2026-12-15, 1719557: the QoE page listed 成本费用截止性调整 (a 合计 row, the sum of three adjustment lines above it) as a fourth adjustment beside its own line, in three of five
    runs: 43.2万元 and 44.2万元 where the adjustments of the whole page move 44.2万元. The sheet's formula says what the subtotal adds; the writer is told."""

    def view_rows(self, rows):
        c = BC.build_bridge_contract(bridge(rows=rows), "QoE")
        return c, {r["line"]: r for t in CL.evidence_view(c)["supporting_tables"] for r in t["rows"]}

    def test_a_subtotal_that_adds_adjustment_lines_names_them_and_says_it_is_no_adjustment_of_its_own(self):
        c, rows = self.view_rows(cutoff_rows())
        row_ = rows["Cost cut-off adjustments total"]
        self.assertEqual(row_["total_of"], ["Tax cut-off", "Other cut-off"])
        self.assertIn("not an adjustment of its own", row_["write"])
        self.assertNotIn("hides", row_["write"])
        refs = {f["line"]: f["ref"] for f in c.facts if f["period"] == P24}
        sub = next(f for f in c.facts if f["period"] == P24 and f["line"] == "Cost cut-off adjustments total")
        self.assertEqual(sub["total_of"], [refs["Tax cut-off"], refs["Other cut-off"]], "refs, as every other link between facts")
        self.assertTrue(all(f["role"] == "component" and f["stage"] == "adjustment" for f in c.facts if f["line"] in ("Tax cut-off", "Other cut-off")),
                        "the lines stay components: the detail check and the verifier read them as they did")

    def test_a_hidden_row_it_adds_is_said(self):
        _c, rows = self.view_rows(cutoff_rows(hidden=True))
        row_ = rows["Cost cut-off adjustments total"]
        self.assertEqual(row_["total_of"], ["Tax cut-off", "Other cut-off"], "the hidden row is no fact and no name")
        self.assertIn("hides", row_["write"])

    def test_a_running_subtotal_and_a_ratio_row_are_no_total_of_adjustments(self):
        _c, rows = self.view_rows(interleaved_rows())
        for line, row_ in rows.items():
            self.assertNotIn("total_of", row_, line)

    def test_every_item_under_other_considerations_is_a_row_whatever_its_size(self):
        """Five runs of 1719557 named 溢价 and the exposure and none of the three small items (116 yuan, 96.2万元, 1万元), which were notes only, below 1% of the net assets."""
        rows = [row(4, "Net assets per management", (313468,)), row(5, "Adjustments", (None,), "header"), row(6, "Impairment of receivables", (-4118,)),
                row(10, "Adjusted net assets", (309350,), "subtotal"), row(11, "Other considerations", (None,), "header"), row(12, "Premium of the property", (278278,)),
                row(13, "Fixed assets write-down", (0.116,)), row(14, "Long-term prepayments", (962,)), row(15, "Receivables at risk", (10,))]
        c = BC.build_bridge_contract(bridge("NAV", rows=rows, periods={"D": "2025-07-31"}), "NAV")
        seen = [r["line"] for t in CL.evidence_view(c)["supporting_tables"] for r in t["rows"]]
        for line in ("Premium of the property", "Fixed assets write-down", "Long-term prepayments", "Receivables at risk"):
            self.assertIn(line, seen)


class AmountsBelowTenThousandYuanAreShownInYuan(unittest.TestCase):
    """2026-12-15: the writer was told to write an amount below 一万元 in yuan and copied the view's 万元 field instead: 调减固定资产账面价值0.0116万元, where the team's page says
    116元. The view of a QoE/NAV contract shows such an amount in yuan; the others' figures and every other account's view are as they were."""

    def view(self):
        rows = [row(4, "Net assets per management", (313468,)), row(5, "Adjustments", (None,), "header"), row(6, "Impairment of receivables", (-4118,)),
                row(10, "Adjusted net assets", (309350,), "subtotal"), row(11, "Other considerations", (None,), "header"), row(12, "Premium of the property", (278278,)),
                row(13, "Fixed assets write-down", (0.116,)), row(14, "Receivables at risk", (10,))]
        c = BC.build_bridge_contract(bridge("NAV", rows=rows, periods={"D": "2025-07-31"}), "NAV")
        return c, CL.evidence_view(c)

    def test_a_small_amount_is_in_yuan_and_a_large_one_is_in_wan(self):
        _c, view = self.view()
        lines = {r["line"]: r["wan"] for t in view["supporting_tables"] for r in t["rows"]}
        self.assertEqual(lines["Fixed assets write-down"], ["116元"])
        self.assertEqual(lines["Receivables at risk"], [1.0], "10,000 yuan is not below 一万元")
        self.assertEqual(lines["Premium of the property"], [27827.8])

    def test_the_sentence_in_yuan_is_held_to_the_same_fact(self):
        c, _view = self.view()
        fact = next(f for f in c.facts if f["line"] == "Fixed assets write-down")
        self.assertAlmostEqual(abs(fact["value"]), 116.0, places=6)
        self.assertEqual(CL._wan(fact["value"]), 0.0116, "_wan itself is every account's and is unchanged")


if __name__ == "__main__":
    unittest.main(verbosity=2)
