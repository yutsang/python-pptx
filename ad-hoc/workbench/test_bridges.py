"""Finding and reading the QoE and NAV bridge tables of a databook (2026-12-14, agent.nav_qoe, phase 1). Free, no model, synthetic workbooks built here.

    python ad-hoc/workbench/test_bridges.py

The shape of the tables is what was measured on the one real example the team has (a tab each, formula-linked to the Financials, a Note column, typed-in
adjustments, a CHECK row that reads 0, some hidden rows); every figure and label below is made up. No workbook is committed: the file types are refused by
privacy_check, so each is built in a temporary folder, formulas AND the values Excel would have stored beside them (openpyxl writes formulas without a
result, and the reader asks for both).

What this holds: the tabs are found from their labels whatever they are called; the schedule tabs and balance sheet that carry the same words are not;
a CHECK row that does not read 0 rejects the table; hidden rows are read from the sheet's XML; two tables that both pass are reported as ambiguous and not
guessed; a databook without either table costs no read of the workbook beyond the frames the profile already has.
"""
from __future__ import annotations

import os
import re
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

import pandas as pd  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Alignment, Font, PatternFill  # noqa: E402

from fdd_utils.workbook import bridges as B  # noqa: E402


def inject(path, cached):
    """Put the result Excel would have stored beside each formula: {sheet index (1-based): {coordinate: number}}."""
    with zipfile.ZipFile(path) as z:
        members = {n: z.read(n) for n in z.namelist()}
    for index, values in cached.items():
        name = f"xl/worksheets/sheet{index}.xml"
        xml = members[name].decode("utf-8")
        for coord, value in values.items():
            xml, n = re.subn(rf'(<c r="{coord}"[^>]*><f>[^<]*</f>)<v></v>', rf"\g<1><v>{value}</v>", xml)
            assert n == 1, (coord, n)
        members[name] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in members.items():
            z.writestr(n, data)


def build(path, *, qoe_name="Tab C", nav_name="Tab D", check_value=0, second_qoe=False, with_tables=True, remark="", header_remark="", zero_row=False, hidden_remark=""):
    wb = Workbook()
    fin = wb.active
    fin.title = "Financials"
    fin["B100"], fin["F100"], fin["I100"], fin["K69"] = "EBITDA", 1000, 1500, 9000
    fin["B101"], fin["B102"], fin["B103"] = "Adjusted EBITDA", "示意性调整后", "Net assets"          # the sheet the bridges tie to carries their words too
    bs = wb.create_sheet("Tab B")                       # a balance-sheet-like tab that carries two of the words
    for i, label in enumerate(["Total assets", "Total equity", "示意性调整后", "所有者权益合计", "Net assets note"] + [f"Line {n}" for n in range(60)], start=2):
        bs.cell(i, 2, label)
        bs.cell(i, 4, 100 + i)
    cached: dict = {}
    if with_tables:
        q = wb.create_sheet(qoe_name)
        cached[len(wb.sheetnames)] = {}
        fill_qoe(q, cached[len(wb.sheetnames)], check_value, remark, header_remark, zero_row, hidden_remark)
        n = wb.create_sheet(nav_name)
        cached[len(wb.sheetnames)] = {}
        fill_nav(n, cached[len(wb.sheetnames)])
        if second_qoe:
            q2 = wb.create_sheet("Tab E")
            cached[len(wb.sheetnames)] = {}
            fill_qoe(q2, cached[len(wb.sheetnames)], 0)
    wb.save(path)
    inject(path, cached)
    return path


def put(ws, store, coord, formula, value):
    ws[coord] = formula
    store[coord] = value


def fill_qoe(ws, store, check_value, remark="", header_remark="", zero_row=False, hidden_remark=""):
    ws["B2"] = "Quality of earnings"
    if header_remark:
        ws["G3"] = "Management comments"                                    # a column title above the first figures: it is not a remark
        ws["B13"], ws["G13"] = "Other cut-off effects", header_remark       # a label with no figure, a remark to the right of it, below the first figures (a real databook has this)
        if zero_row:
            for col in "DEF":
                ws[f"{col}13"] = 0                                          # the same row with a zero in every period: not a label-only row to the reader, a line with nothing to quote
    if hidden_remark:
        ws["G8"] = hidden_remark                                            # a remark beside the row the sheet hides
    if remark:
        ws["G6"], ws["G7"] = remark, "ok"                     # a column to the right of the periods: a remark of the databook, and a stray short mark that is not one
    ws["C3"] = "Note"
    for col, label in zip("DEF", ("FY1", "FY2", "YTD")):
        ws[f"{col}3"] = label
    ws["B4"] = "Reported EBITDA"
    for col, value in zip("DEF", (1000, 1200, 700)):
        put(ws, store, f"{col}4", f"=Financials!{ {'D': 'F', 'E': 'G', 'F': 'H'}[col] }100", value)
    ws["B5"] = "Illustrative accounting adjustments"
    ws["B6"], ws["C6"] = "Impairment of receivables", 1
    ws["B7"], ws["C7"] = "Cut-off accruals", 2
    ws["B8"] = "Detail kept out of the table"
    for col, (a, b, c) in zip("DEF", ((-40, -50, -60), (10, 20, 30), (5, 5, 5))):
        ws[f"{col}6"], ws[f"{col}7"], ws[f"{col}8"] = a, b, c
    ws.row_dimensions[8].hidden = True
    ws["B9"] = "Illustratively adjusted EBITDA"
    for col, value in zip("DEF", (975, 1175, 675)):
        put(ws, store, f"{col}9", f"=SUM({col}4:{col}8)", value)
    # how the databook draws it, which the team's page keeps: a total in bold on grey, a line indented, a note number on a blue cell, a per cent row in blue italics
    ws["B9"].font = Font(bold=True)
    for col in "BCDEF":
        ws[f"{col}9"].fill = PatternFill("solid", fgColor="D9D9D9")
    ws["B6"].alignment = Alignment(indent=1)
    ws["C6"].fill = PatternFill("solid", fgColor="2E86C1")
    ws["B11"].font = Font(italic=True, color="1F4E9A")
    ws["B10"] = "Normalisation adjustments"
    ws["B11"], ws["C11"] = "Non-recurring revenue", 3
    for col, value in zip("DEF", (-25, 0, 10)):
        ws[f"{col}11"] = value
    ws["B12"] = "Normalised EBITDA"
    for col, value in zip("DEF", (950, 1175, 685)):
        put(ws, store, f"{col}12", f"={col}9+{col}11", value)
    ws["B14"] = "Other considerations"
    ws["B15"] = "Tax exposure"
    for col in "DEF":
        ws[f"{col}15"] = 0
    ws["B17"] = "CHECK"
    for col, c in zip("DEF", "IJK"):
        put(ws, store, f"{col}17", f"=Financials!{c}100-{col}9", check_value)


def fill_nav(ws, store):
    ws["B2"] = "Net assets"
    ws["C3"], ws["D3"] = "Note", "Latest balance sheet date"
    ws["B4"] = "Management net assets"
    put(ws, store, "D4", "='Tab B'!D4", 8000)
    ws["B5"] = "Illustrative accounting adjustments"
    ws["B6"], ws["C6"], ws["D6"] = "Write-down of equipment", 1, -300
    ws["B7"], ws["C7"], ws["D7"] = "Deferred expenses", 2, -100
    ws["B8"] = "Illustratively adjusted net assets"
    put(ws, store, "D8", "=SUM(D4:D7)", 7600)
    ws["B10"] = "Other considerations"
    ws["B11"], ws["D11"] = "Property valuation premium", 500
    ws["B13"] = "check"
    put(ws, store, "D13", "=Financials!K69-D8", 0)


class Shortlist(unittest.TestCase):
    def frames(self, **kw):
        path = os.path.join(tempfile.mkdtemp(prefix="br_"), "book.xlsx")
        build(path, **kw)
        return path, pd.read_excel(path, sheet_name=None, header=None, engine="openpyxl")

    def test_the_two_tabs_are_found_from_their_labels_whatever_they_are_called(self):
        # with the Financials tab and a balance-sheet-like tab beside them, which carry some of the same words
        for names in (("Tab C", "Tab D"), ("EBITDA bridge", "Adjusted equity"), ("附表1", "附表2")):
            with self.subTest(names=names):
                _path, frames = self.frames(qoe_name=names[0], nav_name=names[1])
                found = {(c.kind, c.sheet) for c in B.shortlist(frames)}
                self.assertEqual(found, {("QoE", names[0]), ("NAV", names[1])})

    def test_a_balance_sheet_tab_with_the_same_words_is_not_a_candidate(self):
        """示意性调整后 heads a column of the period tabs of almost every databook: alone, or with an equity total, it is nothing."""
        _path, frames = self.frames(with_tables=False)
        self.assertEqual(B.shortlist(frames), [])

    def test_a_book_without_the_tables_is_skipped_without_opening_the_workbook(self):
        path, frames = self.frames(with_tables=False)
        with mock.patch("openpyxl.load_workbook", side_effect=AssertionError("the workbook was opened")):
            located = B.locate(path, frames=frames, visible=list(frames))
        self.assertEqual((located.bridges, located.candidates, located.ambiguous), ({}, [], {}))

    def test_the_financials_tab_and_a_tab_that_only_has_the_period_columns_words_are_not_candidates(self):
        _path, frames = self.frames()
        self.assertEqual(B.shortlist({"Financials": frames["Financials"], "Tab B": frames["Tab B"]}), [], "two classes of EBITDA words at most, and one of net assets")
        # a Financials tab that does carry three classes: left out by its name, or by the name the profile gives it, and not when it is called something else
        rich = pd.DataFrame([["Reported EBITDA", 1], ["Adjusted EBITDA", 1], ["Normalised EBITDA", 1]])
        self.assertEqual([c.kind for c in B.shortlist({"Totals": rich})], ["QoE"])
        self.assertEqual(B.shortlist({"Financials": rich}), [], "by its name")
        self.assertEqual(B.shortlist({"Totals": rich}, exclude=["Totals"]), [], "as the profile names it")

    def test_a_hidden_sheet_is_not_a_candidate(self):
        _path, frames = self.frames()
        self.assertEqual({c.sheet for c in B.shortlist(frames, visible=["Financials", "Tab B"])}, set())

    def test_one_cell_is_one_piece_of_evidence(self):
        frame = pd.DataFrame([["Illustratively adjusted EBITDA", 1], ["Reported EBITDA", 1]])
        self.assertEqual(B.shortlist({"T": frame}), [], "two classes at most: the adjusted line is not also an EBITDA line")
        three = pd.DataFrame([["Reported EBITDA", 1], ["Adjusted EBITDA", 1], ["Normalised EBITDA", 1]])
        self.assertEqual([c.kind for c in B.shortlist({"T": three})], ["QoE"])

    def test_a_long_schedule_that_uses_the_words_is_not_a_candidate(self):
        frame = pd.DataFrame([[f"Net assets {i}", i] for i in range(600)] + [["EBITDA", 1], ["Illustrative", 1], ["Adjusted EBITDA", 1], ["Normalised", 1]])
        self.assertEqual(B.shortlist({"Long": frame}), [])


class ReadingATable(unittest.TestCase):
    def setUp(self):
        self.path = build(os.path.join(tempfile.mkdtemp(prefix="br_"), "book.xlsx"))

    def test_the_qoe_tab_is_read_with_its_formulas_values_notes_and_periods(self):
        bridge = B.read_bridge(self.path, "Tab C", "QoE")
        self.assertEqual((bridge.label_col, bridge.note_col, bridge.value_cols), ("B", "C", ["D", "E", "F"]))
        self.assertEqual(bridge.periods, {"D": "FY1", "E": "FY2", "F": "YTD"})
        rows = {r.label: r for r in bridge.rows}
        self.assertEqual(rows["Reported EBITDA"].values, {"D": 1000.0, "E": 1200.0, "F": 700.0})
        self.assertEqual(rows["Reported EBITDA"].formulas["D"], "=Financials!F100")
        self.assertEqual(rows["Reported EBITDA"].refs, ["Financials"])
        self.assertEqual(rows["Impairment of receivables"].note, "1")
        self.assertEqual(rows["Impairment of receivables"].formulas, {}, "a typed-in adjustment has no formula, and the reader says so")
        self.assertEqual(rows["Illustratively adjusted EBITDA"].kind, "subtotal")
        self.assertEqual(rows["Illustrative accounting adjustments"].kind, "header")
        self.assertEqual(bridge.ties_to, ["Financials"])

    def test_the_check_row_that_reads_zero_makes_it_a_bridge(self):
        bridge = B.read_bridge(self.path, "Tab C", "QoE")
        self.assertEqual((bridge.check_rows, bridge.check_ok, bridge.ok), ([17], True, True))
        nav = B.read_bridge(self.path, "Tab D", "NAV")
        self.assertEqual((nav.value_cols, nav.check_ok, nav.ties_to), (["D"], True, ["Tab B", "Financials"]))
        self.assertEqual({r.label: r.values["D"] for r in nav.rows if r.kind == "line"}["Property valuation premium"], 500.0)

    def test_a_check_row_that_does_not_read_zero_rejects_it(self):
        path = build(os.path.join(tempfile.mkdtemp(prefix="br_"), "bad.xlsx"), check_value=42)
        bridge = B.read_bridge(path, "Tab C", "QoE")
        self.assertEqual((bridge.check_ok, bridge.ok), (False, False))
        self.assertNotIn("QoE", B.locate(path).bridges)

    def test_how_the_databook_draws_a_row_is_read_with_the_row(self):
        """The team's page is the databook's table with its own bold, indent, fill and blue italics, so the reader keeps them with the row (they decide no figure and no check)."""
        bridge = B.read_bridge(self.path, "Tab C", "QoE")
        style = {r.label: r.style for r in bridge.rows}
        self.assertEqual(style["Illustratively adjusted EBITDA"], {"bold": True, "filled": True})
        self.assertEqual(style["Impairment of receivables"], {"indent": 1})
        self.assertEqual(style["Non-recurring revenue"], {"italic": True, "blue": True})
        self.assertEqual(style["Reported EBITDA"], {}, "a plain row has no style")
        self.assertEqual(bridge.note_header, "Note", "the note column is called what the databook calls it")

    def test_hidden_rows_are_read_from_the_sheets_xml_and_listed_when_they_hold_figures(self):
        self.assertEqual(B.hidden_rows(self.path, "Tab C"), {8})
        self.assertEqual(B.hidden_rows(self.path, "Tab D"), set())
        bridge = B.read_bridge(self.path, "Tab C", "QoE")
        self.assertEqual([r.label for r in bridge.hidden_with_values()], ["Detail kept out of the table"])
        self.assertIsNone(B.hidden_rows(self.path, "No such tab"))

    def test_a_block_an_agent_bound_is_read_the_same_way_and_held_to_the_same_check(self):
        whole = B.read_bridge(self.path, "Tab C", "QoE")
        block = B.read_range(self.path, "Tab C", "QoE", 2, 12)
        self.assertEqual(block.check_rows, [], "the CHECK row is below the block that was bound")
        self.assertIsNone(block.check_ok, "no CHECK row in the block: the caller sees that there is none")
        self.assertFalse(block.ok, "found by itself it would not be a bridge; a bound block is the agent's to defend")
        self.assertEqual([r.label for r in block.rows][0], "Quality of earnings")
        self.assertEqual(whole.rows[-1].label.lower(), "check")

    def test_an_unreadable_tab_or_a_tab_with_no_numbers_is_not_a_bridge(self):
        self.assertIsNone(B.read_bridge(self.path, "No such tab", "QoE"))
        self.assertIsNone(B.read_bridge(self.path, "Financials", "QoE", top=1, bottom=1))


class Locating(unittest.TestCase):
    def test_both_tables_are_found_without_knowing_a_name(self):
        path = build(os.path.join(tempfile.mkdtemp(prefix="br_"), "book.xlsx"), qoe_name="X1", nav_name="X2")
        located = B.locate(path)
        self.assertEqual({k: b.sheet for k, b in located.bridges.items()}, {"QoE": "X1", "NAV": "X2"})
        self.assertEqual(located.ambiguous, {})

    def test_two_tabs_that_both_pass_are_reported_and_not_guessed(self):
        path = build(os.path.join(tempfile.mkdtemp(prefix="br_"), "two.xlsx"), second_qoe=True)
        located = B.locate(path)
        self.assertNotIn("QoE", located.bridges)
        self.assertEqual(sorted(located.ambiguous["QoE"]), ["Tab C", "Tab E"])
        self.assertIn("NAV", located.bridges, "the other kind is not held up by it")

    def test_a_tab_with_the_words_and_no_check_row_is_a_candidate_and_not_a_bridge(self):
        path = build(os.path.join(tempfile.mkdtemp(prefix="br_"), "nocheck.xlsx"))
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb["Tab D"]["B13"] = None
        wb["Tab D"]["D13"] = None
        wb.save(path)
        located = B.locate(path)
        self.assertIn("NAV", {c.kind for c in located.candidates})
        self.assertNotIn("NAV", located.bridges)

    def test_a_book_without_the_tables_finds_nothing_and_says_so(self):
        path = build(os.path.join(tempfile.mkdtemp(prefix="br_"), "none.xlsx"), with_tables=False)
        located = B.locate(path)
        self.assertEqual((located.bridges, located.candidates, located.ambiguous), ({}, [], {}))


class WhenATableIsNotFound(unittest.TestCase):
    """The first run on the real example found the QoE tab and not the NAV one (2026-12-14): NAV had asked for all three of its classes, so a label worded
    another way lost it, and nothing said why. A NAV tab needs two, the near misses are reported with the classes they had, and one tab can be explained."""

    def frames(self, rows):
        return {"T": pd.DataFrame([[label, 1] for label in rows])}

    def test_a_nav_tab_with_its_key_word_and_one_other_kind_of_label_is_a_candidate(self):
        found = B.shortlist(self.frames(["Management net assets", "Illustratively adjusted net assets", "Write-down"]))
        self.assertEqual([(c.kind, c.classes) for c in found], [("NAV", ["adjusted", "nav"])])
        found = B.shortlist(self.frames(["管理层净资产", "其他考虑事项", "固定资产减值"]))
        self.assertEqual([(c.kind, c.classes) for c in found], [("NAV", ["considerations", "nav"])])

    def test_the_key_word_alone_is_a_near_miss_and_says_what_it_had(self):
        frames = self.frames(["Management net assets", "Write-down", "Deferred expenses"])
        self.assertEqual(B.shortlist(frames), [])
        near = B.near_misses(frames)
        self.assertEqual([(c.kind, c.classes) for c in near], [("NAV", ["nav"])])
        self.assertEqual(B.near_misses({"Financials": frames["T"]}), [], "the Financials tab is left out here too")

    def test_one_tab_can_be_explained_in_labels_and_missing_classes(self):
        report = B.why(self.frames(["Management net assets", "Illustratively adjusted NAV", "Write-down"]), "T")
        nav = report["kinds"]["NAV"]
        self.assertEqual(nav["matched"], {"adjusted": ["Illustratively adjusted NAV"], "nav": ["Management net assets"]})
        self.assertEqual((nav["missing"], nav["needs"], nav["key"]), (["considerations"], 2, "nav"))
        self.assertEqual(report["unmatched"], ["Write-down"])
        self.assertEqual(B.why({}, "No such tab"), {})

    def test_a_tab_called_what_the_table_is_is_a_candidate_whatever_its_labels_say(self):
        odd = pd.DataFrame([["Line one", 1], ["Line two", 2], ["Line three", 3]])
        for name, kind in (("NAV", "NAV"), ("nav", "NAV"), ("QoE", "QoE"), ("净资产", "NAV"), ("盈利质量", "QoE")):
            with self.subTest(name=name):
                self.assertEqual([(c.kind, c.sheet) for c in B.shortlist({name: odd})], [(kind, name)])
        self.assertEqual(B.shortlist({"NAV bridge draft": odd}), [], "only a tab that is called that and nothing else")
        self.assertEqual(B.near_misses({"NAV": odd}), [], "a candidate is not a near miss")

    def test_a_tab_with_that_name_and_no_check_row_is_still_not_a_bridge(self):
        path = build(os.path.join(tempfile.mkdtemp(prefix="br_"), "named.xlsx"), nav_name="NAV")
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb["NAV"]["B13"] = None
        wb["NAV"]["D13"] = None
        wb.save(path)
        located = B.locate(path)
        self.assertIn(("NAV", "NAV"), {(c.kind, c.sheet) for c in located.candidates})
        self.assertNotIn("NAV", located.bridges)

    def test_a_row_called_difference_is_not_a_check_row(self):
        path = build(os.path.join(tempfile.mkdtemp(prefix="br_"), "diff.xlsx"))
        from openpyxl import load_workbook
        wb = load_workbook(path)
        wb["Tab D"]["B13"] = "差异分析"
        wb.save(path)
        self.assertEqual(B.read_bridge(path, "Tab D", "NAV").check_rows, [])


class WhatAFormulaReads(unittest.TestCase):
    """B.local_rows: the rows of the table's own sheet a formula reads (the structure of a total: which lines it is worked out from)."""

    def test_the_rows_of_this_sheet_are_read_and_those_of_another_sheet_are_not(self):
        cases = {"=D14+D18": [14, 18], "=SUM(D7:D9)": [7, 8, 9], "=D4+SUM(D7:D9)": [4, 7, 8, 9], "=-F7": [7], "=$D$4*2": [4], "=Financials!D9+D4": [4],
                 "='Tab 1'!D9": [], "=SUM(Financials!D4:D9)": [], "=SUM('Tab 1'!D4:D9)+D3": [3], "=D5:D3": [3, 4, 5], "": [], "=1+2": []}
        for formula, expected in cases.items():
            with self.subTest(formula=formula):
                self.assertEqual(B.local_rows(formula), expected)

    def test_a_total_that_reads_no_row_of_its_sheet_has_no_lines_by_formula(self):
        rows = [B.BridgeRow(4, "Reported EBITDA", "", {"D": 5.0}, {}, {}, {}, [], "line", False),
                B.BridgeRow(5, "Adjusted EBITDA", "", {"D": 5.0}, {"D": "=Financials!D9"}, {}, {}, [], "line", False)]
        bridge = B.Bridge("QoE", "QoE", "B", "C", ["D"], {"D": "2024"}, rows, [], True, ["Financials"])
        self.assertIsNone(bridge.rows_adding_up_to(5))
        self.assertIsNone(bridge.rows_adding_up_to(99))


class TheFlag(unittest.TestCase):
    def test_it_is_on_unless_false_in_the_code_and_the_example_config_says_true(self):
        """2026-12-16, the owner: "merge NAV and QoE so the UI runs them". It was off until then; the tick box still decides per run, so a book that is not ticked is what it was."""
        import yaml
        from fdd_utils.agent import flag as F
        self.assertTrue(F.nav_qoe({}))
        self.assertTrue(F.nav_qoe({"agent": {}}))
        self.assertTrue(F.nav_qoe({"agent": {"nav_qoe": None}}))
        self.assertTrue(F.nav_qoe({"agent": {"nav_qoe": True}}))
        self.assertFalse(F.nav_qoe({"agent": {"nav_qoe": False}}), "false is the one way to turn it off")
        example = HERE.parents[1] / "fdd_utils" / "config.example.yml"
        self.assertIs(yaml.safe_load(example.read_text(encoding="utf-8"))["agent"]["nav_qoe"], True)

    def test_the_yi_threshold_is_the_teams_reading_in_the_code_and_zero_or_anything_but_a_positive_number_is_never(self):
        """2026-12-16, the owner: a settled value lives in the code, not in each machine's config.yml (the company's run of 2a566c5 still wrote 万元 because the key was not there). A
        key that is absent or empty is the team's reading, 100000000; 0, a negative or a word is 0 (never), as it always was."""
        import yaml
        from fdd_utils.agent import flag as F
        self.assertEqual([F.nav_qoe_yi_from(c) for c in ({}, {"agent": {}}, {"agent": {"nav_qoe_yi_from": None}}, {"agent": {"nav_qoe_yi_from": ""}})], [1e8] * 4)
        self.assertEqual([F.nav_qoe_yi_from({"agent": {"nav_qoe_yi_from": v}}) for v in (0, "x", -5, "0")], [0.0] * 4)
        self.assertEqual(F.nav_qoe_yi_from({"agent": {"nav_qoe_yi_from": 50000000}}), 5e7)
        example = HERE.parents[1] / "fdd_utils" / "config.example.yml"
        self.assertNotIn("nav_qoe_yi_from", yaml.safe_load(example.read_text(encoding="utf-8"))["agent"], "the example does not set what the code already says")

    def test_the_pages_look_for_a_reason_by_default_and_only_when_the_pages_exist(self):
        """2026-12-16, the owner: Hermes finds the reasons first (some are in the breakdowns). The key is read only with agent.nav_qoe: a book without the pages is what it was."""
        from fdd_utils.agent import flag as F
        self.assertEqual([F.nav_qoe_research(c) for c in ({}, {"agent": {}}, {"agent": {"nav_qoe_research": None}}, {"agent": {"nav_qoe_research": True}})], [True] * 4)
        self.assertFalse(F.nav_qoe_research({"agent": {"nav_qoe_research": False}}))
        self.assertFalse(F.pages_research({"agent": {"nav_qoe": False, "nav_qoe_research": True}}), "no pages, no research: a book without them is what it was")
        self.assertTrue(F.pages_research({"agent": {"nav_qoe": True}}))
        self.assertTrue(F.pages_research({}), "on with no key: the controller is told, and it only reads it for the pages' own accounts")
        self.assertFalse(F.pages_research({"agent": {"nav_qoe": False}}))
        self.assertFalse(F.pages_research({"agent": {"nav_qoe": True, "nav_qoe_research": False}}))

    def test_only_the_pages_module_the_flag_and_the_config_example_read_it(self):
        """The reader is called from one place: agent/nav_qoe.py (when to search, what the delivery says). The generator, the verifier and the session do not
        import it, so a book with the box unticked never meets it (test_nav_qoe_pages.py shows nothing is searched then)."""
        import subprocess
        out = subprocess.run(["git", "grep", "-lE", "workbook import bridges|workbook\\.bridges import|nav_qoe\\(", "--", "fdd_utils", "fdd_app.py"], capture_output=True, text=True,
                             cwd=str(HERE.parents[1])).stdout.split()
        allowed = ("fdd_utils/agent/flag.py", "fdd_utils/workbook/bridges.py", "fdd_utils/config.example.yml", "fdd_utils/agent/nav_qoe.py")
        self.assertEqual([p for p in out if p not in allowed], [])


if __name__ == "__main__":
    unittest.main(verbosity=1)
