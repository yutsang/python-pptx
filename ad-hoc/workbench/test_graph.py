"""The Financials-first survey (fdd_utils/agent/graph.py): a state graph with a supervisor and gates, no model. Free.

    FDD_FLOW_WORKBOOK=<a databook .xlsx> python ad-hoc/workbench/test_graph.py

The graph is tried on a fake source (the nodes, the gates, the supervisor, the loop back) and, when a workbook is named or databook.xlsx is in the
repo folder, on a real book opened with a scripted writer: every line of the Financials is seen, the lines with no tab are the ones the
reconciliation says have none, and a second run takes the same steps.
"""
from __future__ import annotations

import json
import os
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import pandas as pd

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from fdd_utils.agent import graph as G  # noqa: E402

WORKBOOK = os.environ.get("FDD_FLOW_WORKBOOK") or str(ROOT / "databook.xlsx")


def frame(rows):
    cols = ["Financials_Account", "Date", "Financials_Value", "Tab_Account", "Match", "Mapping_Key", "Mapping_Status"]
    return pd.DataFrame([dict(zip(cols, r)) for r in rows], columns=cols)


def contract(detail=0, supporting=0, notes=0):
    facts = [{"basis": "raw_schedule"}] * detail + [{"basis": "supporting_table"}] * supporting + [{"basis": "financials"}] * 3
    return SimpleNamespace(facts=facts, notes=[{}] * notes)


def source(bs, contracts, mappings=None):
    return SimpleNamespace(reconciliation=(frame(bs), frame([])), contracts=contracts, mappings=mappings or {}, financials_sheet="Financials - X")


class Graph(unittest.TestCase):
    BS = [("Cash", "2024-12-31", 1000000, "Cash", "✅ Match", "Cash", "Mapped"),
          ("Total assets", "2024-12-31", 9000000, "-", "-", "-", "Skipped"),
          ("Deferred tax", "2024-12-31", 5000, "Not Found", "⚠️ Not Found", "DTA", "Mapped but missing tab"),
          ("Retained earnings", "2024-12-31", -7000, "Not Found", "⚠️ Not Found", "", "Not mapped")]

    def hits(self, table):
        return lambda src, query: table.get(query, [])

    def test_the_lines_are_listed_totals_are_skipped_and_a_line_with_no_tab_is_one_with_none(self):
        lines = G.inventory(source(self.BS, {}))
        self.assertEqual([(x.name, x.status, x.tab) for x in lines],
                         [("Cash", "new", "Cash"), ("Total assets", "skipped", ""), ("Deferred tax", "new", ""), ("Retained earnings", "new", "")])
        self.assertEqual(lines[0].value, 1000000.0)

    def test_the_supervisor_takes_the_lines_with_no_tab_before_the_ones_with(self):
        sv = G.Survey(lines=G.inventory(source(self.BS, {})))
        line, node = G.supervisor(sv)
        self.assertEqual((line.name, node), ("Deferred tax", "locate"))

    def test_a_gate_that_finds_nothing_under_the_name_sends_the_line_back_with_the_names_it_goes_by_and_then_it_is_alone(self):
        src = source(self.BS, {"Cash": contract(detail=5, notes=2)}, {"DTA": {"aliases": ["Deferred tax assets", "递延所得税资产"]}})
        with mock.patch.object(G, "_search", side_effect=self.hits({})) as search:
            sv = G.run_survey(src)
        dta = next(x for x in sv.lines if x.name == "Deferred tax")
        self.assertEqual(dta.status, "alone")
        self.assertEqual(dta.attempts["locate"], 2, "the name, then the aliases")
        self.assertTrue(dta.gaps and "Financials is all there is" in dta.gaps[0])
        self.assertIn(mock.call(src, "Deferred tax"), search.call_args_list)
        self.assertIn(mock.call(src, "Deferred tax assets"), search.call_args_list)
        goto = [t["goto"] for t in sv.trail if t["line"] == "Deferred tax"]
        self.assertEqual(goto, ["again", "next"])

    def test_a_line_with_no_alias_is_not_searched_a_second_time(self):
        src = source(self.BS, {"Cash": contract(detail=5)}, {})
        with mock.patch.object(G, "_search", side_effect=self.hits({})):
            sv = G.run_survey(src)
        re_ = next(x for x in sv.lines if x.name == "Retained earnings")
        self.assertEqual((re_.status, re_.attempts["locate"]), ("alone", 1))

    def test_hits_on_the_financials_sheets_are_not_support_and_partial_hits_are_near_not_located(self):
        full = {"sheet": "Deferred tax schedule", "address": "B2", "location": "Deferred tax schedule!B2", "text": "Deferred tax - X", "match": 1.0}
        partial = {"sheet": "Other current assets", "address": "B2", "location": "Other current assets!B2", "text": "Other current assets - X", "match": 0.67}
        own = {"sheet": "Financials - X", "address": "B9", "location": "Financials - X!B9", "text": "Deferred tax", "match": 1.0}
        src = source(self.BS, {"Cash": contract(detail=5)}, {})
        with mock.patch.object(G, "_search", side_effect=self.hits({"Deferred tax": [own, full], "Retained earnings": [own, partial]})):
            sv = G.run_survey(src)
        by = {x.name: x for x in sv.lines}
        self.assertEqual(by["Deferred tax"].status, "located")
        self.assertEqual([h["sheet"] for h in by["Deferred tax"].hits], ["Deferred tax schedule"], "the Financials sheet is not where its support is")
        self.assertEqual(by["Retained earnings"].status, "near")
        self.assertIn("for a person to say", by["Retained earnings"].gaps[0])

    def test_a_tab_that_gives_a_total_and_nothing_else_is_thin_and_one_with_notes_is_supported(self):
        with mock.patch.object(G, "_search", side_effect=self.hits({})):
            sv = G.run_survey(source(self.BS, {"Cash": contract(detail=1)}, {}))
            self.assertEqual(next(x for x in sv.lines if x.name == "Cash").status, "thin")
            sv = G.run_survey(source(self.BS, {"Cash": contract(detail=1, notes=1)}, {}))
            self.assertEqual(next(x for x in sv.lines if x.name == "Cash").status, "supported")

    def test_the_ceiling_stops_it_and_says_so(self):
        with mock.patch.object(G, "_search", side_effect=self.hits({})):
            sv = G.run_survey(source(self.BS, {"Cash": contract(detail=5)}), max_steps=1)
        self.assertEqual(sv.steps, 1)
        self.assertIn("ceiling of 1 steps", sv.stopped)

    def test_nothing_to_report_on_stops_at_the_first_gate(self):
        sv = G.run_survey(SimpleNamespace(reconciliation=None, contracts={}, mappings={}, financials_sheet=""))
        self.assertIn("no line to report on", sv.stopped)
        self.assertEqual(sv.steps, 0)


class Notes(unittest.TestCase):
    def test_the_same_words_noted_twice_on_a_line_are_kept_once(self):
        # 2026-12-06, the first real run with agent.explore: the same note twice on one line
        from fdd_utils.agent import graph as G
        line = G.Line(name="L", statement="BS", value=1.0)
        G._do_note(line, "the headline is the adjusted balance")
        event = G._do_note(line, "the headline is the adjusted balance")
        self.assertEqual((line.insight, event["gate"]), (["the headline is the adjusted balance"], "already noted on the line"))


class Supervisor(unittest.TestCase):
    def test_a_query_of_alternatives_is_searched_one_word_at_a_time_and_the_hits_are_put_together(self):
        """The first run with a model sent '质押, 担保, 到期日, 利率' eleven times and every search found nothing: the tool wants most of a query's
        words in one cell."""
        asked = []

        def call_tool(source, name, args):
            asked.append(args["query"])
            hits = [{"sheet": "S", "address": "A1", "location": "S!A1", "text": "质押 of x", "match": 1.0}] if args["query"] == "质押" else []
            return SimpleNamespace(ok=True, data={"hits": hits}, error=None)
        line = G.Line(statement="BS", name="长期借款", tab="长期借款")
        survey = G.Survey(lines=[line])
        with mock.patch("fdd_utils.agent.tools.call_tool", side_effect=call_tool):
            event = G._do_search(SimpleNamespace(), survey, line, "质押, 担保, 到期日, 利率", "pledges")
            again = G._do_search(SimpleNamespace(), survey, line, "质押, 担保", "again")
        self.assertEqual(asked, ["质押", "担保", "到期日", "利率"], "a word already searched on the line is not searched again")
        self.assertEqual(event["found"], 1)
        self.assertIn("质押: 1", event["gate"])
        self.assertEqual(survey.to_judge, ["H1"], "nothing is filed yet: the hit goes to the model to judge")
        self.assertIn("ignored", again["gate"])

    def test_only_the_hits_the_model_kept_are_filed_on_the_tab_as_notes_and_only_ones_it_was_shown(self):
        contract = SimpleNamespace(notes=[{"sheet": "S", "address": "Z9", "ref": "N1"}])
        source = SimpleNamespace(contracts={"长期借款": contract})
        line = G.Line(statement="BS", name="长期借款", tab="长期借款")
        survey = G.Survey(lines=[line], pool={"H1": {"sheet": "S", "address": "A1", "location": "S!A1", "text": "质押借款", "query": "质押"},
                                              "H2": {"sheet": "S", "address": "A2", "location": "S!A2", "text": "租赁保证金", "query": "保证"},
                                              "H9": {"sheet": "T", "address": "B1", "location": "T!B1", "text": "not shown", "query": "x"}},
                          to_judge=["H1", "H2"], judging="长期借款")
        event = G._do_keep(source, survey, line, ["H1", "H9"], "the loan is pledged")
        self.assertEqual(event["found"], 1, "H9 was never shown")
        self.assertEqual([n["ref"] for n in contract.notes], ["N1", "N2"])
        self.assertEqual(contract.notes[1]["text"], "质押借款")
        self.assertEqual(line.kept, ["N2"])

    def supervised(self, replies, bs=None, tabs=None):
        """supervise() over a fake source, a router that gives these replies in order, and one hit for 质押. Returns (survey, what each reply was shown)."""
        shown = []

        class Router:
            roles = ("primary", "escalation")

            def __init__(self):
                self.i = 0

            def call_as(self, role, system, user, max_tokens, label):
                shown.append(user)
                self.i += 1
                return {"content": json.dumps(replies[self.i - 1])}

        def call_tool(src, name, args):
            hits = [{"sheet": "S", "address": "A1", "location": "S!A1", "text": "质押 of x", "match": 1.0}] if args.get("query") == "质押" else []
            return SimpleNamespace(ok=True, data={"hits": hits}, error=None)
        src = source(bs or self.BASE, tabs if tabs is not None else {"Cash": contract(detail=5)})
        with mock.patch.object(G, "_search", side_effect=lambda s, q: []), mock.patch("fdd_utils.agent.tools.call_tool", side_effect=call_tool):
            survey = G.supervise(src, Router(), max_steps=len(replies))
        return survey, shown

    BASE = [("Cash", "2024-12-31", 1000000, "Cash", "ok", "Cash", "Mapped"), ("Deferred tax", "2024-12-31", 5000, "Not Found", "no", "DTA", "Mapped but missing tab")]

    def test_one_reply_carries_several_steps_and_the_hits_are_judged_in_the_next_reply_on_the_line_they_were_found_for(self):
        survey, shown = self.supervised([
            {"actions": [{"action": "open", "line": "Cash"}, {"action": "search", "line": "Cash", "query": "质押"},
                         {"action": "note", "line": "Cash", "note": "one account, nothing odd"}, {"action": "note", "line": "Deferred tax", "note": "5k, ignore"}]},
            {"actions": [{"action": "keep", "hits": ["H1"]}]},
            {"actions": [{"action": "done", "why": "enough"}]}])
        cash = next(x for x in survey.lines if x.name == "Cash")
        self.assertEqual(survey.model_calls, 3)
        self.assertIn("Cash", survey.opened, "an account it opened stays in the state for the whole survey")
        self.assertIn("HITS TO JUDGE", shown[1])
        self.assertIn("H1 | for Cash", shown[1])
        self.assertEqual(cash.kept, ["N1"], "the keep named no line: the hit is filed on the line it was found for")
        self.assertEqual(survey.to_judge, [], "judged hits are not offered again")
        self.assertEqual(cash.insight, ["one account, nothing odd"], "what it understood is in the state, in its own words")
        self.assertIn("you noted: one account, nothing odd", shown[1])
        self.assertEqual(survey.trail[-1]["gate"], "the model is satisfied")

    def test_a_hit_it_is_shown_and_does_not_judge_in_the_next_reply_is_dropped(self):
        survey, shown = self.supervised([
            {"actions": [{"action": "search", "line": "Cash", "query": "质押"}, {"action": "note", "line": "Cash", "note": "x"}, {"action": "note", "line": "Deferred tax", "note": "y"}]},
            {"actions": [{"action": "note", "line": "Cash", "note": "z"}]},
            {"actions": [{"action": "done"}]}])
        self.assertIn("H1", shown[1])
        self.assertNotIn("HITS TO JUDGE", shown[2])
        self.assertEqual(next(x for x in survey.lines if x.name == "Cash").kept, [])

    def test_done_is_sent_back_twice_while_a_large_line_has_had_no_step_and_then_it_is_let_through(self):
        survey, shown = self.supervised([{"actions": [{"action": "done"}]}] * 3)
        self.assertEqual((survey.model_calls, survey.refused_done), (3, 2))
        self.assertIn("sent back: Cash, Deferred tax", [t for t in survey.trail if t["node"] == "done"][0]["gate"])
        self.assertEqual(survey.trail[-1]["gate"], "the model is satisfied")

    def test_a_step_on_a_line_that_is_not_in_the_state_or_a_word_already_searched_is_ignored(self):
        survey, _ = self.supervised([
            {"actions": [{"action": "search", "line": "No such line", "query": "质押"}, {"action": "open", "line": "No such line"},
                         {"action": "search", "line": "Cash", "query": "质押"}, {"action": "search", "line": "Cash", "query": "质押"},
                         {"action": "note", "line": "Cash", "note": "a"}, {"action": "note", "line": "Deferred tax", "note": "b"}]},
            {"actions": [{"action": "done"}]}])
        gates = [t["gate"] for t in survey.trail if t["node"] in ("search", "open")]
        self.assertEqual(gates[:2], ["no such line in STATE: ignored", "no such line in STATE: ignored"])
        self.assertIn("every word searched on this line before: ignored", gates[-1])


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class OnABook(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import contextlib
        import io
        import entity_trial
        from fdd_utils.agent import book as B
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            cls.work = B.open_book(WORKBOOK, model=entity_trial.ScriptedWriter("flash"), model_name="scripted")

    def test_every_line_is_seen_the_unmatched_ones_are_the_reconciliations_and_a_second_run_takes_the_same_steps(self):
        one = G.run_survey(self.work.source)
        two = G.run_survey(self.work.source)
        self.assertEqual(one.stopped, "")
        self.assertFalse([x.name for x in one.lines if x.status == G.NEW], "no line is left unseen")
        said = {u["financials_account"] for u in self.work.source.selection.unmatched_financials}
        self.assertEqual({x.name for x in one.unmatched()}, said)
        self.assertEqual([(t["node"], t["line"], t["gate"]) for t in one.trail], [(t["node"], t["line"], t["gate"]) for t in two.trail])


if __name__ == "__main__":
    unittest.main()
