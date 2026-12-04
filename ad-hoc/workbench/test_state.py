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


class OneState(unittest.TestCase):
    """S1: the state is one object, saved and read back, dropped when the workbook changed."""

    def sample(self) -> S.BookState:
        line = S.LineState(statement="BS", name="其他应付款", tab="OP", value=7.2e7, status=S.SUPPORTED, insight=["92% of liabilities"], questions=["who lent it"])
        book = S.BookState(lines=[line], source_version="v1", pool={"H1": {"sheet": "S", "text": "x"}}, numbers={"720.00": "TABLES"},
                           trail=[{"step": 1, "node": "note", "line": "其他应付款"}], areas={"debt": {"state": "finding"}}, findings=[{"title": "T", "accounts": ["OP"]}])
        book.bindings["B1"] = S.Binding(id="B1", line="其他应付款", role="headline", sheet="OP", range="B5:K40", period_cols={"2022-09-30": 10},
                                       stage="Indicative adjusted", ties={"2022-09-30": {"status": "ties", "gap": 0.0}})
        line.headline = "B1"
        return book

    def test_the_names_the_survey_always_used_are_the_states_classes(self):
        from fdd_utils.agent import graph as G
        self.assertIs(G.Survey, S.BookState)
        self.assertIs(G.Line, S.LineState)

    def test_a_state_is_saved_and_read_back_whole(self):
        import json
        book = self.sample()
        back = S.BookState.from_dict(json.loads(json.dumps(book.to_dict(), ensure_ascii=False)))
        self.assertEqual(back.to_dict(), book.to_dict())
        self.assertEqual(back.headline_of(back.lines[0]).period_cols, {"2022-09-30": 10}, "a column is an int again after JSON")
        self.assertEqual(back.bindings["B1"].tie_summary(), "ties")
        self.assertEqual(back.findings_for(tab="OP")[0]["title"], "T")

    def test_a_saved_state_is_dropped_with_the_reason_when_the_workbook_changed_and_put_back_when_it_did_not(self):
        data = self.sample().to_dict()
        source = SimpleNamespace(source_version="v2", digest=None)
        why = S.restore(source, data)
        self.assertIn("source version v1", why)
        self.assertFalse(hasattr(source, "book_state"), "nothing of the old reading is put back")
        source = SimpleNamespace(source_version="v1", digest=None)
        self.assertIsNone(S.restore(source, data))
        self.assertEqual(source.book_state.lines[0].insight, ["92% of liabilities"])

    def test_attach_keeps_the_sessions_state_while_the_workbook_reads_the_same_and_reads_again_when_it_does_not(self):
        from unittest import mock
        built = []
        source = SimpleNamespace(source_version="v1", digest=None)
        with mock.patch.object(S, "build", side_effect=lambda src: built.append(1) or S.BookState(source_version=src.source_version)):
            first = S.attach(source)
            self.assertIs(S.attach(source), first)
            source.source_version = "v2"
            self.assertIsNot(S.attach(source), first)
        self.assertEqual(len(built), 2)

    def test_the_findings_keep_their_working_memory_on_the_state(self):
        import json
        import pandas as pd
        from fdd_utils.agent import findings as FD
        replies = [{"actions": [{"action": "ratio", "label": "r", "expr": "1000.0/2", "unit": "x"}, {"action": "area", "area": "cash", "verdict": "no_data", "why": "no cash line at all"}]},
                   {"actions": [{"action": "done"}]}]

        class Router:
            roles = ("primary",)
            i = 0

            def call_as(self, *a):
                Router.i += 1
                return {"content": json.dumps(replies[min(Router.i, len(replies)) - 1])}
        book = S.BookState()
        src = SimpleNamespace(bs_is_results={"balance_sheet": pd.DataFrame({"Description": ["Total assets"], "p": [10000000]}), "income_statement": None},
                              contracts={}, candidates={}, language="Eng", reconciliation=None)
        out = FD.investigate(src, Router(), state=book, max_steps=4)
        self.assertIs(out["findings"], book.findings)
        self.assertIs(out["areas"], book.areas)
        self.assertEqual(book.areas["cash"]["state"], "no_data")
        self.assertEqual(book.numbers["1000.00"], "TABLES", "a number is kept with where it was seen")
        self.assertEqual(book.numbers["500.00"], "worked out: r")
        self.assertEqual(book.inquiry["steps"], out["steps"])
        self.assertEqual(book.findings_calls, out["model_calls"])


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class SavedWithTheSession(unittest.TestCase):
    """S1 on a real book: with agent.explore on the state goes into the session file and comes back; off, the file is as it was."""

    @classmethod
    def setUpClass(cls):
        import contextlib
        import io
        from fdd_utils.agent.workspace import WorkSession
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            cls.on = WorkSession.open(WORKBOOK, config={"agent": {"explore": True}})
            cls.off = WorkSession.open(WORKBOOK, config={"agent": {}})

    def test_off_the_session_file_carries_no_state(self):
        self.off.state.lines[0].insight.append("x")
        self.assertNotIn("book_state", self.off.to_dict())

    def test_on_the_state_is_saved_and_read_back_with_the_session_and_a_changed_workbook_drops_it(self):
        import json
        book = self.on.state
        book.model_calls, book.explored = 3, True
        book.lines[0].insight = ["the agent's note"]
        data = json.loads(json.dumps(self.on.to_dict(), ensure_ascii=False, default=str))
        self.assertIn("book_state", data)
        self.on.source.book_state = None
        self.on._restore_state(data["book_state"])
        self.assertEqual(self.on.state.lines[0].insight, ["the agent's note"])
        self.assertIs(self.on.survey, self.on.source.book_state, "a state a model made is the session's survey again")
        data["book_state"]["source_version"] = "another"
        self.on.source.book_state = None
        self.on._restore_state(data["book_state"])
        self.assertIn("source version another", self.on.state_notice)
        self.assertEqual(self.on.state.lines[0].insight, [], "the state starts again from Python's reading")


if __name__ == "__main__":
    unittest.main()
