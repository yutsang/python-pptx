"""The review workspace (ui/review_flow.py), driven with Streamlit's own test harness: ② data, ③ commentary, ④ deck. No provider is called.

    python ad-hoc/workbench/test_review_flow.py

Runs on a real workbook (name one in FDD_LAYOUT_WORKBOOK, or leave a databook in the repo folder) with the scripted writer; skipped without one
that has an account the agent could read differently. The model that answers in ② is a scripted policy that looks at the tab with the agent's
own tools and proposes a reading. What this cannot show is how the page looks in a browser.
"""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

from streamlit.testing.v1 import AppTest  # noqa: E402

from fdd_utils.agent import book as B  # noqa: E402
from fdd_utils.agent import controller as C  # noqa: E402
from fdd_utils.agent import workspace as W  # noqa: E402
from test_agent_controller import Policy, tool  # noqa: E402
import test_layout as TL  # noqa: E402   (the module, not its test classes: unittest would run them here too)


def app(work, path):
    import streamlit as st
    from fdd_utils.ui.review_flow import render_review_workspace
    st.session_state.setdefault("temp_path", path)
    render_review_workspace(st.session_state, factory=lambda _s: work)


def reading_policy(key):
    """Looks at the tab, then proposes the reading describe_account suggests, then says so."""
    def fn(user, results):
        names = [n for n, _ in results]
        if "describe_account" not in names:
            return tool("describe_account", account=key, shape=True)
        described = next(r["data"] for n, r in reversed(results) if n == "describe_account" and r.get("ok"))
        if "propose_layout" not in names:
            s = described["suggestion"]
            return tool("propose_layout", account=key, item_col=s.get("item_col", ""), category_col=s.get("category_col", ""), block_headings=bool(s.get("block_headings")))
        return {"answer": {"claims": [], "unresolved": ["I propose reading the tab differently; the labels it would give are below."]}}
    return Policy(fn)


class Walk(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        found = TL.find_reading()
        if not found:
            raise unittest.SkipTest("no workbook with an account whose tab the agent could read differently")
        cls.path, cls.key, cls.suggestion = found
        cls.work = TL.OnARealBook().open(cls.path)
        cls.out = tempfile.mkdtemp(prefix="review_")
        import contextlib
        import io
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            B.run_book(cls.work, issues_dir=None, out_path=str(Path(cls.out) / "book.pptx"))

    def run_app(self, work):
        return AppTest.from_function(app, kwargs={"work": work, "path": self.path}, default_timeout=90).run()

    def test_data_step_the_agent_looks_proposes_and_a_click_applies_it(self):
        agent = W.WorkSession(self.work.source, model=reading_policy(self.key), budget=C.Budget(max_steps=8))
        at = self.run_app(agent)
        self.assertFalse(at.exception, at.exception)
        at.session_state["agent_work"] = agent
        at.run()
        self.assertEqual([r.label for r in at.radio], ["Step"])
        at.selectbox(key="review_account").select(self.key).run()
        self.assertFalse(at.exception, at.exception)
        self.assertGreaterEqual(len(at.tabs), 3, "the table the deck draws, the schedule's rows, the columns of the tab")
        at.chat_input[0].set_value("the counterparties are missing, group them").run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(agent.layout_overrides, {}, "the agent proposes; nothing is applied")
        self.assertIn(self.key, agent.source.proposals)
        thread = at.session_state[f"review_chat_data_{self.key}"]
        self.assertEqual([m["role"] for m in thread], ["user", "assistant"])
        self.assertIn("propose", thread[1]["text"])
        at.button(key=f"review_layout_apply_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(agent.layout_overrides), 1)
        self.assertEqual(at.session_state["layout_overrides"], agent.layout_overrides)
        at.button(key=f"review_layout_clear_{self.key}").click().run()
        self.assertEqual(agent.layout_overrides, {})

    def test_commentary_step_accept_take_back_and_ask_for_a_change(self):
        at = self.run_app(self.work)
        at.session_state["agent_work"] = self.work
        at.session_state["review_stage"] = "comment"
        at.run()
        self.assertFalse(at.exception, at.exception)
        at.selectbox(key="review_comment_account").select(self.key).run()
        self.assertFalse(at.exception, at.exception)
        status = {v["account"]: v["status"] for v in self.work.candidates_view()}[self.key]
        if status == "accepted":
            at.button(key=f"review_unaccept_{self.key}").click().run()
            self.assertEqual({v["account"]: v["status"] for v in self.work.candidates_view()}[self.key], "validated")
            at.button(key=f"review_accept_{self.key}").click().run()
        self.assertEqual({v["account"]: v["status"] for v in self.work.candidates_view()}[self.key], "accepted")
        at.chat_input[0].set_value("shorter, please").run()
        self.assertFalse(at.exception, at.exception)
        thread = at.session_state[f"review_chat_comment_{self.key}"]
        self.assertEqual([m["role"] for m in thread], ["user", "assistant"])
        self.assertIn(self.key, self.work.source.candidates)

    def test_deck_step_writes_the_deck_from_what_was_accepted(self):
        at = self.run_app(self.work)
        at.session_state["agent_work"] = self.work
        at.session_state["review_stage"] = "deck"
        at.run()
        self.assertFalse(at.exception, at.exception)
        at.button(key="review_export").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertIsNotNone(at.session_state["agent_last_export"])

    def test_opening_the_review_reads_the_workbook_and_calls_no_model(self):
        at = self.run_app(self.work)
        self.assertFalse(at.exception, at.exception)
        self.assertTrue(at.button(key="review_open"))
        calls = getattr(self.work.model, "calls", 0)
        at.button(key="review_open").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(getattr(self.work.model, "calls", 0), calls)
        self.assertEqual(len(at.radio), 1)


if __name__ == "__main__":
    unittest.main()
