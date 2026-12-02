"""The workspace (ui/review_flow.py): the tab on the left, what was read on the right, a chat with the agent under them. No provider is called.

    python ad-hoc/workbench/test_review_flow.py

Runs on a real workbook (name one in FDD_LAYOUT_WORKBOOK, or leave a databook in the repo folder); skipped without one that has an account the
agent could read differently. The model that answers in the chat is a scripted policy that looks at the tab with the agent's own tools and
proposes a reading. What this cannot show is how the page looks in a browser.
"""
from __future__ import annotations

import contextlib
import io
import sys
import unittest
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

from streamlit.testing.v1 import AppTest  # noqa: E402

from fdd_utils.agent import book as B  # noqa: E402
from fdd_utils.agent import controller as C  # noqa: E402
from fdd_utils.agent import workspace as W  # noqa: E402
from fdd_utils.ui import review_flow as RF  # noqa: E402
from test_agent_controller import Policy, tool  # noqa: E402
import test_layout as TL  # noqa: E402   (the module, not its test classes: unittest would run them here too)


def app(work, path):
    import streamlit as st
    from fdd_utils.ui.review_flow import render_workspace
    st.session_state.setdefault("temp_path", path)
    render_workspace(st.session_state, factory=lambda _s: work)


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


class Rows(unittest.TestCase):
    def test_rows_that_share_a_category_are_grouped_under_a_heading_by_the_decks_own_rule(self):
        df = pd.DataFrame({"x": [1]})
        df.attrs["presentation_detail_table"] = {
            "periods": ["2024-12-31"], "period_labels": {"2024-12-31": "2024年"},
            "rows": [{"label": "甲类-a", "values": {"2024-12-31": 5000.0}}, {"label": "甲类-b", "values": {"2024-12-31": 3000.0}},
                     {"label": "单独", "values": {"2024-12-31": 1000.0}}],
            "total_row": {"label": "合计", "values": {"2024-12-31": 9000.0}}}
        rows = RF._scrape_rows(df)
        self.assertEqual([r[""] for r in rows], ["▸ 甲类", "      a", "      b", "单独", "合计"])
        self.assertEqual([r.get("2024年") for r in rows], [None, 5.0, 3.0, 1.0, 9.0])

    def test_the_schedule_is_shown_when_there_is_no_ready_made_block(self):
        df = pd.DataFrame({"应付账款": ["甲", "乙"], "2024-12-31": [2000.0, 1000.0]})
        self.assertEqual([(r[""], r["2024-12-31"]) for r in RF._scrape_rows(df)], [("甲", 2.0), ("乙", 1.0)])

    def test_cells_read_like_excel_shows_them(self):
        self.assertEqual([RF._cell(v) for v in (None, float("nan"), 1234.5, 3.0, 12, "text")], ["", "", "1,234.5", "3", "12", "text"])

    def test_the_run_of_the_whole_book_locks_the_workspace_and_a_finished_one_does_not(self):
        self.assertTrue(RF.writing_all({"ai_run_requested": True, "ai_results": None}))
        self.assertFalse(RF.writing_all({"ai_run_requested": True, "ai_results": {"a": {}}}))
        self.assertFalse(RF.writing_all({"ai_run_requested": True, "ai_results": None, "book_error": "x"}))
        self.assertFalse(RF.writing_all({"ai_results": None}))


class Page(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        found = TL.find_reading()
        if not found:
            raise unittest.SkipTest("no workbook with an account whose tab the agent could read differently")
        cls.path, cls.key, cls.suggestion = found
        cls.work = TL.OnARealBook().open(cls.path)

    def run_app(self, work):
        return AppTest.from_function(app, kwargs={"work": work, "path": self.path}, default_timeout=90).run()

    def test_the_tab_the_read_result_and_the_chat_are_on_the_page_and_nothing_asks_a_model(self):
        calls = getattr(self.work.model, "calls", 0)
        at = self.run_app(self.work)
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(at.chat_input), 1)
        self.assertGreaterEqual(len(at.dataframe), 2, "the tab on the left, what was read on the right")
        self.assertEqual(len(at.expander), 1, "the comment, folded")
        self.assertEqual(getattr(self.work.model, "calls", 0), calls)
        self.assertEqual(len(at.radio), 0, "no steps, no tabs: one page")

    def test_the_excel_side_shades_the_rows_that_were_read(self):
        from fdd_utils.agent import layout as LY
        df = self.work.source.dfs[self.key]
        view = RF._excel_view(self.work, df, LY.describe_account(self.work.source, self.key, rows=5))
        self.assertIsNotNone(view)
        html = view.to_html()
        self.assertIn("rgba(255, 200, 0, 0.22)", html, "the rows read as the schedule are shaded")
        first = int(next(r for r in df["__source_row_idx"] if r == r)) + 1
        self.assertIn(f">{first}</th>", html, "the window of the tab includes the first row that was read")

    def test_the_agent_looks_proposes_and_a_click_applies_it_and_another_takes_it_back(self):
        agent = W.WorkSession(self.work.source, model=reading_policy(self.key), budget=C.Budget(max_steps=8))
        at = self.run_app(agent)
        at.selectbox(key="ws_account").select(self.key).run()
        at.chat_input[0].set_value("the counterparties are missing, group them").run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(agent.layout_overrides, {}, "the agent proposes; nothing is applied")
        self.assertIn(self.key, agent.source.proposals)
        thread = at.session_state[f"ws_chat_{self.key}"]
        self.assertEqual([m["role"] for m in thread], ["user", "assistant"])
        self.assertFalse(thread[1].get("can_use"), "a proposal is not a comment")
        at.button(key=f"ws_apply_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(agent.layout_overrides), 1)
        self.assertEqual(at.session_state["layout_overrides"], agent.layout_overrides)
        self.assertNotIn(self.key, agent.source.proposals)
        at.button(key=f"ws_undo_{self.key}").click().run()
        self.assertEqual(agent.layout_overrides, {})

    def test_write_the_comments_asks_for_the_whole_book_and_the_page_waits_for_it(self):
        at = self.run_app(self.work)
        at.button(key="ws_write_all").click().run()
        self.assertTrue(at.session_state["ai_run_requested"])
        self.assertTrue(any("Writing the comments" in i.value for i in at.info), [i.value for i in at.info])
        self.assertEqual(len(at.chat_input), 0, "typing now would stop the run")


if __name__ == "__main__":
    unittest.main()
