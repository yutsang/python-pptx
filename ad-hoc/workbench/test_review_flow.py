"""The workspace (ui/review_flow.py): one tab per account, the workbook's tab on the left, what was read on the right, a chat with the agent
under them, and one OK per step (data, then comments). No provider is called.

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

    def test_the_workspace_is_the_page_of_a_single_file_and_a_batch_and_the_demo_keep_theirs(self):
        self.assertTrue(RF.workspace_on({}))
        self.assertFalse(RF.workspace_on({"workspace_mode": False}))
        self.assertFalse(RF.workspace_on({"batch_entity_order": ["a", "b"]}))

    def test_the_step_is_the_data_until_there_are_comments(self):
        self.assertEqual(RF.stage({}), "data")
        self.assertEqual(RF.stage({"ai_run_requested": True, "ai_results": None}), "data")
        self.assertEqual(RF.stage({"ai_results": {"a": {}}}), "comments")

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

    def run_app(self, work, **state):
        at = AppTest.from_function(app, kwargs={"work": work, "path": self.path}, default_timeout=120)
        for name, value in state.items():
            at.session_state[name] = value
        return at.run()

    def test_every_account_is_a_tab_with_its_own_chat_and_the_only_button_is_ok_and_nothing_asks_a_model(self):
        calls = getattr(self.work.model, "calls", 0)
        at = self.run_app(self.work)
        self.assertFalse(at.exception, at.exception)
        accounts = [k for k in self.work.source.contracts if k in self.work.source.dfs]
        self.assertEqual([t.label for t in at.tabs], accounts)
        self.assertEqual(len(at.chat_input), len(accounts), "a chat in each tab")
        self.assertEqual([b.key for b in at.button], ["ws_ok"], "no other button until the agent proposes something or a reading is in force")
        self.assertEqual(len(at.selectbox) + len(at.radio) + len(at.expander), 0, "no selector, no steps, no folded part: one page")
        self.assertEqual(getattr(self.work.model, "calls", 0), calls)

    def test_the_excel_side_shades_the_rows_that_were_read(self):
        from fdd_utils.agent import layout as LY
        df = self.work.source.dfs[self.key]
        view = RF._excel_view(self.work, df, LY.describe_account(self.work.source, self.key, rows=5))
        self.assertIsNotNone(view)
        html = view.to_html()
        self.assertIn("rgba(255, 200, 0, 0.22)", html, "the rows read as the schedule are shaded")
        first = int(next(r for r in df["__source_row_idx"] if r == r)) + 1
        self.assertIn(f">{first}</th>", html, "the window of the tab includes the first row that was read")

    def test_the_columns_the_figures_were_read_from_are_on_the_excel_side(self):
        """A tab with several stages side by side is read from one of them, often past the first screen (a real book: columns T to W of a tab
        whose first screen ends at P); the label columns then lead into them."""
        from fdd_utils.agent import layout as LY
        df = self.work.source.dfs[self.key]
        read = RF._read_columns(df)
        if not read:
            self.skipTest("this tab carries no stage columns")
        view = RF._excel_view(self.work, df, LY.describe_account(self.work.source, self.key, rows=5))
        self.assertLessEqual({LY.letter(c) for c in read}, set(view.data.columns))
        self.assertEqual(view.data.columns[0], "A")

    def test_the_rows_a_reading_gave_a_new_label_are_shaded_once_it_is_applied(self):
        """They leave the schedule for the deck's detail table (the first apply of a real book: rows 6 to 9 of a tab were read and not yellow)."""
        from fdd_utils.agent import layout as LY
        s = self.suggestion
        if not s.get("item_col"):
            self.skipTest("the suggested reading is block headings only")
        self.addCleanup(lambda: self.work.layout_overrides and self.work.clear_layout(self.key))
        self.work.set_layout(self.key, s["item_col"], s.get("category_col", ""), bool(s.get("block_headings")))
        df = self.work.source.dfs[self.key]
        d = LY.describe_account(self.work.source, self.key, rows=5)
        view = RF._excel_view(self.work, df, d)
        view._compute()
        shaded = {view.data.index[r] for r, _ in view.ctx}
        _sheet, raw = LY._raw_of(self.work.source, df)
        relabelled = {r + 1 for r in LY.labels_for(raw, d["layout_in_force"])[0]} & set(view.data.index)
        self.assertTrue(relabelled)
        self.assertTrue(relabelled <= shaded, sorted(relabelled - shaded))

    def test_the_agent_looks_proposes_and_a_click_applies_it_and_another_takes_it_back(self):
        agent = W.WorkSession(self.work.source, model=reading_policy(self.key), budget=C.Budget(max_steps=8))
        at = self.run_app(agent)
        at.chat_input(key=f"ws_input_{self.key}").set_value("the counterparties are missing, group them").run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(agent.layout_overrides, {}, "the agent proposes; nothing is applied")
        self.assertIn(self.key, agent.source.proposals)
        thread = at.session_state[f"ws_chat_{self.key}"]
        self.assertEqual([m["role"] for m in thread], ["user", "assistant"])
        self.assertEqual(sorted(b.key for b in at.button), sorted(["ws_ok", f"ws_apply_{self.key}"]), "Apply appears with the proposal, there is no Discard")
        at.button(key=f"ws_apply_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(agent.layout_overrides), 1)
        self.assertEqual(at.session_state["layout_overrides"], agent.layout_overrides)
        self.assertNotIn(self.key, agent.source.proposals)
        at.button(key=f"ws_undo_{self.key}").click().run()
        self.assertEqual(agent.layout_overrides, {})

    def test_yes_in_the_chat_applies_what_was_proposed_and_asks_no_model(self):
        agent = W.WorkSession(self.work.source, model=reading_policy(self.key), budget=C.Budget(max_steps=8))
        self.addCleanup(lambda: (agent.layout_overrides and agent.clear_layout(self.key), agent.source.proposals.clear()))
        at = self.run_app(agent)
        box = f"ws_input_{self.key}"
        at.chat_input(key=box).set_value("the counterparties are missing, group them").run()
        self.assertIn(self.key, agent.source.proposals)
        asked = agent.model.calls
        self.assertGreater(asked, 0)
        at.chat_input(key=box).set_value("Yes!").run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(agent.model.calls, asked, "yes is taken by the page, the agent is not asked")
        self.assertEqual(len(agent.layout_overrides), 1)
        self.assertNotIn(self.key, agent.source.proposals)
        said = [m["text"] for m in at.session_state[f"ws_chat_{self.key}"] if m["role"] == "assistant"]
        self.assertTrue(said[-1].startswith("Done."), said)
        self.assertEqual([b.key for b in at.button], sorted(["ws_ok", f"ws_undo_{self.key}"], key=lambda k: k != "ws_ok"), "Undo is there, Apply is gone")

    def test_yes_with_nothing_proposed_goes_to_the_agent_like_any_other_line(self):
        agent = W.WorkSession(self.work.source, model=reading_policy(self.key), budget=C.Budget(max_steps=8))
        self.addCleanup(lambda: (agent.layout_overrides and agent.clear_layout(self.key), agent.source.proposals.clear()))
        at = self.run_app(agent)
        at.chat_input(key=f"ws_input_{self.key}").set_value("yes").run()
        self.assertFalse(at.exception, at.exception)
        self.assertGreater(agent.model.calls, 0)
        self.assertEqual(agent.layout_overrides, {})

    def test_the_language_and_the_timings_are_not_on_the_page_of_step_two_and_come_back_in_step_three(self):
        self.assertTrue(RF.bare_page({}))
        self.assertFalse(RF.bare_page({"ai_results": {"a": {}}}))
        self.assertFalse(RF.bare_page({"workspace_mode": False}))
        self.assertFalse(RF.bare_page({"batch_entity_order": ["a"]}))

    def test_ok_in_step_two_asks_for_the_whole_book_and_the_page_waits_for_it(self):
        at = self.run_app(self.work)
        at.button(key="ws_ok").click().run()
        self.assertTrue(at.session_state["ai_run_requested"])
        self.assertTrue(any("Writing the comments" in i.value for i in at.info), [i.value for i in at.info])
        self.assertEqual(len(at.chat_input), 0, "typing now would stop the run")
        self.assertEqual(len(at.tabs), 0)


TEMPLATE = HERE.parents[1] / "fdd_utils" / "template.pptx"


@unittest.skipUnless(TEMPLATE.exists(), "needs fdd_utils/template.pptx to write the deck")
class Comments(unittest.TestCase):
    """Step 3, on a book the scripted writer wrote."""
    @classmethod
    def setUpClass(cls):
        found = TL.find_reading()
        if not found:
            raise unittest.SkipTest("no workbook with an account whose tab the agent could read differently")
        import shutil
        import tempfile
        import entity_trial
        cls.path = found[0]
        cls.tmp = tempfile.mkdtemp(prefix="review_comments_")
        copy = Path(cls.tmp) / "book.xlsx"
        shutil.copyfile(cls.path, copy)
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            cls.work = B.open_book(str(copy), model=entity_trial.ScriptedWriter("flash"), model_name="scripted-flash")
            cls.result = B.run_book(cls.work, issues_dir=None, out_path=str(Path(cls.tmp) / "book.pptx"))
        cls.key = next(iter(cls.work.source.candidates))

    @classmethod
    def tearDownClass(cls):
        import shutil
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def run_app(self):
        at = AppTest.from_function(app, kwargs={"work": self.work, "path": str(Path(self.tmp) / "book.xlsx")}, default_timeout=120)
        at.session_state["ai_results"] = B.results_for_deck(self.work)
        return at.run()

    def test_the_tabs_show_the_comment_beside_the_table_and_the_only_button_is_ok(self):
        at = self.run_app()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual([b.key for b in at.button], ["ws_ok"])
        self.assertEqual(at.button(key="ws_ok").label, "OK, make the deck")
        self.assertGreaterEqual(len(at.markdown), 1)
        self.assertTrue(any("Step 3" in m.value for m in at.markdown))

    def test_ok_in_step_three_writes_the_deck_and_offers_it(self):
        at = self.run_app()
        at.button(key="ws_ok").click().run()
        self.assertFalse(at.exception, at.exception)
        export = at.session_state["agent_last_export"]
        self.assertTrue(export.get("ok"), export)
        self.assertTrue(any("Deck written" in s.value for s in at.success), [s.value for s in at.success])

    def test_a_statement_in_a_tab_is_an_edit_that_is_accepted_when_it_passes_and_a_question_is_asked(self):
        from unittest import mock
        at = self.run_app()
        turn = type("T", (), {"text": "", "unresolved": [], "question": "", "report": {}, "ok": True, "stop_reason": ""})()
        with mock.patch.object(self.work, "edit", return_value=turn) as edit, mock.patch.object(self.work, "ask", return_value=turn) as ask:
            at.chat_input(key=f"ws_input_{self.key}").set_value("make it shorter").run()
            self.assertFalse(at.exception, at.exception)
            edit.assert_called_once_with("make it shorter", self.key, accept=True)
            ask.assert_not_called()
            at.chat_input(key=f"ws_input_{self.key}").set_value("why is the balance this high?").run()
            ask.assert_called_once()
            self.assertEqual(edit.call_count, 1)
        said = [m["text"] for m in at.session_state[f"ws_chat_{self.key}"] if m["role"] == "assistant"]
        self.assertIn("The comment stays as it was.", said[0], "an edit that changed nothing says so")


if __name__ == "__main__":
    unittest.main()
