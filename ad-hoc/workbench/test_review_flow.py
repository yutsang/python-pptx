"""The workspace (ui/review_flow.py): processing the file writes the comments by itself; the page is then one review, a tab per account (its comment,
the workbook's tab, what was read), the agent's chat beside them, and one button, Make the deck. Python finds a reading to suggest and puts a card
on the tab. Where the run failed the tabs show the data only. No provider is called.

    python ad-hoc/workbench/test_review_flow.py

Runs on a real workbook (name one in FDD_LAYOUT_WORKBOOK, or leave a databook in the repo folder); skipped without one that has an account the
agent could read differently. The model that answers in the chat is a scripted policy that looks at the tab with the agent's own tools and
proposes a reading. What this cannot show is how the page looks in a browser.
"""
from __future__ import annotations

import contextlib
import io
import os
import re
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
from fdd_utils.agent import layout as LY  # noqa: E402
from fdd_utils.agent import workspace as W  # noqa: E402
from fdd_utils.ui import deck_job as DJ  # noqa: E402
from fdd_utils.ui import review_flow as RF  # noqa: E402
from test_agent_controller import Policy, tool  # noqa: E402
import test_layout as TL  # noqa: E402   (the module, not its test classes: unittest would run them here too)


REAL_ONE_CLICK = RF.one_click_download()          # this Python's Streamlit (the 3.9 cell of CI has at most 1.50): the page is asked what it does


def downloads(at):
    """Every control that says Download, as (label, disabled): the live download_button, or the greyed-out button an older Streamlit gets."""
    return ([(b.proto.label, b.proto.disabled) for b in at.get("download_button")] + [(b.label, b.disabled) for b in at.button if b.label == "Download"])


def flat(node):
    """Every element under a block of the page, in the order it is drawn."""
    for child in node.children.values():
        yield child
        if hasattr(child, "children"):
            yield from flat(child)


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


def _row(at):
    """The second layer: the accounts of the statement that is open."""
    return at.radio(key=f"ws_acct_{at.session_state['ws_stmt']}")


class Rows(unittest.TestCase):
    def test_a_findings_figure_of_a_thousand_or_more_is_written_with_its_decimal_not_as_a_power_of_ten(self):
        # 2026-12-07: 32574.7+3704.7 came out on the page as 3.628e+04万元
        line = RF._figure_line({"label": "有息负债", "expr": "32574.7+3704.7", "value": 36279.4, "unit": "万元"}, {"status": "ok"})
        self.assertIn("**36,279.4万元**", line)
        self.assertIn("**-0.93x**", RF._figure_line({"label": "cover", "expr": "(-705.7+366.1)/366.1", "value": -0.93, "unit": "x"}, {"status": "ok"}))

    def test_cells_read_like_excel_shows_them(self):
        self.assertEqual([RF._cell(v) for v in (None, float("nan"), 1234.5, 3.0, 12, "text")], ["", "", "1,234.5", "3", "12", "text"])

    def test_the_workspace_is_the_page_of_a_single_file_and_a_batch_and_the_demo_keep_theirs(self):
        self.assertTrue(RF.workspace_on({}))
        self.assertFalse(RF.workspace_on({"workspace_mode": False}))
        self.assertFalse(RF.workspace_on({"batch_entity_order": ["a", "b"]}))

    def test_a_question_goes_to_the_model_the_sidebar_names_now(self):
        """The session was opened with the model the sidebar named at the time; a person who changed it after a refusal went on asking the old one."""
        from types import SimpleNamespace
        work = SimpleNamespace(model=None, config={}, model_type="local", model_name=None, _clients={("primary", "local", "", "", "", None): "built with the old key"})
        RF._follow_model_choice(work, {"model_type": "dashscope", "model_name": "m1"})
        self.assertEqual((work.model_type, work.model_name), ("dashscope", "m1"))
        self.assertEqual(work._clients, {}, "the client is built again from config.yml as it is now, so a new key works without a restart")
        configured = SimpleNamespace(model=None, config={"agent": {"models": {"primary": {"provider": "workbench", "model": "x"}}}}, model_type="", model_name=None)
        RF._follow_model_choice(configured, {"model_type": "dashscope", "model_name": "m1"})
        self.assertEqual(configured.model_type, "", "agent.models.primary in config.yml wins, as in open_book")
        scripted = SimpleNamespace(model=object(), config={}, model_type="scripted", model_name="s")
        RF._follow_model_choice(scripted, {"model_type": "dashscope"})
        self.assertEqual(scripted.model_type, "scripted")
        self.assertEqual(RF._via(work), "dashscope / m1")

    def test_the_accounts_a_sentence_names_a_name_inside_a_longer_one_does_not_count(self):
        accounts = ["应付账款", "其他应付款", "应付款", "存货"]
        self.assertEqual(RF._named("其他应付款 的客商", accounts), ["其他应付款"])
        self.assertEqual(RF._named("应付账款 和 存货", accounts), ["应付账款", "存货"])
        self.assertEqual(RF._named("nothing here", accounts), [])
        self.assertEqual(RF._named("WARN about FAIR values", ["AR", "FA"]), [], "a name written in Latin letters is a word of its own")
        self.assertEqual(RF._named("the AR and FA balances", ["AR", "FA"]), ["AR", "FA"])

    def test_a_streamlit_without_bordered_containers_gets_plain_ones(self):
        from unittest import mock
        import streamlit as st
        real = st.container

        def old_container(*a, **k):
            if k:
                raise TypeError("container() got an unexpected keyword argument")
            return real()
        with mock.patch.object(st, "container", side_effect=old_container):
            with RF._bordered(), RF._box(100):
                pass

    def test_the_step_is_the_data_until_there_are_comments(self):
        self.assertEqual(RF.stage({}), "data")
        self.assertEqual(RF.stage({"ai_run_requested": True, "ai_results": None}), "data")
        self.assertEqual(RF.stage({"ai_results": {"a": {}}}), "comments")

    def test_the_run_of_the_whole_book_locks_the_workspace_and_a_finished_one_does_not(self):
        self.assertTrue(RF.writing_all({"ai_run_requested": True, "ai_results": None}))
        self.assertFalse(RF.writing_all({"ai_run_requested": True, "ai_results": {"a": {}}}))
        self.assertFalse(RF.writing_all({"ai_run_requested": True, "ai_results": None, "book_error": "x"}))
        self.assertFalse(RF.writing_all({"ai_results": None}))


class Rolling(unittest.TestCase):
    """The agent's work shown as it happens (2026-12-09: a chat turn or a deck showed a spinner and then everything at once)."""

    class Box:
        def __init__(self):
            self.shown, self.cleared = [], False

        def code(self, text, language=None):
            self.shown.append(text)

        def empty(self):
            self.cleared = True

    def test_each_model_call_and_tool_is_a_line_the_last_few_stay_and_the_box_is_cleared_at_the_end(self):
        from fdd_utils.agent.activity import emit
        box = self.Box()
        with RF._rolling(box, keep=3):
            emit("model_start", "primary · estimated input 9,000 tokens")
            emit("tool_start", "read_source_block")
            emit("tool", "AR: read_source_block · completed")
            emit("model_end", "primary · estimated · 4.2s")
        self.assertEqual(len(box.shown), 4)
        last = box.shown[-1].splitlines()
        self.assertEqual(len(last), 3, "the last three")
        self.assertIn("tool_start: read_source_block", last[0])
        self.assertIn("model_end: primary · estimated · 4.2s", last[-1])
        self.assertTrue(box.cleared)

    def test_a_box_that_cannot_be_drawn_does_not_stop_the_turn_and_nothing_is_kept_outside_it(self):
        from fdd_utils.agent import activity
        class Broken:
            def code(self, *a, **k):
                raise RuntimeError("gone")

            def empty(self):
                raise RuntimeError("gone")
        with RF._rolling(Broken()):
            activity.emit("tool", "x")
        self.assertIsNone(activity._sink.get(), "the sink is taken off when the turn ends")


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
        at.session_state["ws_tab"] = self.key               # the tab the person has open
        for name, value in state.items():
            at.session_state[name] = value
        return at.run()

    def clean(self):
        """The tests share one book: no reading in force and no proposal left over from another test."""
        self.work.source.proposals.clear()
        if self.work.layout_overrides:
            self.work.clear_layout(self.key)

    def test_where_there_are_no_comments_the_page_is_the_tabs_with_no_chat_and_no_button_and_Python_puts_its_own_finding_on_the_tab(self):
        self.clean()
        self.addCleanup(self.clean)
        calls = getattr(self.work.model, "calls", 0)
        at = self.run_app(self.work)
        self.assertFalse(at.exception, at.exception)
        accounts = [k for k in self.work.source.contracts if k in self.work.source.dfs]
        shown = [RF._unmarked(o) for o in _row(at).options]
        self.assertTrue(shown and set(shown) <= set(accounts))
        self.assertEqual(_row(at).value, self.key, "the account the page was on is the one open")
        self.assertEqual(len(at.chat_input), 0, "the agent is in step 3")
        self.assertEqual(len(at.selectbox) + len(at.expander), 0, "no selector, no folded part")
        self.assertEqual([r.label for r in at.radio if "Language" in str(r.label)], [], "no language selector")
        self.assertEqual([b.key for b in at.button], [f"ws_apply_{self.key}"],
                         "the tab Python found something in has its card with Apply; no OK (the run starts by itself) and no other button")
        self.assertIn(self.key, self.work.source.proposals)
        self.assertEqual(self.work.layout_overrides, {}, "a finding applies nothing")
        self.assertEqual(getattr(self.work.model, "calls", 0), calls, "Python looked, no model was asked")
        captions = [c.value for c in at.caption]
        self.assertTrue(any("示意性调整后" in c for c in captions), "the account's table (the indicative-adjusted periods): the one table")
        self.assertFalse(any(c.startswith("Read (千元)") for c in captions), "no second table of what was read")

    def test_apply_on_the_card_of_step_two_reads_the_tab_that_way_and_undo_takes_it_back(self):
        self.clean()
        self.addCleanup(self.clean)
        at = self.run_app(self.work)
        at.button(key=f"ws_apply_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(self.work.layout_overrides), 1)
        self.assertEqual(at.session_state["layout_overrides"], self.work.layout_overrides)
        self.assertNotIn(self.key, self.work.source.proposals)
        self.assertEqual([b.key for b in at.button], [f"ws_undo_{self.key}"], "Undo is there, the card is gone")
        at.button(key=f"ws_undo_{self.key}").click().run()
        self.assertEqual(self.work.layout_overrides, {})

    def test_the_statement_then_its_accounts_on_one_line_and_the_page_always_knows_which_is_open(self):
        # 2026-12-05, the owner: the rows took too much of the page, and statements and accounts became one row; 2026-12-07, the owner's photo:
        # that row wrapped to five lines on a book of 30 accounts. BS | IS, then the statement's accounts on one line that scrolls sideways.
        self.clean()
        self.addCleanup(self.clean)
        at = self.run_app(self.work)
        self.assertFalse(at.exception, at.exception)
        accounts = [k for k in self.work.source.contracts if k in self.work.source.dfs]
        by_statement = dict(RF._statements(self.work, accounts))
        self.assertEqual(sorted(sum(by_statement.values(), [])), sorted(accounts), "every account is in one statement")
        self.assertEqual([k for k in ("BS", "IS", "Other") if k in by_statement], list(by_statement), "BS, then IS")
        if len(by_statement) > 1:
            self.assertEqual(at.radio(key="ws_stmt").options, list(by_statement), "the first layer is the statements")
        stmt = at.session_state["ws_stmt"]
        self.assertEqual(stmt, next(g for g, items in by_statement.items() if self.key in items), "the statement of the open account")
        self.assertEqual(_row(at).options, by_statement[stmt], "the second layer is that statement's accounts only")
        self.assertEqual(_row(at).value, self.key, "the page opens on the account it was on")
        css = " ".join(m.value for m in at.markdown)
        self.assertIn("flex-wrap: nowrap; overflow-x: auto", css, "the accounts are one line that scrolls sideways")
        other = next((a for a in by_statement[stmt] if a != self.key), None)
        if other:
            _row(at).set_value(other).run()
            self.assertEqual(at.session_state["ws_tab"], other)
            self.assertEqual(sum(1 for c in at.caption if "示意性调整后" in c.value), 1, "only the open account is drawn")

    def test_the_workbooks_tab_is_shown_whole_from_its_first_row_and_every_column_up_to_the_limit(self):
        """A window around what was read showed no dates over a total whose detail rows were not read, and skipped the columns between the labels and
        the columns read: the person asked for the tab itself."""
        d = LY.describe_account(self.work.source, self.key, rows=200)
        view = RF._excel_view(self.work, self.work.source.dfs[self.key], d)
        _sheet, raw = LY._raw_of(self.work.source, self.work.source.dfs[self.key])
        self.assertEqual(view.data.index.min(), 1, "from the first row of the sheet")
        self.assertGreaterEqual(len(view.data.index), min(raw.shape[0], RF.EXCEL_ROWS))
        self.assertGreaterEqual(len(view.data.columns), min(raw.shape[1], RF.EXCEL_COLUMNS), "every column, not the label columns and the ones read")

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

    def test_the_language_the_detected_line_and_the_timings_are_not_on_the_page_at_any_stage(self):
        self.assertTrue(RF.bare_page({}))
        self.assertTrue(RF.bare_page({"ai_results": {"a": {}}}))
        self.assertFalse(RF.bare_page({"workspace_mode": False}))
        self.assertFalse(RF.bare_page({"batch_entity_order": ["a"]}))

    def test_while_the_run_writes_the_page_waits_and_nothing_can_be_typed(self):
        at = self.run_app(self.work, ai_run_requested=True, ai_results=None)
        self.assertFalse(any("Writing the comments" in i.value for i in at.info), "no line saying so: the progress bar is enough")
        self.assertEqual(len(at.chat_input), 0, "typing now would stop the run")
        self.assertEqual(len(at.radio), 0)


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
        cls.path, cls.read_key, cls.suggestion = found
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

    def setUp(self):
        """No model here: the reading of what the person means, which the page asks a model for and takes whatever it says (no list of words behind it, 2026-12-09),
        is answered as a model would, by the test: a message that asks for a shorter or a longer comment is an edit, a yes to a reading that waits applies it, any other is a question. A test that wants
        another answer patches it again."""
        from unittest import mock

        def model_reads(work, key, text, context, waiting=""):
            if waiting and re.fullmatch(r"yes|ok", text.strip(), re.I):
                return {"intent": "apply"}                                      # a yes to a reading that waits, as the model would answer it
            return {"intent": "edit" if re.search(r"shorter|longer", text) else "question", "instruction": text}
        patcher = mock.patch.object(RF, "_read_intent", side_effect=model_reads)
        patcher.start()
        self.addCleanup(patcher.stop)

    def run_app(self, tab=None, decision=None, step=None):
        at = AppTest.from_function(app, kwargs={"work": self.work, "path": str(Path(self.tmp) / "book.xlsx")}, default_timeout=120)
        at.session_state["ws_tab"] = tab or self.key        # the tab the person has open
        if step:
            at.session_state["ws_step"] = step
        at.session_state["ai_results"] = B.results_for_deck(self.work)
        if decision:
            at.session_state["delivery_decision"] = decision
        return at.run()

    def explore_on(self):
        """agent.explore for this test only, and an agent's binding on the open account's line (on its own tab, no facts filed), cleaned up after."""
        from fdd_utils.agent import state as S
        before = self.work.config
        self.work.config = {"agent": {"explore": True}}
        book = self.work.state
        line = book.line_of_tab(self.key)
        head = book.headline_of(line)
        b = S.Binding(id=book.next_binding_id(), line=line.name, role="support", kind="breakdown", sheet=head.sheet, range=head.range, region=list(head.region),
                      located_by=S.BY_AGENT, status=S.IN_FORCE, account=self.key, ties={"p": {"status": "differs"}}, why="a test range")
        book.bindings[b.id] = b
        line.supports.append(b.id)

        def undo():
            self.work.config = before
            book.bindings.pop(b.id, None)
            if b.id in line.supports:
                line.supports.remove(b.id)
            book.findings[:] = []
            book.inquiry = {}
        self.addCleanup(undo)
        return book, line, b

    def test_with_explore_step_two_is_the_working_paper_of_bindings_a_range_is_shown_on_its_sheet_and_a_person_can_reject_it(self):
        book, line, b = self.explore_on()
        at = self.run_app(step="2")
        self.assertFalse(at.exception, at.exception)
        at.selectbox(key="ws_bind_line").set_value(line.name).run()
        self.assertTrue(any(f"{b.sheet}!{b.range}" in e.label for e in at.expander), "the actual range, not a search guess")
        self.assertTrue(any("differs" in c.value for c in at.caption), "the range's reconciliation with the headline")
        self.assertTrue(any("Actual workbook cells" in c.value for c in at.caption) and len(at.dataframe) > 0)
        at.button(key=f"ws_reject_{b.id}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(book.bindings[b.id].status, "rejected")
        self.assertEqual(book.trail[-1]["phase"], "person", "the person's decision is on the trail")

    def test_with_explore_step_two_table_is_arrow_clean_and_a_range_shades_the_cells_read_darker_than_the_rest_of_it(self):
        # seen by eye 2026-12-05 (a local run of the page): 'Agent steps' mixed 1 and '' and pyarrow refused the column (Streamlit patched it and
        # logged a traceback); a headline's whole block was shaded alike, Audited and Mgt acc as much as the columns Python reads
        import pyarrow as pa
        from fdd_utils.agent import explore as X
        book, line, _ = self.explore_on()
        book.trail.append({"phase": "survey", "line": line.name, "node": "confirm"})
        self.addCleanup(book.trail.pop)
        rows = RF._binding_rows(book)
        self.assertTrue(any(r["Agent steps"] for r in rows) and any(not r["Agent steps"] for r in rows), "the test needs a line with steps and one without")
        pa.Table.from_pandas(pd.DataFrame(rows))                          # raises when a column mixes numbers and text
        head = book.headline_of(line)
        if not head.period_cols:
            self.skipTest("the headline has no columns read")
        r0, r1, c0, c1 = head.region
        index, columns = list(range(r0 + 1, r1 + 2)), list(range(c0, c1 + 1))
        shade = RF._range_shade(pd.DataFrame("", index=index, columns=[X.letter(c) for c in columns]), head)
        read = sorted(set(head.period_cols.values()) | {head.label_col})
        other = [c for c in columns if c not in read]
        self.assertTrue(all(shade.loc[r0 + 1, X.letter(c)] == RF.SHADE_READ for c in read))
        self.assertTrue(other and all(shade.loc[r0 + 1, X.letter(c)] == RF.SHADE_BOUND for c in other), "the rest of the range is shaded, lighter")

    def test_with_explore_the_account_shows_step_fours_findings_in_its_issues_and_not_its_bound_ranges_over_the_table_and_the_chat_is_given_the_line_state(self):
        from unittest import mock
        from fdd_utils.ui import review_flow as RF
        book, line, b = self.explore_on()
        book.findings[:] = [{"title": "A finding on this account", "severity": "high", "accounts": [self.key], "lines": [line.name], "bindings": [b.id],
                             "what": "w", "why": "", "ask": "", "figures": [], "checks": [], "areas": []}]
        at = self.run_app()
        self.assertFalse(at.exception, at.exception)
        self.assertTrue(any("Key finding · A finding on this account" in c.value for c in at.caption))
        self.assertFalse(any(e.label.startswith("🔗") for e in at.expander), "the bound ranges are on the Supporting step, not over the table")
        with mock.patch.object(RF.st, "session_state", {}):
            context = RF._context_for(self.work, self.key, {})
        self.assertIn("LINE STATE", context)
        self.assertIn("a test range", context)
        book.inquiry = {"steps": [{"kind": "finding", "text": "Finding 1"}]}
        four = self.run_app(step="4")
        self.assertFalse(four.exception, four.exception)
        self.assertTrue(any(c.value.startswith(f"Lines · {line.name}") and b.id in c.value for c in four.caption), [c.value for c in four.caption])

    def test_what_blocks_the_deck_is_on_the_button_of_the_account_and_inside_it_and_not_a_banner_of_reasons_over_the_page(self):
        accounts = [k for k in self.work.source.contracts if k in self.work.source.dfs]
        other = next(a for a in accounts if a != self.key)
        quiet = next(a for a in accounts if a not in (self.key, other))
        decision = {"status": "blocked", "findings": [
            {"code": "SOURCE_GAP", "severity": "review", "account": quiet, "message": "the workbook does not give: ageing of the balance (test)"},
            {"code": "HUMAN_CHECK", "severity": "review", "account": self.key, "message": "check against the source: 6 deferred note (test)"},
            {"code": "ACCOUNT_NOT_DRAFTED", "severity": "blocked", "account": self.key, "message": "has no accepted paragraph (test)"},
            {"code": "y", "severity": "review", "account": other, "message": "a figure to look at (test)"},
            {"code": "z", "severity": "review", "account": "", "message": "a line no tab was found for (test)"},
            {"code": "i", "severity": "info", "account": self.key, "message": "only information (test)"}]}
        at = self.run_app(decision=decision)
        self.assertFalse(at.exception, at.exception)
        accounts = [k for k in self.work.source.contracts if k in self.work.source.dfs]
        by_statement = dict(RF._statements(self.work, accounts))
        shown = _row(at).options
        self.assertTrue(any(o.startswith("🔴 ") and RF._unmarked(o) == self.key for o in shown), "the account that blocks the deck is marked red on its button")
        if other in by_statement[at.session_state["ws_stmt"]]:
            self.assertTrue(any(o.startswith("🟠 ") and RF._unmarked(o) == other for o in shown), "and the one to review orange")
        else:
            self.assertTrue(any(o.startswith("🟠 ") and RF._unmarked(o) == next(g for g, items in by_statement.items() if other in items)
                                for o in at.radio(key="ws_stmt").options), "and the statement of the one to review orange")
        if len(by_statement) > 1:
            self.assertTrue(any(o == "🔴 " + at.session_state["ws_stmt"] for o in at.radio(key="ws_stmt").options), "a statement carries its accounts' worst mark")
        self.assertTrue(any("has no accepted paragraph (test)" in e.value and e.value.lstrip("- ").startswith("Comment: ") for e in at.error),
                        "the reason is inside the account and says where it is")
        self.assertTrue(any("check against the source: 6 deferred note (test)" in c.value and c.value.startswith("ℹ") for c in at.caption),
                        "a note is a quiet line inside the account")
        self.assertFalse([o for o in _row(at).options if RF._unmarked(o) == quiet and o[0] in "🔴🟠"], "and an account that has only a note is not marked")
        self.assertFalse(any("a figure to look at" in e.value for e in list(at.error) + list(at.warning)), "another account's reason is not over this one")
        self.assertFalse(any("only information" in e.value for e in list(at.error) + list(at.warning)))
        self.assertFalse([e.value for e in list(at.error) + list(at.warning) + list(at.info) if "DELIVERY" in e.value], "no line over the page about the delivery")
        self.assertEqual([e.label for e in at.expander], ["🔴 1 blocks the deck · 1 note to check", "⚠ 1 about the deck as a whole"],
                         "what is wrong with the account is ONE expander under its comment; what is about the deck as a whole and can be set aside is one closed line at the end")
        self.assertFalse(at.expander[0].proto.expanded, "closed until the person opens it")

    def _submit(self, at):
        return next(b for b in at.button if b.label == "Dismiss the selected findings")

    def test_a_finding_that_does_not_hold_is_dismissed_on_the_page_with_a_reason_and_can_be_put_back(self):
        """2026-12-11: a false positive kept the deck blocked and the person had no way to say so. Then a button greyed out until the text box was left
        was clicked once and did nothing (the owner, and a review of 59763de): it is a form now, one reason for the findings picked, a reason of two
        characters is a reason, what cannot be waved off is not in the list, the mark goes when it is dismissed, and Undo brings it back."""
        import hashlib
        from fdd_utils.delivery import dismissal_key
        self.addCleanup(self.work.source.dismissed_issues.clear)
        message = "has no accepted paragraph (test)"
        decision = {"status": "blocked", "findings": [
            {"code": "ACCOUNT_NOT_DRAFTED", "severity": "blocked", "account": self.key, "message": message},
            {"code": "NO_CONTENT", "severity": "blocked", "account": self.key, "message": "nothing to send (test)"}]}
        at = self.run_app(decision=decision)
        self.assertFalse(at.exception, at.exception)
        k = dismissal_key("ACCOUNT_NOT_DRAFTED", self.key, message)
        scope = hashlib.sha1(str(self.key).encode("utf-8")).hexdigest()[:8]
        self.assertEqual(at.multiselect(key=f"dismiss_pick_{scope}").options, [f"ACCOUNT_NOT_DRAFTED: {message}"], "NO_CONTENT is not on the list")
        self.assertEqual(len(at.multiselect(key=f"dismiss_pick_{scope}").value), 1, "and the one that can be is picked, a person unticks what holds")
        self._submit(at).click().run()
        self.assertTrue(any("Say why" in e.value or "two characters" in e.value or "kept with a reason" in e.value for e in at.error), "no reason, no dismissal")
        self.assertEqual(self.work.source.dismissed_issues, {})
        at.text_input(key=f"dismiss_reason_{scope}").set_value("误判")
        self._submit(at).click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(list(self.work.source.dismissed_issues), [k], "one click on the form, once, with a reason of two characters")
        self.assertTrue(any("Dismissed" in c.value and "误判" in c.value for c in at.caption))
        self.assertFalse(any(message in e.value for e in at.error), "it is no longer a reason inside the account")
        self.assertTrue(any("nothing to send (test)" in e.value for e in at.error), "and the one that cannot be dismissed still is")
        at.button(key=f"undo_dismiss_{k}").click().run()
        self.assertEqual(self.work.source.dismissed_issues, {})
        self.assertTrue(any(message in e.value for e in at.error), "Undo puts it back")

    def test_one_reason_dismisses_the_findings_picked_together(self):
        """A red sentence is two findings of one account; a reason is not asked twice for one problem (a review of 59763de)."""
        import hashlib
        self.addCleanup(self.work.source.dismissed_issues.clear)
        decision = {"status": "blocked", "findings": [
            {"code": "ACCOUNT_RESIDUAL_HALLUCINATION", "severity": "blocked", "account": self.key, "message": "a figure the workbook does not give (test)"},
            {"code": "ACCOUNT_NOT_ACCEPTED", "severity": "blocked", "account": self.key, "message": "3 sentence(s) marked (test)"}]}
        at = self.run_app(decision=decision)
        scope = hashlib.sha1(str(self.key).encode("utf-8")).hexdigest()[:8]
        self.assertEqual(len(at.multiselect(key=f"dismiss_pick_{scope}").options), 2)
        at.text_input(key=f"dismiss_reason_{scope}").set_value("checked against the tab, it holds")
        self._submit(at).click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(self.work.source.dismissed_issues), 2, "both, with one reason")

    def test_findings_that_are_not_one_problem_are_not_ticked_beforehand_and_the_form_starts_clean_after_a_dismissal(self):
        """A review of 1f496ac: every finding ticked meant a blocking one went with the one the person meant, and an old reason and ticks came back after."""
        import hashlib
        self.addCleanup(self.work.source.dismissed_issues.clear)
        decision = {"status": "blocked", "findings": [
            {"code": "SOURCE_GAP", "severity": "review", "account": self.key, "message": "the workbook does not give: ageing (test)"},
            {"code": "SEMANTIC_OBJECTION", "severity": "blocked", "account": self.key, "message": "the reviewer's objection stands (test)"}]}
        at = self.run_app(decision=decision)
        scope = hashlib.sha1(str(self.key).encode("utf-8")).hexdigest()[:8]
        self.assertEqual(len(at.multiselect(key=f"dismiss_pick_{scope}").options), 2)
        self.assertEqual(at.multiselect(key=f"dismiss_pick_{scope}").value, [], "nothing is ticked for the person")
        from fdd_utils.delivery import dismissal_key
        # `options` lists what the person reads (the formatted label); `select` wants the value the widget holds, the dismissal key.
        # Inside a form nothing is sent until the button is clicked, so no run between the tick and the click (a run in between drops the tick).
        at.multiselect(key=f"dismiss_pick_{scope}").select(dismissal_key("SOURCE_GAP", self.key, "the workbook does not give: ageing (test)"))
        at.text_input(key=f"dismiss_reason_{scope}").set_value("ageing is not needed here")
        self._submit(at).click().run()
        self.assertEqual([v["code"] for v in self.work.source.dismissed_issues.values()], ["SOURCE_GAP"], "only the one that was ticked")
        self.assertEqual(at.text_input(key=f"dismiss_reason_{scope}").value, "", "and the reason of the last one is not left in the box")
        # What is left is one finding, and a lone finding is the one ticked beforehand; the tick of the one just dismissed is not carried over.
        self.assertEqual([k.split("|")[0] for k in at.multiselect(key=f"dismiss_pick_{scope}").value], ["SEMANTIC_OBJECTION"], "nor the old tick")

    def test_a_reason_of_punctuation_is_no_reason(self):
        import hashlib
        self.addCleanup(self.work.source.dismissed_issues.clear)
        decision = {"status": "blocked", "findings": [{"code": "ACCOUNT_NOT_DRAFTED", "severity": "blocked", "account": self.key, "message": "has no accepted paragraph (test)"}]}
        at = self.run_app(decision=decision)
        scope = hashlib.sha1(str(self.key).encode("utf-8")).hexdigest()[:8]
        at.text_input(key=f"dismiss_reason_{scope}").set_value("..")
        self._submit(at).click().run()
        self.assertEqual(self.work.source.dismissed_issues, {})
        self.assertTrue(any("reason" in e.value for e in at.error))

    def test_a_finding_about_the_deck_as_a_whole_can_be_dismissed_at_the_end_of_the_page(self):
        """A review of 59763de: SUMMARY_SPLICED, TABLE_LABELS_NOT_TRANSLATED and the like belong to no account's tab and had nowhere to be set aside."""
        import hashlib
        self.addCleanup(self.work.source.dismissed_issues.clear)
        decision = {"status": "review_required", "findings": [
            {"code": "LABELS_NOT_TRANSLATED", "severity": "review", "account": "", "message": "2 labels left in the databook's language (test)"},
            {"code": "NO_RESULTS", "severity": "blocked", "account": "", "message": "nothing to send (test)"}]}
        at = self.run_app(decision=decision)
        self.assertFalse(at.exception, at.exception)
        self.assertEqual([e.label for e in at.expander][-1], "🔴 2 about the deck as a whole")
        scope = hashlib.sha1(b"").hexdigest()[:8]
        self.assertEqual(len(at.multiselect(key=f"dismiss_pick_{scope}").options), 1, "NO_RESULTS cannot be")
        at.text_input(key=f"dismiss_reason_{scope}").set_value("the labels are names")
        self._submit(at).click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual([v["code"] for v in self.work.source.dismissed_issues.values()], ["LABELS_NOT_TRANSLATED"])

    def test_the_tab_has_the_comment_and_the_data_and_one_chat_and_the_deck_is_made_by_the_one_download_of_the_bar(self):
        at = self.run_app()
        self.assertFalse(at.exception, at.exception)
        self.assertNotIn("ws_ok", [b.key for b in at.button], "no Make the deck in the agent's window (the owner, 2026-12-17)")
        self.assertEqual([b.label for b in at.button if "deck" in b.label.lower() or "make" in b.label.lower()], [], "no button that makes the deck, anywhere")
        self.assertEqual(downloads(at), [("Download", not REAL_ONE_CLICK)], "one control that says Download on the whole page, and it is live on a Streamlit that can make the file on the click")
        self.assertEqual(len(at.chat_input), 1)
        captions = [c.value for c in at.caption]
        self.assertNotIn("Comment", captions, "no row of its own over the comment box")
        self.assertTrue(any("verified" in c for c in captions), "the counts are in the line under the box")
        self.assertTrue(any("示意性调整后" in c for c in captions), "the account's table is over the comment")
        self.assertEqual([r.label for r in at.radio if "Language" in str(r.label)], [], "no language selector")
        self.assertFalse(any("Detected" in s.value for s in at.success), "no detected-language line")

    def test_the_download_makes_the_deck_in_the_background_and_the_page_takes_it_in_with_one_line_and_no_chat_message(self):
        """One click = request() on the page's thread and deliver() on the download's, here driven directly (AppTest cannot click a download_button: a real browser does (Chrome, by hand on 2026-12-17;
        the report says what it saw). The page then adopts the finished copy, says it in one line, and offers nothing else."""
        at = self.run_app()
        self.assertFalse(at.exception, at.exception)
        holder = at.session_state[DJ.HOLDER]
        calls = getattr(self.work.model, "calls", 0)
        job, why = DJ.request(holder, self.work, {})
        self.assertIsNotNone(job, why)
        data = DJ.deliver(holder, self.work, {})
        self.assertTrue(data[:2] == b"PK" and len(data) > 5_000, "the bytes of a real deck")
        at.run()
        self.assertFalse(at.exception, at.exception)
        export = at.session_state["agent_last_export"]
        path = ((export.get("data") or {}).get("path"))
        self.assertTrue(path and os.path.exists(path), export)
        with open(path, "rb") as fh:
            self.assertEqual(fh.read(), data, "the file that was downloaded is the one this export wrote")
        self.assertEqual([e.value for e in at.error], [], "no red box: a draft is a message, and the person may take it and correct it in PowerPoint")
        self.assertTrue(any(c.value.startswith("✓ Deck made: ") and os.path.basename(path) in c.value for c in at.caption), [c.value for c in at.caption][:8])
        chat = at.session_state["ws_chat"] if "ws_chat" in at.session_state else []
        self.assertEqual([m for m in chat if m.get("deck")], [], "the chat carries no copy of the deck and no second download")
        self.assertEqual(downloads(at), [("Download", not REAL_ONE_CLICK)], "still the one control")
        self.assertEqual(getattr(self.work.model, "calls", 0), calls, "the deck of accepted comments asks a model for nothing")

    def test_while_the_deck_is_made_the_page_does_not_say_so_in_a_box_of_its_own(self):
        """2026-12-17, the owner: "The deck is being made in the background (the line under the bar says where it is). You can look around; edits and chat come back when it ends" is not shown.
        The page still holds back its edits and chat until the job ends."""
        import threading
        from unittest import mock
        at = self.run_app()
        self.assertFalse(at.exception, at.exception)
        gate = threading.Event()

        def target(work, guidance=None, pages_only=False):
            def run(job):
                gate.wait(30)
                return {"work": work, "error": "stopped by the test"}
            return run
        holder = at.session_state[DJ.HOLDER]
        try:
            with mock.patch.object(DJ, "deck_target", target):
                job, why = DJ.request(holder, self.work, {})
            self.assertIsNotNone(job, why)
            self.assertEqual(job.snapshot()["status"], "running")
            at.run()
            self.assertFalse(at.exception, at.exception)
            self.assertEqual([i.value for i in at.info if "background" in i.value], [], "no box that says the deck is being made in the background")
        finally:
            gate.set()
            job.thread.join(30)

    def test_a_closed_box_is_the_last_thing_on_the_page_and_the_bar_has_its_download(self):
        """2026-12-17, the owner: "all the collapsed boxes at the bottom of the page", and a Download at the right end of the bar of steps. The boxes of the Supporting step (same-tab
        evidence, the line's recorded activity) are made inside the step; they are drawn at the end, full width, under the chat and everything else. An open box is the step's own content."""
        at = self.run_app(step="2")
        self.assertFalse(at.exception, at.exception)
        closed = [e.label for e in at.expander if not e.proto.expanded]
        self.assertTrue(closed, "the Supporting step has closed boxes in this book")
        top = [(c.type, getattr(c, "label", "")) for c in at.main.children.values()]
        first = min(i for i, (kind, label) in enumerate(top) if kind == "expander" and label in closed)
        self.assertEqual([label for kind, label in top[first:] if kind != "expander"], [], "nothing is drawn under the first closed box but boxes")
        self.assertEqual([label for kind, label in top[first:] if kind == "expander" and label not in closed], [], "an open box stays up with the step's content")
        self.assertEqual(sorted(label for kind, label in top if kind == "expander" and label in closed), sorted(closed), "every closed box is on the page's own level, not inside a column or a tab")
        self.assertEqual(downloads(at), [("Download", not REAL_ONE_CLICK)], "the bar's one Download")

    def test_a_statement_in_a_tab_is_an_edit_and_a_question_is_asked(self):
        from unittest import mock
        at = self.run_app()
        turn = type("T", (), {"text": "", "unresolved": [], "question": "", "report": {}, "ok": True, "stop_reason": ""})()
        with mock.patch.object(self.work, "edit", return_value=turn) as edit, mock.patch.object(self.work, "ask", return_value=turn) as ask:
            at.chat_input(key="ws_input").set_value("make it shorter").run()
            self.assertFalse(at.exception, at.exception)
            edit.assert_called_once_with("make it shorter", self.key, accept=False)
            ask.assert_not_called()
            at.chat_input(key="ws_input").set_value("why is the balance this high?").run()
            ask.assert_called_once()
            self.assertEqual(edit.call_count, 1)
        said = [m["text"] for m in at.session_state["ws_chat"] if m["role"] == "assistant"]
        self.assertIn("the same as the comment you have", said[0], "an edit that changed nothing says so, and what to do")

    def test_a_question_the_model_did_not_answer_is_asked_again_up_to_three_times(self):
        from unittest import mock
        bad = type("T", (), {"text": "", "unresolved": [], "question": "", "report": {"model_error": "refused (test)"}, "ok": False, "stop_reason": "error"})()
        good = type("T", (), {"text": "answered", "unresolved": [], "question": "", "report": {}, "ok": True, "stop_reason": ""})()
        at = self.run_app()
        with mock.patch.object(RF, "time") as clock, mock.patch.object(self.work, "ask", side_effect=[bad, bad, good]) as ask:
            at.chat_input(key="ws_input").set_value("why is it this high?").run()
            self.assertFalse(at.exception, at.exception)
            self.assertEqual(ask.call_count, 3, "twice refused, the third answered")
            self.assertEqual(clock.sleep.call_count, 2)
        said = [m["text"] for m in at.session_state["ws_chat"] if m["role"] == "assistant"]
        self.assertEqual(said[-1], "answered")
        with mock.patch.object(RF, "time"), mock.patch.object(self.work, "ask", return_value=bad) as ask:
            at.chat_input(key="ws_input").set_value("and now?").run()
            self.assertEqual(ask.call_count, 3, "three tries and no more: every try is a paid call")
        said = [m["text"] for m in at.session_state["ws_chat"] if m["role"] == "assistant"]
        self.assertIn("refused (test)", said[-1])
        self.assertTrue(said[-1].endswith("(tried 3 times)"), said[-1])

    def test_a_sentence_the_verifier_refused_is_red_where_it_stands_and_one_it_could_not_check_is_orange(self):
        cand = type("C", (), {"outcome": {"verdicts": [{"text": "甲句。", "verdict": "failed"}, {"text": "乙句。", "verdict": "unverified"}, {"text": "丙句。", "verdict": "verified"},
                                                       {"text": "丁句。", "verdict": "verified_inference"}]}})()
        self.assertEqual(RF._coloured("甲句。乙句。丙句。丁句。", cand), ":red[甲句。]:orange[乙句。]丙句。:orange[丁句。]", "the agent's own inference is orange, as in the deck")
        self.assertEqual(RF._coloured("甲[1]句。", type("C", (), {"outcome": {"verdicts": [{"text": "甲[1]句。", "verdict": "failed"}]}})()), ":red[甲\\[1\\]句。]")

    def written(self, text="a new sentence"):
        """An edit that passes the verifier, as the session stores it: the new draft is in candidates over the previous one."""
        import copy
        work, key = self.work, self.key
        turn = type("T", (), {"text": "", "unresolved": [], "question": "", "report": {}, "ok": True, "stop_reason": "", "n": 99})()

        def edit(instruction, account="", accept=False, **_k):
            fresh = copy.deepcopy(work.source.candidates[account])
            fresh.claims_digest, fresh.accepted = "new-" + fresh.claims_digest, False
            fresh.outcome = dict(fresh.outcome, ok=True)
            work.source.candidates[account] = fresh
            return turn
        previous = work.source.candidates[key]
        was = previous.accepted
        self.addCleanup(lambda: (work.source.candidates.__setitem__(key, previous), setattr(previous, "accepted", was)))
        return edit, previous

    def test_a_new_comment_is_two_boxes_the_previous_and_the_new_with_keep_and_abandon_and_either_puts_it_back_to_one(self):
        from unittest import mock
        edit, previous = self.written()
        at = self.run_app()
        self.assertEqual([b.key for b in at.button if "keep" in str(b.key) or "abandon" in str(b.key)], [], "one box and no buttons while nothing is written")
        self.assertNotIn("Previous", [c.value for c in at.caption])
        with mock.patch.object(self.work, "edit", side_effect=edit):
            at.chat_input(key="ws_input").set_value("make it shorter").run()
        self.assertFalse(at.exception, at.exception)
        self.assertIs(self.work.source.candidates[self.key], previous, "the comment that stands is still the previous one")
        captions = [c.value for c in at.caption]
        self.assertIn("Previous", captions)
        self.assertIn("New", captions)
        self.assertEqual([b.key for b in at.button if str(b.key).startswith(("ws_keep_", "ws_abandon_"))], [f"ws_keep_{self.key}", f"ws_abandon_{self.key}"])
        self.assertEqual(([b.label for b in at.button if str(b.key).startswith(("ws_keep_", "ws_abandon_"))]), ["Keep", "Abandon"])
        left = next(c for c in at.columns if any(e.type == "caption" and "示意性调整后" in str(e.value) for e in flat(c)))
        seen = [getattr(e, "key", None) or str(getattr(e, "value", "")) for e in flat(left) if e.type in ("caption", "button")]
        first_box = next(i for i, v in enumerate(seen) if "verified" in v)
        self.assertLess(seen.index("Previous"), seen.index(f"ws_keep_{self.key}"), "the buttons are in the row of Previous and New ...")
        self.assertLess(seen.index(f"ws_abandon_{self.key}"), first_box, "... over the two boxes, not under them")
        at.button(key=f"ws_abandon_{self.key}").click().run()
        self.assertIs(self.work.source.candidates[self.key], previous, "abandoned: as it was")
        self.assertNotIn("Previous", [c.value for c in at.caption], "back to one box")
        with mock.patch.object(self.work, "edit", side_effect=edit):
            at.chat_input(key="ws_input").set_value("make it shorter").run()
        at.button(key=f"ws_keep_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        kept = self.work.source.candidates[self.key]
        self.assertIsNot(kept, previous)
        self.assertTrue(kept.accepted, "kept is accepted: the person has read both")
        self.assertNotIn("Previous", [c.value for c in at.caption], "back to one box")
        self.assertFalse(at.session_state["pptx_ready"], "a deck made before it has the old comment")

    def test_the_three_steps_are_the_states_of_the_graph_and_the_chat_stays_in_the_third(self):
        from fdd_utils.agent import graph as G
        at = self.run_app()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual((at.radio(key="ws_step").value, at.radio(key="ws_step").options), ("3", ["Financials", "Supporting", "Comments", "Key findings", "NAV & QoE"]),
                         "no step numbers (2026-12-05, the owner: the page should give its room to the account)")
        self.assertNotIn("**Review**", [m.value for m in at.markdown], "and no Review line over the tabs")
        self.assertEqual(len(at.chat_input), 1, "the agent chat is in step 3")
        one = self.run_app(step="1")
        self.assertFalse(one.exception, one.exception)
        self.assertTrue(any("reportable lines" in c.value for c in one.caption))
        self.assertEqual(len(one.chat_input), 0)
        self.assertTrue(any("Reconciliation" in df.value.columns for df in one.dataframe), "Financials line by line with its evidence status")
        five = self.run_app(step="5")
        self.assertFalse(five.exception, five.exception)
        self.assertTrue(any(m.value.startswith("#### NAV & QoE") for m in five.markdown), "the fifth step is the NAV and QoE pages (2026-12-16, the owner)")
        self.assertEqual(len(five.chat_input), 0)
        self.work.survey = None
        self.addCleanup(lambda: setattr(self.work, "survey", None))
        two = self.run_app(step="2")
        self.assertFalse(two.exception, two.exception)
        self.assertTrue(any("0 survey model replies" in c.value for c in two.caption), "no supervising model: said so")
        line = G.Line(statement="BS", name="X", tab=self.key, kept=["N5"], insight=["97% of liabilities"], looked=2)
        self.work.survey = G.Survey(lines=[line], model_calls=3, trail=[{"step": 1, "node": "search", "line": "X", "did": "'质押'", "gate": "质押: 2 -> 2 hit(s) to judge"},
                                                                      {"step": 2, "node": "keep", "line": "X", "did": "H1", "gate": "kept 1", "seen": "质押借款"}])
        two = self.run_app(step="2")
        self.assertTrue(any("3 survey model replies" in c.value for c in two.caption), [c.value for c in two.caption])
        self.assertTrue(any("97% of liabilities" in m.value for m in two.markdown), "the agent interpretation is distinct from the source")
        self.assertTrue(any("Agent interpretation" in m.value for m in two.markdown))
        self.assertTrue(any("Recorded activity for this line (2)" in e.label for e in two.expander))


    def test_what_the_supervising_model_searched_for_is_one_quiet_line_in_the_account(self):
        from fdd_utils.agent import graph as G
        line = G.Line(statement="BS", name="某科目", tab=self.key, kept=["N31", "N32"])
        survey = G.Survey(lines=[line], trail=[{"step": 1, "node": "search", "line": "某科目", "did": "'质押, 担保' (pledges)", "found": 6, "gate": "6 hit(s) to judge"},
                                              {"step": 2, "node": "search", "line": "other", "did": "'x'", "found": 9, "gate": ""}])
        self.work.survey = survey
        self.addCleanup(lambda: setattr(self.work, "survey", None))
        at = self.run_app()
        self.assertFalse(at.exception, at.exception)
        looked = [c.value for c in at.caption if c.value.startswith("🔎")]
        self.assertEqual(looked, ["🔎 The agent searched '质押, 担保' and kept 2 hit(s) as notes the comment may cite"], "only this account's searches")
        self.work.survey = None
        self.assertFalse([c for c in self.run_app().caption if c.value.startswith("🔎")], "nothing when no survey was made")

    def test_what_the_person_means_is_read_first_a_question_back_writes_nothing_and_the_conversation_goes_with_the_request(self):
        from unittest import mock
        turn = type("T", (), {"text": "", "unresolved": [], "question": "", "report": {}, "ok": True, "stop_reason": ""})()
        at = self.run_app()
        with mock.patch.object(RF, "_read_intent", return_value={"intent": "clarify", "ask": "Which sentence do you mean, the first or the second?"}), \
                mock.patch.object(self.work, "edit") as edit, mock.patch.object(self.work, "ask") as ask:
            at.chat_input(key="ws_input").set_value("change that").run()
            self.assertFalse(at.exception, at.exception)
            edit.assert_not_called()
            ask.assert_not_called()
        said = [m["text"] for m in at.session_state["ws_chat"] if m["role"] == "assistant"]
        self.assertEqual(said[-1], "Which sentence do you mean, the first or the second?")
        with mock.patch.object(RF, "_read_intent", return_value={"intent": "edit", "instruction": "shorten the second sentence: \"X\""}), \
                mock.patch.object(self.work, "edit", return_value=turn) as edit:
            at.chat_input(key="ws_input").set_value("the second one, shorter").run()
            sent = edit.call_args[0][0]
            self.assertTrue(sent.startswith('shorten the second sentence: "X"'), sent)
            self.assertIn("Conversation so far about this account", sent)
            self.assertIn("change that", sent, "what was said before is with the request")
            self.assertIn("Which sentence do you mean", sent)
            self.assertNotIn("the second one, shorter", sent.split("Conversation so far")[1], "the message itself is not the conversation")

    def test_an_edit_sees_the_paragraph_it_changes_even_when_the_last_answer_was_about_another_account(self):
        from fdd_utils.agent.controller import AgentController
        ctl = AgentController.__new__(AgentController)
        ctl.session, ctl.memory = self.work.source, type("M", (), {"history": [{"claims": [], "request": "x", "text": "y"}]})()
        text = ctl._earlier_answer(self.key)
        self.assertTrue(text.startswith("THE PARAGRAPH NOW"), text[:80])

    def hand_edit(self, text, verdicts=None, unresolved=(), reword=False):
        """A fake of work.edit for a hand-written comment: the agent returns the person's text, word for word (or reworded), with the verdicts given."""
        import copy
        work, key = self.work, self.key
        previous = work.source.candidates[key]
        was = previous.accepted
        self.addCleanup(lambda: (work.source.candidates.__setitem__(key, previous), setattr(previous, "accepted", was)))
        turn = type("T", (), {"text": "", "unresolved": list(unresolved), "question": "", "report": {}, "ok": True, "stop_reason": "", "n": 97})()

        def edit(instruction, account="", accept=False, **_k):
            fresh = copy.deepcopy(work.source.candidates[account])
            fresh.claims = [dict(fresh.claims[0], text=(text + "（改写）") if reword else text)]
            fresh.claims_digest, fresh.accepted, fresh.review = "hand-" + fresh.claims_digest, False, {}
            fresh.outcome = {"ok": not verdicts, "verdicts": verdicts or [{"text": text, "verdict": "verified", "findings": []}]}
            work.source.candidates[account] = fresh
            return turn
        return edit, previous

    def test_a_hand_edit_is_saved_at_once_the_agent_is_sent_a_message_by_itself_and_answers_that_there_is_no_problem(self):
        from unittest import mock
        edit, previous = self.hand_edit("我自己写的一段话，余额100万元。")
        at = self.run_app()
        at.button(key=f"ws_edit_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertTrue(at.text_area(key=f"ws_text_{self.key}").value.strip(), "the box holds the comment as it stands")
        at.button(key=f"ws_save_{self.key}").click().run()
        self.assertNotIn(self.key, at.session_state["ws_before_edit"] if "ws_before_edit" in at.session_state else {}, "an unchanged text sends nothing")
        at.button(key=f"ws_edit_{self.key}").click().run()
        at.text_area(key=f"ws_text_{self.key}").set_value("我自己写的一段话，余额100万元。").run()
        with mock.patch.object(self.work, "edit", side_effect=edit) as sent:
            at.button(key=f"ws_save_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertIn("THEIR TEXT:\n我自己写的一段话，余额100万元。", sent.call_args[0][0])
        kept = self.work.source.candidates[self.key]
        self.assertIsNot(kept, previous)
        self.assertTrue(kept.accepted, "their text is the comment")
        thread = at.session_state["ws_chat"]
        self.assertEqual([(m["role"], m["text"]) for m in thread[-2:]],
                         [("user", "I edited the comment. Please check it."), ("assistant", "I've checked what you wrote against the evidence: no problems. It is the comment now.")],
                         "a message goes to the agent by itself and the agent answers it")
        self.assertEqual(len(at.text_area), 0, "the box is closed")
        self.assertNotIn("Previous", [c.value for c in at.caption], "no Keep and Abandon: it is their comment")
        at.button(key=f"ws_undo_edit_{self.key}").click().run()
        self.assertIs(self.work.source.candidates[self.key], previous, "Undo edit puts the old one back")

    def test_a_hand_edit_with_something_the_evidence_does_not_support_is_marked_and_explained_and_still_their_comment(self):
        from unittest import mock
        verdicts = [{"text": "余额999万元。", "verdict": "failed", "findings": [{"severity": "failed", "code": "AMOUNT_NOT_IN_EVIDENCE", "message": "999万元 is in no figure the workbook carries"}]}]
        edit, previous = self.hand_edit("余额999万元。", verdicts=verdicts, unresolved=["核对银行对账单: no note says the statements were checked"])
        at = self.run_app()
        at.button(key=f"ws_edit_{self.key}").click().run()
        at.text_area(key=f"ws_text_{self.key}").set_value("余额999万元。").run()
        with mock.patch.object(self.work, "edit", side_effect=edit):
            at.button(key=f"ws_save_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        kept = self.work.source.candidates[self.key]
        self.assertTrue(kept.accepted and kept.review["status"] == "kept_by_person", "their decision stands against the verifier")
        said = at.session_state["ws_chat"][-1]["text"]
        self.assertIn("2 thing(s) do not hold up", said)
        self.assertIn("999万元 is in no figure the workbook carries", said)
        self.assertIn("no note says the statements were checked", said)
        self.assertTrue(any("Refused: 余额999万元。" in w.value for w in at.warning), "the sentence is marked in the comment, with what the verifier found")

    def test_a_hand_edit_the_agent_rewords_is_not_put_in_it_is_put_beside_theirs(self):
        from unittest import mock
        edit, previous = self.hand_edit("我自己写的一段话。", reword=True)
        at = self.run_app()
        at.button(key=f"ws_edit_{self.key}").click().run()
        at.text_area(key=f"ws_text_{self.key}").set_value("我自己写的一段话。").run()
        with mock.patch.object(self.work, "edit", side_effect=edit) as sent:
            at.button(key=f"ws_save_{self.key}").click().run()
        self.assertEqual(sent.call_count, 2, "it asks once more, saying the words were changed")
        self.assertIs(self.work.source.candidates[self.key], previous)
        self.assertIn("The agent reworded your text", at.session_state["ws_chat"][-1]["text"])
        self.assertIn("New", [c.value for c in at.caption])

    def test_what_the_person_means_is_read_first_a_question_back_writes_nothing_and_the_conversation_goes_with_the_request(self):
        from unittest import mock
        turn = type("T", (), {"text": "", "unresolved": [], "question": "", "report": {}, "ok": True, "stop_reason": ""})()
        at = self.run_app()
        with mock.patch.object(RF, "_read_intent", return_value={"intent": "clarify", "ask": "Which sentence do you mean, the first or the second?"}), \
                mock.patch.object(self.work, "edit") as edit, mock.patch.object(self.work, "ask") as ask:
            at.chat_input(key="ws_input").set_value("change that").run()
            self.assertFalse(at.exception, at.exception)
            edit.assert_not_called()
            ask.assert_not_called()
        said = [m["text"] for m in at.session_state["ws_chat"] if m["role"] == "assistant"]
        self.assertEqual(said[-1], "Which sentence do you mean, the first or the second?")
        with mock.patch.object(RF, "_read_intent", return_value={"intent": "edit", "instruction": "shorten the second sentence: \"X\""}), \
                mock.patch.object(self.work, "edit", return_value=turn) as edit:
            at.chat_input(key="ws_input").set_value("the second one, shorter").run()
            sent = edit.call_args[0][0]
            self.assertTrue(sent.startswith('shorten the second sentence: "X"'), sent)
            self.assertIn("Conversation so far about this account", sent)
            self.assertIn("change that", sent, "what was said before is with the request")
            self.assertIn("Which sentence do you mean", sent)
            self.assertNotIn("the second one, shorter", sent.split("Conversation so far")[1], "the message itself is not the conversation")

    def test_an_edit_sees_the_paragraph_it_changes_even_when_the_last_answer_was_about_another_account(self):
        from fdd_utils.agent.controller import AgentController
        ctl = AgentController.__new__(AgentController)
        ctl.session, ctl.memory = self.work.source, type("M", (), {"history": [{"claims": [], "request": "x", "text": "y"}]})()
        text = ctl._earlier_answer(self.key)
        self.assertTrue(text.startswith("THE PARAGRAPH NOW"), text[:80])

    def test_the_comment_can_be_written_by_hand_the_agent_checks_it_and_it_comes_back_beside_the_previous_one(self):
        from unittest import mock
        edit, previous = self.written()
        at = self.run_app()
        at.button(key=f"ws_edit_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        box = at.text_area(key=f"ws_text_{self.key}")
        self.assertTrue(box.value.strip(), "the box holds the comment as it stands")
        at.button(key=f"ws_save_{self.key}").click().run()
        self.assertEqual(at.session_state["ws_editing"] if "ws_editing" in at.session_state else None, None, "an unchanged text sends nothing")
        at.button(key=f"ws_edit_{self.key}").click().run()
        at.text_area(key=f"ws_text_{self.key}").set_value("我自己写的一段话，余额100万元。").run()
        with mock.patch.object(self.work, "edit", side_effect=edit) as sent:
            at.button(key=f"ws_save_{self.key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertIn("THEIR TEXT:\n我自己写的一段话，余额100万元。", sent.call_args[0][0])
        self.assertIs(self.work.source.candidates[self.key], previous, "nothing is replaced until Keep")
        self.assertIn("Previous", [c.value for c in at.caption])
        self.assertIn("New", [c.value for c in at.caption])
        self.assertEqual(len(at.text_area), 0, "the box is closed once the agent has it")

    def test_a_new_comment_the_verifier_objects_to_is_shown_beside_the_previous_and_the_person_can_keep_it_anyway(self):
        import copy
        from unittest import mock
        from fdd_utils.agent import export as EX
        work, key = self.work, self.key
        previous = work.source.candidates[key]
        was = previous.accepted
        self.addCleanup(lambda: (work.source.candidates.__setitem__(key, previous), setattr(previous, "accepted", was)))
        turn = type("T", (), {"text": "", "unresolved": [], "question": "", "report": {}, "ok": False, "stop_reason": "rejected", "n": 98})()

        def edit(instruction, account="", accept=False, **_k):
            fresh = copy.deepcopy(work.source.candidates[account])
            fresh.claims_digest, fresh.accepted, fresh.review = "obj-" + fresh.claims_digest, False, {}
            fresh.outcome = {"ok": False, "verdicts": [{"text": "余额999万元。", "verdict": "failed",
                                                        "findings": [{"severity": "failed", "code": "NO_SUCH_FIGURE", "message": "the figure is not in the evidence"}]}]}
            work.source.candidates[account] = fresh
            return turn
        at = self.run_app()
        with mock.patch.object(work, "edit", side_effect=edit):
            at.chat_input(key="ws_input").set_value("make it longer").run()
        self.assertFalse(at.exception, at.exception)
        self.assertIs(work.source.candidates[key], previous, "nothing is replaced until the person says so")
        said = [m["text"] for m in at.session_state["ws_chat"] if m["role"] == "assistant"]
        self.assertIn("the verifier objects to 1 sentence(s)", said[-1])
        self.assertIn("New", [c.value for c in at.caption])
        self.assertTrue(any("Refused: 余额999万元。" in w.value for w in at.warning), "what the verifier found is next to the new comment")
        self.assertEqual(at.button(key=f"ws_keep_{key}").label, "Keep anyway")
        at.button(key=f"ws_keep_{key}").click().run()
        kept = work.source.candidates[key]
        self.assertIsNot(kept, previous)
        self.assertTrue(kept.validated and kept.accepted, "the person's decision stands")
        self.assertEqual(kept.review["status"], "kept_by_person")
        self.assertEqual(kept.review["overruled"][0]["verifier"], ["NO_SUCH_FIGURE"])
        found = [f.message for f in EX.review_findings(work.source, [key]) if f.code == "VERIFIER_OVERRULED"]
        self.assertTrue(found and "the person kept it against the verifier" in found[0], found)

    def test_step_four_is_an_investigation_that_opens_accounts_and_works_ratios_out_and_sends_back_a_figure_that_does_not_recompute(self):
        import json
        from unittest import mock
        script = [{"action": "open", "account": self.key, "why": "the biggest line"},
                  {"action": "ratio", "label": "倍数", "expr": "6/3*100", "unit": "%"},
                  {"action": "finding", "title": "利息负担", "severity": "high", "what": "财务费用占收入比例高。", "why": "影响估值", "accounts": [self.key], "ask": "借款条款？",
                   "figures": [{"label": "编的数", "expr": "777/3*100", "value": 25900, "unit": "%"}]},
                  {"action": "finding", "title": "利息负担", "severity": "high", "what": "财务费用占收入比例高。", "why": "影响估值", "accounts": [self.key], "ask": "借款条款？",
                   "figures": [{"label": "倍数", "expr": "6/3*100", "value": 200, "unit": "%"}]},
                  {"action": "done", "why": "enough"}, {"action": "done"}, {"action": "done"}]

        class Router:
            roles = ("primary", "escalation")
            asked = []

            def __init__(self):
                self.i = 0

            def call_as(self, role, system, user, max_tokens, label):
                Router.asked.append((role, label))
                reply = script[self.i]
                self.i += 1
                return {"content": json.dumps(reply, ensure_ascii=False)}
        # 2026-12-05, the owner: opening step 4 starts it, no Start button; it starts once for the book, then Look again
        self.assertEqual(len([b for b in self.run_app(step="3").button if b.key == "ws_findings_go"]), 0)
        with mock.patch.object(self.work, "_router", return_value=Router()):
            at = self.run_app(step="4")
            job = at.session_state['ws_jobs']['findings']
            job.thread.join(60)
            self.assertEqual(job.snapshot()['status'], 'completed', job.snapshot()['error'])
            at.run()  # adoption happens on the main Streamlit thread
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(at.chat_input), 0, "the chat is in step 3")
        self.assertEqual(at.button(key="ws_findings_go").label, "Look again")
        asked = len(Router.asked)
        with mock.patch.object(self.work, "_router", return_value=Router()):
            at.run()
        self.assertEqual(len(Router.asked), asked, "shown again, it does not start again")
        self.assertEqual(Router.asked[0], ("escalation", "findings"))
        from fdd_utils.ui import review_flow as RF
        stored = RF._findings_of(self.work.state)["result"]                     # kept on the databook's one state, not on the page
        self.assertEqual([s["kind"] for s in stored["steps"]], ["open", "ratio", "sent_back", "finding", "gate", "gate", "done", "gap"])
        self.assertEqual(stored["areas"]["debt"]["state"], "not_looked", "an area it did not answer for is not shown as cleared")
        self.assertTrue(any("Not answered for" in c.value for c in at.caption), "and the page says so")
        self.assertEqual([f["title"] for f in stored["findings"]], ["利息负担"], "the finding with the number from nowhere was sent back and the corrected one recorded")
        text = " ".join(m.value for m in at.markdown)
        self.assertIn("利息负担", text)
        self.assertIn("✓ recomputed", text)
        self.assertIn(f"Opened {self.key}", text, "the steps that mattered stay on the page, folded")

    def test_raw_excel_is_a_switch_over_the_table_off_until_it_is_turned_on_and_the_table_is_in_wan(self):
        at = self.run_app()
        self.assertFalse(at.exception, at.exception)
        if RF.RAW_EXCEL not in [t.key for t in at.toggle]:
            self.skipTest("the open account has no table of its own to switch from")
        self.assertFalse(at.toggle(key=RF.RAW_EXCEL).value, "off: the account's table, not the 400 rows of the tab")
        self.assertFalse(any(c.value.startswith("Excel ·") for c in at.caption))
        self.assertTrue(any("示意性调整后 (万元)" in c.value for c in at.caption))
        view = RF._account_view(self.work, self.key)
        self.assertIsNotNone(view)
        self.assertEqual(view.data.attrs, {}, "a frame that carries the account's own frames in its attrs cannot be drawn")
        self.assertLessEqual(len(view.data), 60, "the account's table is a few rows, not the sheet")
        at.toggle(key=RF.RAW_EXCEL).set_value(True).run()
        self.assertFalse(at.exception, at.exception)
        self.assertTrue(any(c.value.startswith("Excel ·") for c in at.caption), "on: the workbook's own tab, as before")
        self.assertFalse(any("示意性调整后 (万元)" in c.value for c in at.caption))
        at.toggle(key=RF.RAW_EXCEL).set_value(False).run()
        self.assertTrue(any("示意性调整后 (万元)" in c.value for c in at.caption), "and off again")

    def test_the_run_events_are_at_the_bottom_of_supporting_and_not_over_the_account(self):
        events = [{"kind": "model_start", "text": "x"}]
        at = AppTest.from_function(app, kwargs={"work": self.work, "path": str(Path(self.tmp) / "book.xlsx")}, default_timeout=120)
        at.session_state["ws_tab"] = self.key
        at.session_state["ai_results"] = B.results_for_deck(self.work)
        at.session_state["ai_run_events"] = events
        at.run()
        self.assertFalse(any("Comments generation" in e.label for e in at.expander), "not over the table of step 3")
        at.session_state["ws_step"] = "2"
        at.run()
        self.assertFalse(at.exception, at.exception)
        self.assertTrue(any("Comments generation" in e.label for e in at.expander), "under Supporting")

    def test_the_comment_box_is_the_width_of_the_left_side_the_chat_is_not_counted(self):
        at = self.run_app()
        captions_of = lambda col: [e.value for e in flat(col) if e.type == "caption"]                                 # noqa: E731
        left = next(c for c in at.columns if any("示意性调整后" in v for v in captions_of(c)))
        counts = next(v for v in captions_of(left) if "verified" in v)
        self.assertLess(captions_of(left).index(next(v for v in captions_of(left) if "示意性调整后" in v)), captions_of(left).index(counts),
                        "the comment (its counts) is under the account's table, on the left")
        self.assertEqual([e.type for e in flat(left)].count("chat_input"), 0)

    def test_a_sentence_about_the_workbooks_tab_goes_to_the_agent_as_a_question(self):
        from unittest import mock
        at = self.run_app()
        turn = type("T", (), {"text": "ok", "unresolved": [], "question": "", "report": {}, "ok": True, "stop_reason": ""})()
        with mock.patch.object(self.work, "edit") as edit, mock.patch.object(self.work, "ask", return_value=turn) as ask:
            at.chat_input(key="ws_input").set_value("group the rows by category").run()
            self.assertFalse(at.exception, at.exception)
            ask.assert_called_once_with(f"[{self.key}] group the rows by category")
            edit.assert_not_called()

    def test_an_account_is_the_workbook_over_the_comment_on_the_left_and_the_chat_on_the_right(self):
        at = self.run_app()
        self.assertFalse(at.exception, at.exception)
        captions_of = lambda col: [e.value for e in flat(col) if e.type == "caption"]                                 # noqa: E731
        left = [c for c in at.columns if any("示意性调整后" in v for v in captions_of(c)) and any("verified" in v for v in captions_of(c))]   # the side, not the rows inside it
        right = [c for c in at.columns if any(e.type == "chat_input" for e in flat(c))]
        self.assertEqual((len(left), len(right)), (1, 1))
        left, right = left[0], right[0]
        self.assertIsNot(left, right)
        lc, rc = captions_of(left), captions_of(right)
        self.assertTrue("示意性调整后" in lc[0] and any("verified" in v for v in lc[1:]), f"top left the account's table, bottom left the comment: {lc}")
        self.assertFalse(any("示意性调整后" in v or "verified" in v for v in rc))
        self.assertTrue(rc[0].startswith("Agent ·"), "the chat is the whole right side")

    def test_yes_does_not_take_a_reading_the_page_itself_found_and_that_one_is_a_card_on_the_tab(self):
        from unittest import mock
        key = self.read_key
        self.work.source.proposals.clear()
        self.addCleanup(self.work.source.proposals.clear)
        turn = type("T", (), {"text": "", "unresolved": [], "question": "", "report": {}, "ok": True, "stop_reason": ""})()
        at = self.run_app(tab=key)
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(self.work.source.proposals[key].get("found_by"), "page")
        self.assertEqual([b.key for b in at.button].count(f"ws_apply_{key}"), 1, "one card, on the tab")
        with mock.patch.object(self.work, "ask", return_value=turn) as ask, mock.patch.object(self.work, "edit") as edit:
            at.chat_input(key="ws_input").set_value("ok").run()
            self.assertFalse(at.exception, at.exception)
            ask.assert_called_once()  # a follow-up inspects; it does not edit or apply a page-proposed reading
            edit.assert_not_called()
        self.assertEqual(self.work.layout_overrides, {})

    def test_a_reading_the_agent_proposes_in_step_three_is_a_card_in_the_chat_and_yes_applies_it_and_the_comment_stands(self):
        """The reading moves labels only. The rebinding that follows it withdraws the acceptance of an account whose other lines moved (8 new and 8 gone
        on a real book, the draft kept and verified); the person who has just applied it is the one who sees that, so it is accepted again."""
        from unittest import mock
        key, s = self.read_key, self.suggestion
        if key not in self.work.source.candidates:
            self.skipTest("the account with a reading has no comment in this run")
        accepted = [a for a, c in self.work.source.candidates.items() if c.accepted]
        self.assertIn(key, accepted)

        def restore():
            self.work.source.proposals.clear()
            if self.work.layout_overrides:
                self.work.clear_layout(key)
            for a in accepted:
                self.work.accept(a)
        self.addCleanup(restore)
        self.work.propose_layout(key, s.get("item_col", ""), s.get("category_col", ""), bool(s.get("block_headings")))     # what the agent's tool does
        at = self.run_app(tab=key)
        self.assertFalse(at.exception, at.exception)
        self.assertEqual([b.key for b in at.button].count(f"ws_apply_{key}"), 1, "the card is in the chat, and only there")
        with mock.patch.object(self.work, "ask", side_effect=AssertionError("yes asks no model")), mock.patch.object(self.work, "edit", side_effect=AssertionError("nor edits")):
            at.chat_input(key="ws_input").set_value("yes").run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(self.work.layout_overrides), 1)
        candidate = self.work.source.candidates[key]
        self.assertTrue(candidate.accepted, "the comment stands and is accepted again")
        said = [m["text"] for m in at.session_state["ws_chat"] if m["role"] == "assistant"]
        self.assertTrue(said[-1].startswith("Done.") and "stands" in said[-1], said)
        self.assertFalse(at.session_state["pptx_ready"], "a deck made before it draws the old labels")

    def test_a_statement_is_about_the_open_account_and_is_never_answered_with_which_account_and_a_name_in_it_moves_it(self):
        from unittest import mock
        turn = type("T", (), {"text": "", "unresolved": [], "question": "", "report": {}, "ok": True, "stop_reason": ""})()
        with mock.patch.object(self.work, "edit", return_value=turn) as edit:
            at = self.run_app()
            at.chat_input(key="ws_input").set_value("make it shorter").run()
            edit.assert_called_once_with("make it shorter", self.key, accept=False)
            said = [m["text"] for m in at.session_state["ws_chat"] if m["role"] == "assistant"]
            self.assertFalse(any("Which account" in t for t in said), said)
            self.assertIn(self.key, [c.value for c in at.caption if c.value.startswith("Agent")][0])
            other = next((a for a in self.work.source.contracts if a != self.key and a in self.work.source.dfs and a.isascii() is False), None)
            if other:
                at.chat_input(key="ws_input").set_value(f"{other} shorter please").run()
                edit.assert_called_with(f"{other} shorter please", other, accept=False)


class AccountTable(unittest.TestCase):
    """The account's table of the Comments step: 万元, the cells to its right, what stands under it. No workbook."""

    def frame(self, rhs):
        df = pd.DataFrame({"Description": ["a", "b"], "2025-12-31": [1.0, 2.0]})
        df.attrs["adjacent_detail_rows"] = rhs
        return df

    def test_a_balance_is_in_wan_with_a_decimal_and_a_second_one_under_a_wan(self):
        shown = [RF._wan(v) for v in (35207596.0, 0, 400, -484441, None, float("nan"), "text")]
        self.assertEqual(shown, ["3,520.8", "0.0", "0.04", "-48.4", "", "", "text"])

    def test_one_to_three_columns_right_of_the_table_keep_their_headings_and_more_are_merged_and_the_old_page_still_gets_its_column(self):
        from fdd_utils.ui import views as V
        three = self.frame([{"Description": "a", "Note X": "hello", "Detail 24": ""}, {"Description": "b", "Note X": "", "Detail 24": "second"}])
        split = V.build_account_display_dataframe(three, split_rhs=True)
        self.assertEqual(list(split.columns), ["Description", "2025-12-31", "Note X", "Detail 24"])
        self.assertEqual(split.loc[split["Description"] == "a", "Note X"].iloc[0], "hello")
        merged = V.build_account_display_dataframe(three)
        self.assertEqual(list(merged.columns), ["Description", "2025-12-31", V.REMARKS_COLUMN], "ui/processed.py looks for this one, and it is as before")
        four = self.frame([{"Description": "a", "H1": "1", "H2": "2", "H3": "3", "H4": "4"}])
        many = V.build_account_display_dataframe(four, split_rhs=True)
        self.assertEqual(list(many.columns), ["Description", "2025-12-31", V.REMARKS_COLUMN_SPLIT], "four are one column")
        self.assertIn("H4: 4", many[V.REMARKS_COLUMN_SPLIT].iloc[0])
        self.assertEqual(list(V.build_account_display_dataframe(self.frame([])).columns), ["Description", "2025-12-31"], "nothing on the right: nothing added")

    def test_a_note_just_under_the_table_is_a_line_and_one_far_below_above_or_not_a_note_is_not(self):
        from types import SimpleNamespace as NS
        notes = [{"kind": "same_tab_note", "ref": "N1", "row": 9, "address": "C10", "text": "账面计提完整"},
                 {"kind": "same_tab_note", "ref": "N2", "row": 40, "address": "C41", "text": "too far down"},
                 {"kind": "same_tab_note", "ref": "N3", "row": 3, "address": "X4", "text": "beside the table"},
                 {"kind": "other", "ref": "N4", "row": 8, "address": "C9", "text": "not a note of the tab"}]
        work = NS(source=NS(dfs={"A": pd.DataFrame({"__source_row_idx": [4.0, 5.0, 6.0]})}, contracts={"A": NS(notes=notes)}))
        self.assertEqual(RF._below_table(work, "A"), ["📝 N1 · C10 · 账面计提完整"])
        self.assertEqual(RF._below_table(work, "none"), [])

    def test_the_tables_filed_as_facts_are_one_row_per_figure_with_the_check_of_the_adjusted_basis(self):
        from types import SimpleNamespace as NS
        from fdd_utils.ai import evidence_contract as ec
        facts = [{"role": ec.ROLE_SUPPORT, "ref": "F40", "table": "T1", "table_title": "Ageing", "where": "Z15:AF22", "line": "within 1 year", "column": "Total",
                  "period": "2026-01-31", "value": 6197154.0, "adjusted_check": {"result": "adds to the adjusted balance"}},
                 {"role": ec.ROLE_COMPONENT, "ref": "F1", "line": "x", "value": 1.0},
                 {"role": ec.ROLE_SUPPORT, "ref": "F41", "table": "T1", "table_title": "Ageing", "where": "Z15:AF22", "line": "over 1 year", "column": "Total",
                  "period": "2026-01-31", "value": 100.0}]
        work = NS(source=NS(contracts={"A": NS(facts=facts)}))
        view = RF._support_view(work, "A")
        self.assertEqual(list(view["Ref"]), ["F40", "F41"], "only the support facts")
        self.assertEqual(list(view["万元"]), ["619.7", "0.01"])
        self.assertEqual(list(view["Adjusted basis"]), ["adds to the adjusted balance", "not established"])
        self.assertIsNone(RF._support_view(NS(source=NS(contracts={"A": NS(facts=[])})), "A"))

    SUPPORT = [  # a breakdown that does not add up to the account: net value of buildings against land, two columns, a subtotal, a row with a gap
        {"role": "supporting", "ref": "F40", "table": "T1", "table_title": "Net value by kind", "where": "B40:F50", "line": "buildings", "row": 41, "column": "Net value",
         "period": "2025-12-31", "value": 543_000_000.0, "adjusted_check": {"result": "differs"}},
        {"role": "supporting", "ref": "F41", "table": "T1", "table_title": "Net value by kind", "where": "B40:F50", "line": "land use rights", "row": 42, "column": "Net value",
         "period": "2025-12-31", "value": 121_000_000.0, "adjusted_check": {"result": "differs"}},
        {"role": "supporting", "ref": "F42", "table": "T1", "table_title": "Net value by kind", "where": "B40:F50", "line": "land use rights", "row": 42, "column": "Cost",
         "period": "2025-12-31", "value": 150_000_000.0, "adjusted_check": {"result": "differs"}},
        {"role": "supporting", "ref": "F43", "table": "T1", "table_title": "Net value by kind", "where": "B40:F50", "line": "合计", "row": 43, "column": "Net value",
         "period": "2025-12-31", "value": 664_000_000.0, "subtotal": True, "adjusted_check": {"result": "differs"}},
        {"role": "supporting", "ref": "F44", "table": "T2", "table_title": "", "where": "X1:Z4", "line": "within 1 year", "row": 2, "column": "Total",
         "period": "2025-12-31", "period_assumed": True, "value": 100.0},
        {"role": "supporting", "ref": "F45", "table": "T2", "table_title": "", "where": "X1:Z4", "line": "within 1 year", "row": 2, "column": "Total",
         "period": "2024-12-31", "value": 80.0},
        {"role": "component", "ref": "F1", "line": "x", "value": 1.0}]

    def test_the_other_tables_of_a_tab_are_tables_in_the_order_of_the_sheet_with_their_own_columns_and_what_the_check_said(self):
        from types import SimpleNamespace as NS
        tables = RF._support_tables(NS(source=NS(contracts={"A": NS(facts=self.SUPPORT)})), "A")
        self.assertEqual([t["id"] for t in tables], ["T1", "T2"], "one table a T-number; the component fact is not one")
        t1 = tables[0]
        self.assertEqual(list(t1["frame"].columns), ["Line", "Net value", "Cost"])
        self.assertEqual(list(t1["frame"]["Line"]), ["buildings", "land use rights", "合计"], "the sheet's rows, the subtotal where the sheet has it")
        self.assertEqual(list(t1["frame"]["Net value"]), [543_000_000.0, 121_000_000.0, 664_000_000.0])
        self.assertTrue(pd.isna(t1["frame"]["Cost"].iloc[0]), "a cell the sheet leaves empty is empty and not a 0")
        self.assertEqual((t1["title"], t1["where"], t1["check"], t1["assumed"]), ("Net value by kind", "B40:F50", "differs", []))
        t2 = tables[1]
        self.assertEqual(list(t2["frame"].columns), ["Line", "Total · 2025-12-31", "Total · 2024-12-31"], "a heading two periods share carries its period")
        self.assertEqual((t2["check"], t2["assumed"]), ("not established", ["2025-12-31"]), "no check said anything; one column was dated by the reader")
        self.assertEqual(RF._support_tables(NS(source=NS(contracts={"A": NS(facts=[])})), "A"), [])
        self.assertEqual(RF._support_tables(NS(source=NS(contracts={})), "none"), [])

    def test_the_lines_under_a_parent_are_in_the_table_under_it_marked_and_a_nil_one_is_not(self):
        """2026-12-09, the owner: the customers under a revenue line and the sub-accounts under a tax line were read in Excel. The deck's table leaves
        them out (they are not added into the total); the account's table keeps them, in the sheet's order, marked."""
        from fdd_utils.ui import views as V
        rows = ["租金收入", "甲公司", "乙公司", "丙公司", "物业管理费收入", "甲公司", "合计"]
        analysis = pd.DataFrame({"Description": rows, "__source_row_idx": [4, 5, 6, 7, 8, 9, 10],
                                 "2024-12-31": [0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0], "2025-12-31": [100.0, 60.0, 40.0, 0.0, 50.0, 50.0, 150.0]})
        types = {"租金收入": "detail", "甲公司": "breakdown", "乙公司": "breakdown", "丙公司": "breakdown", "物业管理费收入": "detail", "合计": "total"}
        analysis.attrs["row_types_by_description"] = types
        deck = analysis[analysis["Description"].isin(["租金收入", "物业管理费收入", "合计"])].copy()
        deck.attrs.update({"prompt_analysis_df": analysis, "row_types_by_description": types})
        old = V.build_account_display_dataframe(deck, split_rhs=True)
        self.assertEqual(list(old["Description"]), ["租金收入", "物业管理费收入", "合计"], "without the option the page of before is unchanged")
        new = V.build_account_display_dataframe(deck, split_rhs=True, with_breakdown=True)
        self.assertEqual(list(new["Description"]), ["租金收入", "↳ 甲公司", "↳ 乙公司", "物业管理费收入", "↳ 甲公司", "合计"],
                         "under their parent, in the sheet's order; 丙公司 is nil in every period and is not there")
        self.assertEqual(list(new["2025-12-31"]), [100.0, 60.0, 40.0, 50.0, 50.0, 150.0])
        self.assertNotIn("__non_additive", new.columns)

    def test_a_line_is_the_decks_by_its_place_in_the_sheet_and_a_nil_one_is_dropped_but_the_total_stays(self):
        """A review of 2026-12-09 (A.5): the deck's rows were found by name, so a line called 合计 or 审计费 that the deck shows in one block let every line of
        that name through from the other blocks; and the lines nil in every period (the deck's own table has them too) were all there."""
        from fdd_utils.ui import views as V
        rows = ["一期", "审计费", "合计", "二期", "审计费", "合计"]
        analysis = pd.DataFrame({"Description": rows, "__source_row_idx": [4, 5, 6, 7, 8, 9],
                                 "2025-12-31": [10.0, 10.0, 10.0, 0.0, 0.0, 0.0]})
        types = {"一期": "detail", "二期": "detail", "审计费": "detail", "合计": "total"}
        analysis.attrs["row_types_by_description"] = types
        deck = analysis.iloc[[0, 2]].copy()                                  # the deck shows 一期 and its 合计
        deck.attrs.update({"prompt_analysis_df": analysis, "row_types_by_description": types})
        shown = V.build_account_display_dataframe(deck, split_rhs=True, with_breakdown=True)
        self.assertEqual(list(shown["Description"]), ["一期", "↳ 审计费", "合计"], "the nil 二期 block is not let in by the name of its 合计 or 审计费")
        zero = analysis.assign(**{"2025-12-31": 0.0}).iloc[[0, 1, 2]].copy()
        nil = zero.copy()
        nil.attrs.update({"prompt_analysis_df": zero, "row_types_by_description": types})
        only = V.build_account_display_dataframe(nil, split_rhs=True, with_breakdown=True)
        self.assertEqual(list(only["Description"]), ["一期", "审计费", "合计"], "a table that is nil all through keeps what the deck shows of it, which says it is nil")
        # a total that is nil beside lines that are not (the 一期合计 / 二期合计 a sub-table leaves in 固定资产, 2026-12-10) is dropped too
        rows2 = ["一期", "合计", "二期合计"]
        sub = pd.DataFrame({"Description": rows2, "__source_row_idx": [4, 5, 6], "2025-12-31": [10.0, 10.0, 0.0]})
        types2 = {"一期": "detail", "合计": "total", "二期合计": "total"}
        sub.attrs["row_types_by_description"] = types2
        deck2 = sub.copy()
        deck2.attrs.update({"prompt_analysis_df": sub.copy(), "row_types_by_description": types2})
        self.assertEqual(list(V.build_account_display_dataframe(deck2, split_rhs=True, with_breakdown=True)["Description"]), ["一期", "合计"])

    def test_a_range_the_agent_bound_shows_its_tie_and_columns_that_share_a_name_stay_two_columns(self):
        """A review of the company's run, 2026-12-09: the facts of a bound range carry `tie` and `column_index`, not adjusted_check, so every such table
        said 'not established'; and two columns with one heading and one period overwrote each other, or made a frame that cannot be styled."""
        from types import SimpleNamespace as NS
        def fact(ref, row, col, head, value, **extra):
            return {"role": "supporting", "ref": ref, "table": "B3", "table_title": "Net value by kind", "where": "Sheet!B40:F50", "line": f"line {row}", "row": row,
                    "column_index": col, "column": head, "period": "2025-12-31", "value": value, "tie": "ties", **extra}
        facts = [fact("F1", 41, 2, "金额", 100.0), fact("F2", 41, 3, "金额", 200.0), fact("F3", 42, 2, "金额", 300.0), fact("F4", 42, 3, "金额", 400.0),
                 fact("F5", 41, 4, "", 5.0), fact("F6", 41, 5, "2025-12-31", 6.0), fact("F7", 41, 6, "Line", 7.0)]
        t = RF._support_tables(NS(source=NS(contracts={"A": NS(facts=facts)})), "A")[0]
        self.assertEqual(t["check"], "ties", "the agent's own tie is what the table says")
        self.assertEqual(len(set(t["frame"].columns)), len(t["frame"].columns), "no two columns of one name")
        self.assertEqual(list(t["frame"].iloc[0, 1:3]), [100.0, 200.0], "the two columns of the same heading are both there")
        t["frame"].style.format({c: RF._wan for c in t["money"]})            # a frame with two columns of one name raises here

    def test_the_supporting_view_draws_a_table_each_and_keeps_the_refs_one_click_away(self):

        def page(facts):
            from types import SimpleNamespace as N
            from fdd_utils.ui import review_flow as R
            work = N(source=N(contracts={"A": N(facts=facts)}))
            R._show_support_tables(R._support_tables(work, "A"), R._support_view(work, "A"), 300)
        at = AppTest.from_function(page, kwargs={"facts": self.SUPPORT}, default_timeout=60).run()
        self.assertFalse(at.exception, [e.value[:300] for e in at.exception])
        self.assertEqual(len(at.dataframe), 3, "two tables and the list of refs")
        self.assertTrue(any("Net value by kind" in str(c.value) and "B40:F50" in str(c.value) and "differs" in str(c.value) for c in at.caption))
        self.assertTrue(any("Refs of the figures" in str(e.label) for e in at.expander))


if __name__ == "__main__":
    unittest.main()
