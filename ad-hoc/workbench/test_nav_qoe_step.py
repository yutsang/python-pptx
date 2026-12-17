"""The "NAV & QoE" step of the review (2026-12-16, the owner: "merge NAV and QoE so the UI runs them all, and the steps get one more").

    python ad-hoc/workbench/test_nav_qoe_step.py

Free, no model call that is not the test's own script, no template: the step shows the tables found, the three sentences under each title (written from the table, so no model),
the items listed beside the table and a box for a remark; the box at the top is whether the deck carries the pages. A remark and the button ask the agent about that page only.
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

try:
    from streamlit.testing.v1 import AppTest
except Exception:                                                       # noqa: BLE001 -- no streamlit testing in this environment
    AppTest = None

from fdd_utils.agent import nav_qoe as NQ  # noqa: E402
from fdd_utils.workbook import bridges as B  # noqa: E402
from test_book import PLAIN_AGENT, two_account_work  # noqa: E402
from test_bridge_contract import bridge  # noqa: E402
from test_nav_qoe_write import REMARK, Script, nav_bridge, nav_claims, qoe_claims  # noqa: E402


def step(work, remarks=None):
    import streamlit as st
    from fdd_utils.ui.bridge_view import render
    from fdd_utils.ui import deck_job as DJ
    from fdd_utils.ui.jobs import current_job
    if remarks:
        st.session_state.setdefault("account_comments", dict(remarks))
    for name in (DJ.JOB, DJ.PAGES):                                      # what render_workspace does at the top of a run: a finished job's copy becomes the session
        job = current_job(st.session_state, name)
        if job is not None:
            DJ.collect(st.session_state, work, job, DJ.page_remarks(st.session_state.get("account_comments")))
    render(work, st.session_state)


def made_work(script=None, *, flag=True, bridges=True):
    script = script or Script(lambda c: qoe_claims(c), nav_claims)
    work = two_account_work(script, config={"agent": dict(PLAIN_AGENT, nav_qoe=flag)})
    script.work = work
    work.source.bridge_located = B.Located(bridges={"QoE": bridge(), "NAV": nav_bridge()} if bridges else {})
    return work, script


def run(work, **state):
    at = AppTest.from_function(step, kwargs={"work": work}, default_timeout=60)
    for key, value in state.items():
        at.session_state[key] = value
    return at.run()


def shown(at):
    return "\n".join([m.value for m in at.markdown] + [c.value for c in at.caption] + [w.value for w in at.warning] + [i.value for i in at.info])


@unittest.skipIf(AppTest is None, "streamlit testing is not available")
class TheStep(unittest.TestCase):
    def test_the_review_has_one_more_step_for_the_pages_and_it_is_the_last(self):
        from fdd_utils.ui import review_flow as RF
        self.assertEqual(list(RF.STEPS.values()), ["Financials", "Supporting", "Comments", "Key findings", "NAV & QoE"])
        self.assertEqual(RF.STEPS["5"], "NAV & QoE")

    def test_not_ticked_it_shows_the_tables_and_what_is_listed_and_writes_nothing(self):
        work, script = made_work()
        at = run(work)
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(at.dataframe), 2, "one table a page, the databook's own")
        text = shown(at)
        self.assertIn("Tick \"Add these pages to the deck\"", text)
        self.assertNotIn("Under the title", text, "the sentences are written once the pages are asked for")
        self.assertFalse(work.source.include_bridges)
        self.assertEqual(script.asked, [], "looking costs no model call")

    def test_ticking_it_writes_the_three_sentences_from_the_table_without_a_model_and_makes_the_deck_stale(self):
        work, script = made_work()
        at = run(work, pptx_ready=True)
        at.checkbox(key="ws_nav_qoe_include").check().run()
        self.assertFalse(at.exception, at.exception)
        self.assertTrue(work.source.include_bridges)
        self.assertFalse(at.session_state["pptx_ready"], "a deck made before the choice does not match it")
        text = shown(at)
        self.assertIn("Under the title", text)
        self.assertIn("下表列示了目标公司经", text, "the band is the table's own")
        self.assertIn("BRIDGE_BAND_PYTHON", text)
        self.assertEqual(script.asked, [], "no model was asked")

    def test_a_remark_and_the_button_ask_the_agent_about_that_page_only(self):
        def plan(contract):
            note = next((n for n in contract.notes if n["kind"] == "person_remark"), None)
            return qoe_claims(contract, with_cause=True, remark_ref=note["ref"] if note else "")
        work, script = made_work(Script(plan, nav_claims))
        at = run(work)
        at.checkbox(key="ws_nav_qoe_include").check().run()
        at.text_area(key="ws_nav_qoe_remark_QoE").set_value(REMARK).run()
        at.button(key="ws_nav_qoe_write").click().run()
        self.assertFalse(at.exception, at.exception)
        from fdd_utils.ui import deck_job as DJ
        job = at.session_state["ws_jobs"][DJ.PAGES]                    # the button starts the agent in the background (2026-12-17): the page does not wait for it
        job.thread.join(60)
        self.assertEqual(job.snapshot()["status"], "completed", job.snapshot()["error"])
        at.run()                                                         # the next run adopts the finished copy
        self.assertFalse(at.exception, at.exception)
        self.assertIn("__QoE__", script.asked)
        self.assertNotIn("__NAV__", script.asked)
        self.assertEqual(at.session_state["account_comments"]["__QoE__"], REMARK, "kept for the next whole-book run")
        self.assertIn("无法收回", shown(at), "the reason that rests on the person's remark is on the page")

    def test_a_button_is_not_offered_until_the_pages_are_asked_for(self):
        work, _ = made_work()
        at = run(work)
        self.assertEqual([b.key for b in at.button], [])

    def test_switched_off_in_the_config_it_says_so_and_searches_nothing(self):
        work, _ = made_work(flag=False)
        work.source.bridge_located = None
        at = run(work)
        self.assertFalse(at.exception, at.exception)
        self.assertIn("agent.nav_qoe: false", shown(at))
        self.assertIsNone(work.source.bridge_located, "the workbook was not searched")

    def test_a_workbook_with_neither_table_says_so(self):
        work, _ = made_work(bridges=False)
        at = run(work)
        self.assertFalse(at.exception, at.exception)
        self.assertIn("BRIDGE_NOT_FOUND", shown(at))
        self.assertEqual(len(at.dataframe), 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
