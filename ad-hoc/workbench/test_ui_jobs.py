"""Free worker/AppTest regression. No provider calls; real workbook evidence.

    .venv/bin/python ad-hoc/workbench/test_ui_jobs.py
"""
from __future__ import annotations

import ast
import os
import sys
import threading
import time
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
WORKBOOK = Path(os.environ.get("FDD_FLOW_WORKBOOK", str(ROOT / "real-book-a.databook.xlsx")))

from fdd_utils.ui import jobs


class Workers(unittest.TestCase):
    def test_rerun_and_retry_cannot_duplicate_an_active_attempt(self):
        state, gate, calls = {}, threading.Event(), []
        def target(job):
            calls.append(1)
            job.emit({"kind": "search", "text": "Actual search started"})
            gate.wait(10)
            return {"result": "done"}
        try:
            one = jobs.start_job(state, "findings", "a", target)
            self.assertIs(one, jobs.start_job(state, "findings", "a", target))
            self.assertIs(one, jobs.start_job(state, "findings", "b", target, retry=True))
            self.assertEqual(len(calls), 1)
            with self.assertRaisesRegex(RuntimeError, "still running"):
                jobs.start_job(state, "comments", "a", target)
        finally:
            gate.set()
            one.thread.join(10)
        self.assertEqual(one.snapshot()["status"], "completed")
        self.assertIs(one, jobs.start_job(state, "findings", "a", target))
        two = jobs.start_job(state, "findings", "a", target, retry=True)
        two.thread.join(10)
        self.assertEqual(len(calls), 2)

    def test_event_log_is_bounded_and_does_not_retain_secrets(self):
        def target(job):
            for n in range(350):
                job.emit({"kind": "read", "text": "x" * 900, "api_key": "secret", "prompt": "private", "done": n})
        job = jobs.start_job({}, "f", "a", target)
        job.thread.join(10)
        snap = job.snapshot()
        self.assertEqual(len(snap["events"]), jobs.EVENT_LIMIT)
        self.assertEqual(snap["count"], 351)
        self.assertEqual(snap["events"][-1]["seq"], 351)
        self.assertLessEqual(max(len(e.get("text", "")) for e in snap["events"]), jobs.TEXT_LIMIT)
        self.assertFalse(any("api_key" in e or "prompt" in e for e in snap["events"]))

    def test_failure_is_retained_until_explicit_retry(self):
        def fail(job):
            raise ValueError("scripted refusal")
        state = {}
        job = jobs.start_job(state, "f", "a", fail)
        job.thread.join(10)
        self.assertEqual(job.snapshot()["status"], "failed")
        self.assertIn("scripted refusal", job.snapshot()["error"])
        self.assertIn("ValueError", job.snapshot()["trace"])
        self.assertIs(job, jobs.start_job(state, "f", "a", fail))

    def test_sessions_do_not_share_jobs_or_events(self):
        first, second = {}, {}
        a = jobs.start_job(first, "f", "same", lambda job: job.emit({"text": "first"}))
        b = jobs.start_job(second, "f", "same", lambda job: job.emit({"text": "second"}))
        a.thread.join(10)
        b.thread.join(10)
        self.assertIsNot(a, b)
        self.assertEqual(a.snapshot()["events"][0]["text"], "first")
        self.assertEqual(b.snapshot()["events"][0]["text"], "second")

    def test_worker_module_has_no_streamlit_import_or_calls(self):
        tree = ast.parse(Path(jobs.__file__).read_text())
        self.assertFalse(any(isinstance(n, ast.Import) and any(a.name == "streamlit" for a in n.names) for n in ast.walk(tree)))
        self.assertFalse(any(isinstance(n, ast.Attribute) and isinstance(n.value, ast.Name) and n.value.id == "st" for n in ast.walk(tree)))

    def test_comments_events_are_actual_callbacks_and_tool_path_not_invented(self):
        from fdd_utils.ui import agent_run
        events = []
        work = SimpleNamespace(entity_accounts=lambda: ["Cash"])
        result = SimpleNamespace(deck_path="", delivery={})
        def book(work, accounts, **kw):
            from fdd_utils.agent.activity import emit
            kw["on_survey"]({"kind": "search", "text": "Cash search returned H1"})
            emit("tool_start", "Cash: get_evidence", tool="get_evidence", account="Cash")
            emit("tool", "Cash: get_evidence completed", tool="get_evidence", account="Cash")
            emit("tool", "Cash: verify_claims completed", tool="verify_claims", account="Cash")
            kw["on_account"]("Cash", SimpleNamespace(ok=True, tool_path=["get_evidence", "verify_claims"]))
            return result
        with mock.patch("fdd_utils.agent.book.run_book", side_effect=book):
            returned = agent_run._run(work, None, event_callback=events.append)
        self.assertIs(returned, result)
        self.assertTrue(any(e["kind"] == "tool_start" for e in events))
        self.assertEqual([e["tool"] for e in events if e["kind"] == "tool"], ["get_evidence", "verify_claims"])
        self.assertEqual(next(e["text"] for e in events if e["kind"] == "search"), "Cash search returned H1")
        self.assertEqual(result.ui_events, events)


@unittest.skipUnless(WORKBOOK.exists(), "needs real workbook")
class ReviewApp(unittest.TestCase):
    def setUp(self):
        from fdd_utils.agent import book as B
        self.work = B.open_book(str(WORKBOOK), model=lambda *_a, **_kw: self.fail("unexpected model call"),
                                model_name="scripted-no-call", config={"agent": {"explore": False}})
        self.work.state  # deterministic initial reading
        self.gate = threading.Event()
        self.jobs = []
        self.addCleanup(self.cleanup_workers)

    def cleanup_workers(self):
        self.gate.set()
        for job in self.jobs:
            job.thread.join(20)

    def app(self):
        from streamlit.testing.v1 import AppTest
        at = AppTest.from_string("import streamlit as st\nfrom fdd_utils.ui.review_flow import render_workspace\nrender_workspace(st.session_state)\n", default_timeout=60)
        at.session_state["temp_path"] = str(WORKBOOK)
        at.session_state["agent_work"] = self.work
        at.session_state["ai_results"] = {"scripted": {}}
        at.session_state["ws_step"] = "4"
        return at

    def investigate(self, source, router, **kw):
        self.assertIsNot(source, self.work.source)
        self.assertIsNot(kw["state"], self.work.state)
        kw["on_step"]({"kind": "open", "text": "Opened actual schedule"})
        kw["progress"](1, 3)
        self.gate.wait(20)
        book = kw["state"]
        book.inquiry = {"steps": [{"kind": "open", "text": "Opened actual schedule"}], "error": ""}
        book.findings_calls = 1
        return {"findings": [], "areas": {}, "steps": book.inquiry["steps"], "panel": "", "error": "", "model_calls": 1}

    def assert_clean(self, at):
        self.assertFalse(at.exception, [e.value for e in at.exception])

    def test_nonblocking_run_navigation_evidence_and_rerun_idempotency(self):
        with mock.patch("fdd_utils.agent.findings.investigate", side_effect=self.investigate) as run:
            at = self.app()
            started = time.monotonic()
            at.run()
            self.assertLess(time.monotonic() - started, 15, "does not wait for the blocked worker")
            self.assert_clean(at)
            job = at.session_state["ws_jobs"]["findings"]
            self.jobs.append(job)
            self.assertEqual(job.snapshot()["status"], "running")
            self.assertTrue(at.button(key="ws_findings_go").disabled if any(b.key == "ws_findings_go" for b in at.button) else True)
            at.radio(key="ws_step").set_value("1").run()
            self.assert_clean(at)
            self.assertTrue(any("Authority:" in c.value for c in at.caption))
            self.assertTrue(any("Source ·" in c.value for c in at.caption))
            at.button(key="ws_financial_support").click().run()
            self.assert_clean(at)
            self.assertEqual(at.session_state["ws_step"], "2")
            self.assertTrue(at.selectbox(key="ws_bind_line").value)
            self.assertTrue(any("Located by" in c.value for c in at.caption))
            at.radio(key="ws_step").set_value("3").run()
            self.assert_clean(at)
            self.assertEqual(len(at.chat_input), 0, "no competing paid chat while investigation runs")
            self.assertEqual(run.call_count, 1)
            self.gate.set()
            job.thread.join(20)
            at.run()
            self.assert_clean(at)
            self.assertTrue(job.applied)
            self.assertEqual(self.work.state.findings_calls, 1)
            at.radio(key="ws_step").set_value("4").run()
            at.run()
            self.assert_clean(at)
            self.assertEqual(run.call_count, 1)
            self.assertTrue(any("Opened actual schedule" in t.value for t in at.text))

    def test_error_and_explicit_retry_only(self):
        def fail(source, router, **kw):
            raise ValueError("scripted provider refusal")
        with mock.patch("fdd_utils.agent.findings.investigate", side_effect=fail) as run:
            at = self.app().run()
            job = at.session_state["ws_jobs"]["findings"]
            self.jobs.append(job)
            job.thread.join(20)
            at.run()
            self.assert_clean(at)
            self.assertTrue(any("scripted provider refusal" in e.value for e in at.error))
            at.run()
            self.assertEqual(run.call_count, 1)
            self.assertEqual(at.button(key="ws_findings_go").label, "Retry investigation")
            at.button(key="ws_findings_go").click().run()
            second = at.session_state["ws_jobs"]["findings"]
            self.jobs.append(second)
            second.thread.join(20)
            self.assertEqual(run.call_count, 2)

    def test_result_not_applied_to_another_workbook_session(self):
        from fdd_utils.ui.jobs_view import collect_findings
        with mock.patch("fdd_utils.agent.findings.investigate", side_effect=self.investigate):
            state = {}
            job = jobs.start_job(state, "findings", jobs.work_identity(self.work), jobs.findings_target(self.work))
            self.jobs.append(job)
            self.gate.set()
            job.thread.join(20)
            other = SimpleNamespace(source=self.work.source)
            self.assertTrue(collect_findings(state, other, job))
            self.assertEqual(self.work.state.findings_calls, 0)
            self.assertIn("not applied", state["ws_findings_error"])

    def test_real_findings_loop_emits_actual_tools_and_adopts_accounting(self):
        import json
        from fdd_utils.agent.findings import AREAS
        from fdd_utils.ui.jobs_view import collect_findings
        calls = []
        line = next(x for x in self.work.state.lines if x.tab and x.status != "skipped")
        def model(*_args, **_kwargs):
            calls.append(1)
            if len(calls) == 1:
                actions = [{"action": "open", "account": line.name}, {"action": "ratio", "label": "scripted arithmetic", "expr": "100/10", "unit": "x"},
                           {"action": "search", "query": "scripted-no-match-92841"}]
            elif len(calls) == 2:
                actions = [{"action": "area", "area": key, "verdict": "no_data", "why": "scripted coverage test only"} for key, _ in AREAS]
            else:
                actions = [{"action": "done"}]
            return {"content": json.dumps({"actions": actions})}
        self.work.model = model
        self.work.config = {"agent": {"explore": False, "findings_steps": 4, "findings_role": "primary"}}
        state = {}
        job = jobs.start_job(state, "findings", jobs.work_identity(self.work), jobs.findings_target(self.work))
        self.jobs.append(job)
        job.thread.join(20)
        self.assertFalse(job.thread.is_alive())
        self.assertEqual(job.snapshot()["status"], "completed", job.snapshot()["error"])
        kinds = {e.get("kind") for e in job.snapshot()["events"]}
        self.assertTrue({"open", "ratio", "search"}.issubset(kinds), kinds)
        self.assertEqual(self.work.model_calls, 0, "worker accounting is isolated before commit")
        self.assertTrue(collect_findings(state, self.work, job))
        self.assertEqual(self.work.model_calls, len(calls))
        self.assertEqual(self.work.state.findings_calls, len(calls))


if __name__ == "__main__":
    unittest.main(verbosity=2)
