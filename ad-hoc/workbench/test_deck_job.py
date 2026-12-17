"""The deck made in the background by one click on Download (2026-12-17, the owner): fdd_utils/ui/deck_job.py.

    python ad-hoc/workbench/test_deck_job.py

Free, no model, no workbook. A fake session stands in for the work: what is tested is the rule of the job, not an export. The rules the owner named: a repeated click, a tab
switch or a rerun follows the job that is running and starts no second one; a deck of an older workbook or older comments is never the file that is delivered; a failed job is
made again on the next click and says why on the page; the reasons of the NAV and QoE items are looked for first, and a fault there never stops the deck.
"""
from __future__ import annotations

import os
import sys
import tempfile
import threading
import time
import types
import unittest
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

from fdd_utils.agent.session import Candidate                              # noqa: E402
from fdd_utils.ui import deck_job as DJ                                    # noqa: E402
from fdd_utils.ui.jobs import JOBS_KEY, UIJob                              # noqa: E402


class FakeWork:
    """What the job reads of a work: a source with a version and drafts, export(), and the few attributes adopt_work copies."""
    out_dir = ""
    exports = 0

    def __init__(self, version="v1", path="Sample.xlsx", gate=None, fail="", delay=0.0):
        self.source = types.SimpleNamespace(source_version=version, include_bridges=True, language="Chn", workbook_path=path, entity_name="Sample", candidates={},
                                            dismissed_issues={}, stale_reason=lambda: "", book_state=None)
        self.shared, self.events, self.deck, self.turns, self._survey, self.path = {}, [], {}, [], None, ""
        self.gate, self.fail, self.delay, self.log = gate, fail, delay, []

    def accept(self, account, text):
        self.source.candidates[account] = Candidate(account=account, claims=[{"id": account, "text": text}], outcome={}, source_version=self.source.source_version,
                                                    claims_digest=text, accepted=True)

    def export(self):
        FakeWork.exports += 1
        self.log.append("export")
        if self.gate is not None:
            self.gate.wait(10)
        time.sleep(self.delay)
        if self.fail:
            return {"ok": False, "data": {}, "error": {"message": self.fail}}
        path = Path(FakeWork.out_dir) / f"deck_{FakeWork.exports}.pptx"
        path.write_bytes(b"PK-deck-%d-%s" % (FakeWork.exports, ",".join(sorted(self.source.candidates)).encode()))
        return {"ok": True, "data": {"path": str(path), "delivery": {"status": "review_required", "findings": [{"severity": "review", "code": "X"}]}}}

    def _autosave(self):
        self.log.append("saved")


def clone_of(work):
    twin = FakeWork(work.source.source_version, work.source.workbook_path, work.gate, work.fail, work.delay)
    twin.source.candidates = dict(work.source.candidates)
    twin.log = work.log                                                   # one list: what the worker did is seen from the page's work too
    twin.deck = dict(work.deck)
    return twin


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        FakeWork.out_dir, FakeWork.exports = self.tmp.name, 0
        patcher = mock.patch.object(DJ, "clone_work", clone_of)
        patcher.start()
        self.addCleanup(patcher.stop)
        pages = mock.patch("fdd_utils.agent.nav_qoe.enabled", return_value=False)
        pages.start()
        self.addCleanup(pages.stop)
        self.state = {}
        self.holder = DJ.holder_of(self.state)
        grace = mock.patch.object(DJ, "START_GRACE_S", 0.05)             # the page's own thread is not there in these tests: the download does not wait three seconds for it
        grace.start()
        self.addCleanup(grace.stop)

    def wait(self, job, seconds=10):
        until = time.time() + seconds
        while job.snapshot()["status"] == "running" and time.time() < until:
            time.sleep(0.02)
        self.assertNotEqual(job.snapshot()["status"], "running", "the job did not end")


class TheKey(Base):
    def test_the_same_content_is_the_same_key_and_any_change_to_what_a_deck_is_made_from_is_not(self):
        work = FakeWork()
        work.accept("AR", "a")
        key = DJ.content_key(work, {})
        self.assertEqual(DJ.content_key(work, {}), key)
        work.accept("AR", "b")
        self.assertNotEqual(DJ.content_key(work, {}), key, "another sentence")
        work.accept("AR", "a")
        self.assertEqual(DJ.content_key(work, {}), key, "back to the first")
        work.source.source_version = "v2"
        self.assertNotEqual(DJ.content_key(work, {}), key, "another reading of the workbook")
        work.source.source_version = "v1"
        self.assertNotEqual(DJ.content_key(work, {"__NAV__": "tax was settled"}), key, "a remark about a page")
        work.source.include_bridges = False
        self.assertNotEqual(DJ.content_key(work, {}), key, "the pages are not in the deck")

    def test_only_a_remark_about_a_page_is_a_part_of_it(self):
        self.assertEqual(DJ.page_remarks({"AR": "x", "__NAV__": " y ", "__QoE__": "  "}), {"__NAV__": " y "})


class OneClick(Base):
    def test_a_click_makes_one_job_and_the_download_takes_its_file(self):
        work = FakeWork()
        work.accept("AR", "a")
        job, why = DJ.request(self.holder, work, {})
        self.assertEqual(why, "")
        data = DJ.deliver(self.holder, work, {})
        self.assertTrue(data.startswith(b"PK-deck-1-AR"), data)
        self.assertEqual(FakeWork.exports, 1)
        self.assertIs(self.state[JOBS_KEY][DJ.JOB], job)

    def test_the_download_alone_starts_the_job_when_the_page_did_not(self):
        work = FakeWork()
        work.accept("AR", "a")
        with mock.patch.object(DJ, "START_GRACE_S", 0.2):
            self.assertTrue(DJ.deliver(self.holder, work, {}).startswith(b"PK-deck-1"))
        self.assertEqual(FakeWork.exports, 1)

    def test_the_page_and_the_download_clicking_together_start_one_job(self):
        gate = threading.Event()
        work = FakeWork(gate=gate)
        work.accept("AR", "a")
        got = []
        threads = [threading.Thread(target=lambda: got.append(DJ.request(self.holder, work, {})[0])) for _ in range(6)]
        with mock.patch.object(DJ, "START_GRACE_S", 0.1):
            threads.append(threading.Thread(target=lambda: got.append(DJ.deliver(self.holder, work, {}))))
            for t in threads:
                t.start()
            time.sleep(0.4)
            gate.set()
            for t in threads:
                t.join(10)
        jobs = {id(j) for j in got if isinstance(j, UIJob)}
        self.assertEqual(len(jobs), 1, "six requests and a download, one job")
        self.assertEqual(FakeWork.exports, 1, "the deck was made once")
        self.assertTrue(any(isinstance(g, bytes) and g.startswith(b"PK-deck-1") for g in got))

    def test_a_repeated_click_while_it_runs_follows_the_job_and_starts_no_model_call(self):
        gate = threading.Event()
        work = FakeWork(gate=gate)
        work.accept("AR", "a")
        with mock.patch("fdd_utils.agent.nav_qoe.enabled", return_value=True), mock.patch("fdd_utils.agent.nav_qoe.write") as write:
            first, _ = DJ.request(self.holder, work, {})
            again, _ = DJ.request(self.holder, work, {})
            third, _ = DJ.request(self.holder, work, {"__NAV__": "a remark typed meanwhile"})
            self.assertIs(first, again)
            self.assertIs(first, third, "even other content follows the running job; deliver refuses it for the other content")
            gate.set()
            self.wait(first)
        self.assertEqual(write.call_count, 1, "the reasons were looked for once")
        self.assertEqual(FakeWork.exports, 1)

    def test_a_second_click_after_it_finished_gives_the_same_file_and_makes_nothing(self):
        work = FakeWork()
        work.accept("AR", "a")
        first = DJ.deliver(self.holder, work, {})
        again = DJ.deliver(self.holder, work, {})
        self.assertEqual(first, again)
        self.assertEqual(FakeWork.exports, 1)

    def test_changed_comments_make_a_new_deck_and_the_old_one_is_not_delivered(self):
        work = FakeWork()
        work.accept("AR", "a")
        first = DJ.deliver(self.holder, work, {})
        work.accept("AR", "b")
        second = DJ.deliver(self.holder, work, {})
        self.assertNotEqual(first, second)
        self.assertEqual(FakeWork.exports, 2)
        self.assertTrue(second.startswith(b"PK-deck-2"))

    def test_a_deck_started_for_older_comments_is_refused_when_the_comments_changed_while_it_ran(self):
        gate = threading.Event()
        work = FakeWork(gate=gate)
        work.accept("AR", "old")
        job, _ = DJ.request(self.holder, work, {})
        work.accept("AR", "new")                                           # a person edited while the job ran
        result = {}

        def download():
            try:
                result["data"] = DJ.deliver(self.holder, work, {})
            except RuntimeError as exc:
                result["error"] = str(exc)
        t = threading.Thread(target=download)
        t.start()
        time.sleep(0.2)
        gate.set()
        t.join(10)
        self.assertNotIn("data", result, "the old deck is not saved as the new one")
        self.assertIn("changed while the deck was being made", result["error"])
        gate.set()
        fresh = DJ.deliver(self.holder, work, {})
        self.assertTrue(fresh.startswith(b"PK-deck-2-AR"), "the next click makes the deck of what the page holds")

    def test_another_workbook_never_gets_the_file_of_this_one(self):
        work = FakeWork(path="Sample.xlsx")
        work.accept("AR", "a")
        DJ.deliver(self.holder, work, {})
        other = FakeWork(path="Other.xlsx")
        other.accept("AR", "a")
        data = DJ.deliver(self.holder, other, {})
        self.assertTrue(data.startswith(b"PK-deck-2"), "a deck is made for the other workbook, the first one's file is not reused")


class Failures(Base):
    def test_a_deck_that_could_not_be_made_raises_the_reason_and_saves_nothing(self):
        work = FakeWork(fail="no base run")
        work.accept("AR", "a")
        with self.assertRaises(RuntimeError) as why:
            DJ.deliver(self.holder, work, {})
        self.assertIn("no base run", str(why.exception))
        job = self.state[JOBS_KEY][DJ.JOB]
        kind, line = DJ.status_of(self.state, job, work)
        self.assertEqual(kind, "failed")
        self.assertIn("no base run", line, "the page says why, in the same place")

    def test_the_click_after_a_failure_is_a_new_attempt_that_can_succeed(self):
        work = FakeWork(fail="no base run")
        work.accept("AR", "a")
        with self.assertRaises(RuntimeError):
            DJ.deliver(self.holder, work, {})
        work.fail = ""
        # the worker's clone is made from the work at the click: the fault is gone there too
        again = DJ.deliver(self.holder, work, {})
        self.assertTrue(again.startswith(b"PK-deck-"), again)
        self.assertEqual(FakeWork.exports, 2, "two attempts, one each")

    def test_a_deck_whose_file_is_gone_is_made_again(self):
        work = FakeWork()
        work.accept("AR", "a")
        DJ.deliver(self.holder, work, {})
        for f in Path(self.tmp.name).glob("*.pptx"):
            f.unlink()
        self.assertTrue(DJ.deliver(self.holder, work, {}).startswith(b"PK-deck-2"))

    def test_a_run_of_the_findings_in_progress_is_said_and_no_competing_job_is_started(self):
        work = FakeWork()
        work.accept("AR", "a")
        gate = threading.Event()
        findings = UIJob(("f",), lambda job: gate.wait(10) and {})
        self.state[JOBS_KEY]["findings"] = findings
        findings.thread.start()
        try:
            job, why = DJ.request(self.holder, work, {})
            self.assertIsNone(job)
            self.assertIn("findings run is still going", why)
            with self.assertRaises(RuntimeError):
                with mock.patch.object(DJ, "START_GRACE_S", 0.05):
                    DJ.deliver(self.holder, work, {})
            self.assertEqual(FakeWork.exports, 0)
        finally:
            gate.set()


class Reasons(Base):
    def test_the_reasons_of_the_items_are_looked_for_before_the_deck_and_what_a_person_said_goes_with_them(self):
        work = FakeWork()
        work.accept("AR", "a")
        seen = []
        with mock.patch("fdd_utils.agent.nav_qoe.enabled", return_value=True), \
                mock.patch("fdd_utils.agent.nav_qoe.write", side_effect=lambda w, g=None, **kw: seen.append(("write", dict(g or {}), kw, list(w.log)))) as write:
            DJ.deliver(self.holder, work, {"__NAV__": "the tax was settled", "AR": "ignored"})
        self.assertEqual(write.call_count, 1)
        kind, remarks, kw, log_then = seen[0]
        self.assertEqual(remarks, {"__NAV__": "the tax was settled"})
        self.assertFalse(kw.get("force"), "the deck's own look reuses what was found")
        self.assertEqual(log_then, [], "before the export")
        self.assertEqual(FakeWork.exports, 1)

    def test_with_the_pages_off_nothing_is_looked_for(self):
        work = FakeWork()
        work.accept("AR", "a")
        with mock.patch("fdd_utils.agent.nav_qoe.write") as write:
            DJ.deliver(self.holder, work, {})
        write.assert_not_called()

    def test_a_fault_in_the_look_for_reasons_does_not_stop_the_deck(self):
        work = FakeWork()
        work.accept("AR", "a")
        with mock.patch("fdd_utils.agent.nav_qoe.enabled", return_value=True), mock.patch("fdd_utils.agent.nav_qoe.write", side_effect=ValueError("the gateway is down")):
            data = DJ.deliver(self.holder, work, {})
        self.assertTrue(data.startswith(b"PK-deck-1"))
        job = self.state[JOBS_KEY][DJ.JOB]
        self.assertTrue(any("not looked for" in e["text"] and "gateway is down" in e["text"] for e in job.snapshot()["events"]), "said in the job's own events")

    def test_the_pages_button_asks_again_with_force_and_makes_no_deck(self):
        work = FakeWork()
        work.accept("AR", "a")
        with mock.patch("fdd_utils.agent.nav_qoe.enabled", return_value=True), mock.patch("fdd_utils.agent.nav_qoe.write") as write:
            job, _ = DJ.request(self.holder, work, {}, DJ.PAGES)
            self.wait(job)
            again, _ = DJ.request(self.holder, work, {}, DJ.PAGES)
            self.wait(again)
        self.assertEqual([c.kwargs.get("force") for c in write.call_args_list], [True, True], "each click is a new attempt")
        self.assertEqual(FakeWork.exports, 0, "no deck")
        self.assertIsNot(job, again)


class Collecting(Base):
    def test_the_finished_copy_becomes_the_session_once_and_the_deck_is_the_page_s_newest(self):
        work = FakeWork()
        work.accept("AR", "a")
        job, _ = DJ.request(self.holder, work, {})
        self.wait(job)
        self.assertTrue(DJ.collect(self.state, work, job, {}))
        self.assertFalse(DJ.collect(self.state, work, job, {}), "once")
        self.assertTrue(os.path.exists(self.state["agent_last_export"]["data"]["path"]))
        self.assertIn("saved", work.log, "the session file is brought up to date")
        self.assertEqual(DJ.status_of(self.state, job, work)[0], "done")
        self.assertIn("delivery: review_required, 1 to look at", DJ.status_of(self.state, job, work)[1])

    def test_the_pages_a_job_wrote_are_a_part_of_what_its_deck_was_made_from_and_a_second_click_asks_for_no_new_one(self):
        work = FakeWork()
        work.accept("AR", "a")

        def writes_a_page(w, guidance=None, **kw):
            w.accept("__NAV__", "a page the job wrote")                      # the copy gets a draft for the page, as nav_qoe.write does
        with mock.patch("fdd_utils.agent.nav_qoe.enabled", return_value=True), mock.patch("fdd_utils.agent.nav_qoe.write", side_effect=writes_a_page):
            first = DJ.deliver(self.holder, work, {})
            job = self.state[JOBS_KEY][DJ.JOB]
            self.assertNotIn("__NAV__", work.source.candidates)
            DJ.collect(self.state, work, job, {})                            # the page adopts the copy: the draft of the page is in the session now
            self.assertIn("__NAV__", work.source.candidates)
            self.assertEqual(DJ.deliver(self.holder, work, {}), first, "settled: the pages the job wrote are a part of what that deck was made from")
        self.assertEqual(FakeWork.exports, 1)

    def test_a_job_of_another_reading_is_not_adopted_and_the_page_says_so(self):
        work = FakeWork()
        work.accept("AR", "a")
        job, _ = DJ.request(self.holder, work, {})
        self.wait(job)
        work.source.source_version = "v2"
        self.assertTrue(DJ.collect(self.state, work, job, {}))
        self.assertNotIn("agent_last_export", self.state)
        self.assertIn("changed", self.state[DJ.ERROR])
        self.assertEqual(DJ.status_of(self.state, job, work)[0], "failed")

    def test_the_status_runs_then_says_done_and_a_job_of_another_workbook_says_nothing(self):
        gate = threading.Event()
        work = FakeWork(gate=gate)
        work.accept("AR", "a")
        job, _ = DJ.request(self.holder, work, {})
        kind, line = DJ.status_of(self.state, job, work)
        self.assertEqual(kind, "running")
        self.assertIn("Making the deck", line)
        gate.set()
        self.wait(job)
        other = FakeWork(path="Other.xlsx")
        self.assertEqual(DJ.status_of(self.state, job, other), ("", ""))

    def test_the_file_is_named_for_the_entity_without_the_delivery_label(self):
        work = FakeWork()
        self.assertEqual(DJ.file_name_for(work), "Sample_deck.pptx")


if __name__ == "__main__":
    unittest.main(verbosity=2)
