"""The QoE and NAV pages look for the reasons by themselves (2026-12-17, agent.nav_qoe_research, agent.nav_qoe_band python): a scripted writer, the real lookups, the real verifier, the real exporter.

    python ad-hoc/workbench/test_nav_qoe_auto.py

The owner's check of 671dddc, with the same fixture: the reason of an item was in AR!A9, a tab of the book, and the default mode made 0 lookups and the deck said "待补充",
because the pages were asked about only with a remark or with agent.nav_qoe_band model. What this holds, with no remark, no guidance and the default band:
  * a page with an item that has no reason beside it is asked, for the reasons alone, and the writer's lookups are really run against the workbook (search_notes files the cell it finds as
    a note); the reason it writes, a note of AR!A9 cited, goes under its item in the deck, and the delivery says which cell it rests on. The FIRST sentence of the writer is that reason
    (place_causes used to skip the first three as the page's own band, which are Python's now);
  * an item the databook has nothing for is marked "待补充" and the delivery says why, in one of four ways: not searched, searched and no hit, evidence not enough, stopped by the budget;
  * with agent.nav_qoe_research false nothing is asked and nothing is looked up; the page is what it was;
  * a page that was asked about is not asked again at the same reading of the workbook (a second export, a click again), unless the person asks again (force); an attempt that ended on a
    model fault is made again.

What it cannot show: what a model asks for or writes against a real databook, or how the pages look in real PowerPoint.
"""
from __future__ import annotations

import os
import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from fdd_utils.agent import nav_qoe as NQ  # noqa: E402
from test_bridge_contract import bridge, qoe_rows  # noqa: E402
from test_nav_qoe_pages import texts_of  # noqa: E402
from test_nav_qoe_write import P24, Run, Script, nav_claims  # noqa: E402

TEMPLATE = ROOT / "fdd_utils" / "template.pptx"
PYTHON = {"nav_qoe_band": "python"}
LOOK = {"look": [{"tool": "search_notes", "args": {"query": "免租期"}}]}                         # the word that is in AR!A9
LOOK_NOTHING = {"look": [{"tool": "search_notes", "args": {"query": "不存在的词语"}}]}
FOUND = "应收甲公司的租金因装修免租期延迟收取"
PENDING = "（待补充：调整原因、处理方式及影响）"


def reason_only(text, cites_note=True):
    """The writer of a page asked for reasons alone: ONE sentence, no band sentence before it. The first of its sentences has to reach the page."""
    def plan(contract):
        claim = {"kind": "cause", "periods": [P24], "cites": [contract_ref(contract)], "text": text}
        if cites_note:
            claim["cause_cites"] = [next(n for n in contract.notes if n["kind"] == "searched_remark")["ref"]]
        return [claim]
    return plan


def contract_ref(contract):
    from test_bridge_contract import ref_of
    return ref_of(contract, P24, "Impairment of receivables")


@unittest.skipUnless(TEMPLATE.exists(), "the real template is not in the repo; the deck is exported with it")
class AutoCauses(Run):
    def line_of(self, result, name="Impairment of receivables"):
        return next((l for l in self.qoe_text(self.pages(result)).splitlines() if l.startswith("1. " + name)), "")

    def finding(self, result, code, kind="QoE"):
        return next((f for f in result.delivery["findings"] if f["code"] == code and kind in f["message"]), None)

    def test_with_no_remark_the_agent_looks_in_the_workbook_and_the_reason_goes_into_the_deck(self):
        script = Script(reason_only(f"Impairment of receivables：{FOUND}"), nav_claims, look=LOOK)
        result, work = self.run_book(script, agent=PYTHON)
        self.assertIn("__QoE__", script.asked)
        self.assertGreaterEqual(len(script.users["__QoE__"]), 2, "a request for a lookup, then the draft")
        self.assertIn(FOUND, script.users["__QoE__"][1], "the lookup was run against the workbook: its cell is in the next prompt")
        looked = self.finding(result, "BRIDGE_LOOKUPS")
        self.assertIn("search_notes(", looked["message"])
        self.assertRegex(looked["message"], r"[1-9]\d* hit\(s\)")
        line = self.line_of(result)
        self.assertIn(FOUND, line, "the first sentence the writer gave is the item's reason, and it is in the deck")
        self.assertNotIn("待补充", line)
        self.assertIn("Impairment of receivables (AR!A9)", self.finding(result, "BRIDGE_CAUSES_FOUND")["message"], "and the delivery says which cell it rests on")
        self.assertNotIn("Impairment of receivables", (self.finding(result, "BRIDGE_CAUSES_NOT_FOUND") or {"message": ""})["message"])
        self.assertIn("下表列示了目标公司经", self.qoe_all(self.pages(result)), "the band is still the table's, written by Python")

    def test_the_first_reason_is_not_skipped_as_if_it_were_a_band_sentence_unless_the_writer_wrote_the_band(self):
        """place_causes skipped the first BAND_SENTENCES sentences: right when the writer wrote the page's three sentences (agent.nav_qoe_band model), wrong when it was asked for reasons alone."""
        script = Script(reason_only(f"Impairment of receivables：{FOUND}"), nav_claims, look=LOOK)
        result, work = self.run_book(script, agent=PYTHON)
        contract = work.source.contracts["__QoE__"]
        cause = {"kind": "cause", "text": f"Impairment of receivables：{FOUND}"}
        note = next(n for n in contract.notes if n["kind"] == "searched_remark")
        refs = {cause["text"]: [note["ref"]]}
        kept, _k, placed, sources = NQ.place_causes(work.source, "QoE", [cause["text"]], ["cause"], refs, contract, skip=0)
        self.assertEqual((kept, list(placed), sources), ([], ["Impairment of receivables"], {"Impairment of receivables": "AR!A9"}))
        kept, _k, placed, _s = NQ.place_causes(work.source, "QoE", [cause["text"]], ["cause"], refs, contract)
        self.assertEqual((kept, placed), ([cause["text"]], {}), "the writer of the band's own first three sentences are the band, as before")

    def test_a_search_that_finds_nothing_leaves_the_item_marked_and_says_no_hit(self):
        script = Script(lambda c: [], nav_claims, look=LOOK_NOTHING)
        result, work = self.run_book(script, agent=PYTHON)
        line = self.line_of(result)
        self.assertTrue(line.endswith(PENDING), line)
        said = self.finding(result, "BRIDGE_CAUSES_NOT_FOUND")["message"]
        self.assertIn("searched, no hit: Impairment of receivables", said)
        self.assertEqual(work.source.bridge_status["QoE"]["Impairment of receivables"], NQ.STATUS_NO_HIT)
        self.assertIn("0 hit(s)", self.finding(result, "BRIDGE_LOOKUPS")["message"])

    def test_a_reason_the_verifier_cannot_pass_is_evidence_not_enough(self):
        script = Script(reason_only("Impairment of receivables：客户已破产清算", cites_note=False), nav_claims, look=LOOK)
        result, work = self.run_book(script, agent=PYTHON)
        self.assertNotIn("破产", self.qoe_text(self.pages(result)))
        self.assertIn("evidence not enough: Impairment of receivables", self.finding(result, "BRIDGE_CAUSES_NOT_FOUND")["message"])
        self.assertEqual(work.source.bridge_status["QoE"]["Impairment of receivables"], NQ.STATUS_INSUFFICIENT)

    def test_a_writer_that_looked_up_nothing_is_made_to_look_and_the_item_is_not_marked_not_searched(self):
        """2026-12-17, the company's run of 84fad9d: a draft with no lookup behind it ended the investigation and every item said "not searched". The writer is sent back and then Python searches
        itself (test_nav_qoe_research holds the details); an item the databook has nothing for says so, and "not searched" is only what is shown while no search has run."""
        script = Script(lambda c: [], nav_claims)
        result, work = self.run_book(script, agent=PYTHON)
        self.assertEqual(work.source.bridge_status["QoE"]["Impairment of receivables"], NQ.STATUS_NO_HIT)
        self.assertIn("searched, no hit: Impairment of receivables", self.finding(result, "BRIDGE_CAUSES_NOT_FOUND")["message"])
        self.assertNotIn("not searched", self.finding(result, "BRIDGE_CAUSES_NOT_FOUND")["message"])
        self.assertTrue(self.line_of(result).endswith(PENDING), self.line_of(result))

    def test_an_item_nobody_searched_for_says_so_in_the_marker(self):
        """The marker for an attempt that ended before any search ran (the controller's push-back switched off, the code of 84fad9d): not searched, and the page is asked again."""
        from unittest import mock
        from fdd_utils.agent import controller as CT
        script = Script(lambda c: [], nav_claims)
        with mock.patch.object(CT.AgentController, "_demand_a_look", lambda self, *a, **k: None):
            result, work = self.run_book(script, agent=PYTHON)
        self.assertEqual(work.source.bridge_status["QoE"]["Impairment of receivables"], NQ.STATUS_NOT_SEARCHED)
        self.assertIn("not searched: Impairment of receivables", self.finding(result, "BRIDGE_CAUSES_NOT_FOUND")["message"])
        self.assertTrue(self.line_of(result).endswith("（待补充：调整原因、处理方式及影响；尚未在databook中查找）"), self.line_of(result))

    def test_a_search_cut_short_by_the_budget_is_said_to_be_stopped_by_it(self):
        script = Script(lambda c: [], nav_claims, look=LOOK, looks=99)
        result, work = self.run_book(script, agent=PYTHON)
        # the writer asked for lookups in every reply: it used every lookup a page may (controller.PAGE_LOOKUPS) and still wrote nothing
        self.assertEqual(work.source.bridge_status["QoE"]["Impairment of receivables"], NQ.STATUS_BUDGET)
        self.assertIn("stopped by the budget: Impairment of receivables", self.finding(result, "BRIDGE_CAUSES_NOT_FOUND")["message"])
        self.assertTrue(self.line_of(result).endswith("（待补充：调整原因、处理方式及影响；查找次数已用完）"), self.line_of(result))

    def test_with_the_research_switch_off_nothing_is_asked_or_looked_up(self):
        script = Script(reason_only(f"Impairment of receivables：{FOUND}"), nav_claims, look=LOOK)
        result, work = self.run_book(script, agent=dict(PYTHON, nav_qoe_research=False))
        self.assertNotIn("__QoE__", script.asked)
        self.assertNotIn("BRIDGE_LOOKUPS", self.codes(result))
        self.assertNotIn(FOUND, self.qoe_text(self.pages(result)))
        self.assertTrue(self.line_of(result).endswith(PENDING), "the page is what it was: the item is marked to be added")

    def test_a_page_asked_about_is_not_asked_again_at_the_same_reading_unless_the_person_asks(self):
        script = Script(reason_only(f"Impairment of receivables：{FOUND}"), nav_claims, look=LOOK)
        result, work = self.run_book(script, agent=PYTHON)
        before = list(script.asked)
        self.assertEqual(NQ.write(work), {"accounts": [], "rows": [], "ok": [], "not_finished": []}, "a second write at the same reading asks nobody")
        self.assertEqual(script.asked, before)
        self.assertEqual(self.line_of(result).count(FOUND), 1)
        NQ.write(work, force=True)
        self.assertGreater(len(script.asked), len(before), "the person asking again is asked again")

    def test_one_click_on_download_looks_in_the_workbook_by_itself_and_the_file_it_hands_over_holds_the_reason(self):
        """The whole road of the page: a book written WITHOUT the pages, the box ticked afterwards, no remark, and one click on Download. The deck job (a copy of the session) calls the
        lookups against the workbook, verifies the reason against the cell it cites (AR!A9), and the bytes handed to the browser are the deck with that reason on the QoE page."""
        from unittest import mock
        from pptx import Presentation
        from fdd_utils.ui import deck_job as DJ
        script = Script(reason_only(f"Impairment of receivables：{FOUND}"), nav_claims, look=LOOK)
        _result, work = self.run_book(script, tick=False, agent=PYTHON)
        self.assertNotIn("__QoE__", script.asked, "the book was written without the pages")
        work.source.include_bridges = True                          # the box was ticked after the run
        holder = DJ.holder_of({})
        real_clone = DJ.clone_work

        def clone_the_script_follows(w):                            # the test's model reads the contract of the session that asks it: here the job's copy, which is the one that has the pages
            twin = real_clone(w)
            script.work = twin
            return twin
        with mock.patch.object(DJ, "START_GRACE_S", 0.05), mock.patch.object(DJ, "clone_work", clone_the_script_follows):
            data = DJ.deliver(holder, work, {})
        self.assertIn("__QoE__", script.asked, "no remark, and the agent was asked by the click")
        self.assertGreaterEqual(len(script.users["__QoE__"]), 2, "a request for a lookup, then the draft")
        self.assertIn(FOUND, script.users["__QoE__"][1], "the lookup ran against the workbook: its cell is in the next prompt")
        out = os.path.join(self.dir, "downloaded.pptx")
        with open(out, "wb") as fh:
            fh.write(data)
        slides = [texts_of(sl) for sl in Presentation(out).slides]
        line = next((l for l in self.qoe_text(slides).splitlines() if l.startswith("1. Impairment of receivables")), "")
        self.assertIn(FOUND, line, "the reason is on the page of the file the browser got")
        self.assertNotIn("待补充", line)
        job = holder["ws_jobs"][DJ.JOB]
        self.assertEqual(job.snapshot()["status"], "completed")
        asked = len(script.asked)
        with mock.patch.object(DJ, "START_GRACE_S", 0.05):
            self.assertEqual(DJ.deliver(holder, work, {}), data, "a second click is the same file")
        self.assertEqual(len(script.asked), asked, "and asks nobody")

    def test_a_page_asked_with_a_remark_is_asked_again_only_for_another_remark_or_when_the_person_asks(self):
        """The deck made again (Download after a Download) writes the pages once more with the same remark: a model call for nothing. Another remark is another question."""
        script = Script(reason_only(f"Impairment of receivables：{FOUND}"), nav_claims, look=LOOK)
        _result, work = self.run_book(script, agent=PYTHON, guidance={"__QoE__": "The impairment was a one-off"})
        before = list(script.asked)
        self.assertEqual(NQ.write(work, {"__QoE__": "The impairment was a one-off"})["accounts"], [], "the same remark at the same reading asks nobody")
        self.assertEqual(script.asked, before)
        NQ.write(work, {"__QoE__": "The impairment was a one-off, agreed with the auditor"})
        self.assertGreater(len(script.asked), len(before), "another remark is asked")
        again = len(script.asked)
        NQ.write(work, {"__QoE__": "The impairment was a one-off, agreed with the auditor"}, force=True)
        self.assertGreater(len(script.asked), again, "the person asking again is asked again")

    def test_a_new_reading_of_the_workbook_forgets_what_was_found_and_asks_again(self):
        script = Script(reason_only(f"Impairment of receivables：{FOUND}"), nav_claims, look=LOOK)
        _result, work = self.run_book(script, agent=PYTHON)
        before = len(script.asked)
        from unittest import mock
        script.users.clear()
        with mock.patch.object(type(work.source), "source_version", new_callable=mock.PropertyMock, return_value="another-reading"):
            NQ.write(work)
        self.assertGreater(len(script.asked), before)

    def test_an_attempt_that_ended_on_a_model_fault_is_made_again(self):
        from test_agent_workflow import writer_view
        good = Script(reason_only(f"Impairment of receivables：{FOUND}"), nav_claims, look=LOOK)
        state = {"fail": True}

        def flaky(system, user, n):
            if state["fail"] and writer_view(user)["account"] == "__QoE__":
                raise RuntimeError("the gateway timed out")
            return good(system, user, n)
        result, work = self.run_book(_Wrapped(good, flaky), agent=PYTHON)
        self.assertFalse(work.source.bridge_asked["__QoE__"]["ok"], "the first attempt failed")
        self.assertNotIn(FOUND, self.qoe_text(self.pages(result)))
        state["fail"] = False
        NQ.write(work)                                                    # no force: a failed attempt is not a result to reuse
        self.assertTrue(work.source.bridge_asked["__QoE__"]["ok"])
        self.assertIn(FOUND, "\n".join(NQ.commentary_with_schedule(work.source).get("QoE", [])))


class _Wrapped:
    """A Script whose first call to the QoE page's writer raises, and which then behaves as `inner`."""

    def __init__(self, inner, fn):
        self.inner, self.fn = inner, fn
        self.asked, self.users, self.views = inner.asked, inner.users, inner.views

    @property
    def work(self):
        return self.inner.work

    @work.setter
    def work(self, value):
        self.inner.work = value

    def __call__(self, system, user, n):
        return self.fn(system, user, n)


class TheBrief(unittest.TestCase):
    def test_the_gaps_say_where_an_items_figures_come_from(self):
        rows = qoe_rows()
        next(r for r in rows if r.label == "Impairment of receivables").refs = ["AR", "Other receivables"]

        class Session:
            language, include_bridges = "Eng", True
            workspace = None

        session = Session()
        session.bridge_located = type("L", (), {"bridges": {"QoE": bridge(rows=rows)}, "candidates": [], "ambiguous": {}})()
        session.workbook_path = ""
        gaps = {g["need"]: g for g in NQ.page_gaps(session, "__QoE__")}
        label = gaps["__QoE__:Impairment of receivables"]["label"]
        self.assertIn("its figures are taken from the tab(s) AR, Other receivables", label)
        self.assertNotIn("taken from", gaps["__QoE__:Cut-off accruals"]["label"], "an item whose cells refer to no other tab says nothing of one")

    def test_the_causes_brief_asks_for_reasons_only_in_both_languages_and_names_the_search(self):
        zh = NQ.request_for("QoE", "Chi", 0, True, causes_only=True)
        en = NQ.request_for("NAV", "Eng", 0, True, causes_only=True)
        self.assertIn("一句摘要也不要写", zh)
        self.assertIn("换一个线索再查", zh)
        self.assertIn("cause_cites", zh)
        self.assertIn("write no summary sentence", en)
        self.assertIn("change the clue", en)
        self.assertNotIn("第一句写最后的合计", zh)
        self.assertNotIn("the first gives the last total", en)


if __name__ == "__main__":
    unittest.main(verbosity=2)
