"""The NAV and QoE pages' search for reasons holds up (2026-12-17, the owner's check of 84fad9d on the company machine): a scripted writer, the real lookups, verifier and exporter.

    python ad-hoc/workbench/test_nav_qoe_research.py

The three things the company's run showed, each with the fixture that reproduces it:
  * a writer that answered with ONE valid amount claim and made ZERO lookups ended the investigation: `row.ok` marked the page handled, the next Download skipped it and every QoE 1-6 and
    NAV 1-5 item said "not searched". A draft that looked nowhere, while an item had no reason, is sent back once and then answered by Python, which searches for each item itself; and an
    attempt without a lookup behind it is not a result (it is asked again at the next write);
  * the first export had the reason from AR!A9, and a second `NQ.write()` built the page's contract again: the notes its search filed were gone (1 to 0), the reason fell off the page and
    the program did not look again because the page had been "asked". The contract is built again with those notes put back and the draft bound to them, in the same session and in one
    opened from its file;
  * the right column of the NAV page took whatever the writer wrote that no item took (here, the four tax amounts the left table already has). It holds a reason that hangs on an item with a
    cell of the databook to rest on, and nothing else;
and the sidecar: `.delivery.json` carries, for each page, how the attempt ended, every lookup, and each item's state, so the person who has the summary only can read why an item has no reason.

What it cannot show: what a model asks for or writes against a real databook, or how the pages look in real PowerPoint.
"""
from __future__ import annotations

import json
import os
import sys
import unittest
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from pptx import Presentation  # noqa: E402

from fdd_utils import delivery as D  # noqa: E402
from fdd_utils.agent import controller as CT  # noqa: E402
from fdd_utils.agent import nav_qoe as NQ  # noqa: E402
from fdd_utils.agent import workspace as W  # noqa: E402
from fdd_utils.agent.session import SourceSession  # noqa: E402
from fdd_utils.workbook import bridges as B  # noqa: E402
from test_bridge_contract import bridge, ref_of, row  # noqa: E402
from test_nav_qoe_auto import FOUND, LOOK, LOOK_NOTHING, PYTHON, TEMPLATE, reason_only  # noqa: E402
from test_nav_qoe_pages import texts_of  # noqa: E402
from test_nav_qoe_write import P24, P25, Run, Script, nav_claims, nav_bridge, qoe_claims  # noqa: E402

REASON = f"Impairment of receivables：{FOUND}"


def one_amount(contract):
    """What the company's writer answered with: ONE valid amount claim and no lookup."""
    return qoe_claims(contract)[:1]


def sidecar_of(path):
    return json.load(open(D.sidecar_path(path), encoding="utf-8"))


@unittest.skipUnless(TEMPLATE.exists(), "the real template is not in the repo; the deck is exported with it")
class ADraftThatLookedNowhere(Run):
    def gap_items(self, work):
        return [g["need"].split(":", 1)[1] for g in NQ.page_gaps(work.source, "__QoE__")]

    def test_it_is_sent_back_and_then_python_searches_for_each_item_itself(self):
        script = Script(one_amount, nav_claims)
        result, work = self.run_book(script, agent=PYTHON)
        prompts = script.users["__QoE__"]
        self.assertGreaterEqual(len(prompts), 3, "the draft, sent back, the draft again, searched for it, the draft")
        self.assertIn("answered before looking in the databook", prompts[1], "the first reply is sent back with the items named")
        for item in self.gap_items(work):
            self.assertIn(item, prompts[1])
        looked = work.source.bridge_lookups["__QoE__"]
        self.assertEqual(sorted(x["item"] for x in looked if x.get("seeded")), sorted(self.gap_items(work)), "one search for each item that had no reason, tagged with it")
        self.assertTrue(all(x["tool"] == "search_notes" and x["ok"] for x in looked))
        mark = work.source.bridge_asked["__QoE__"]
        self.assertEqual((mark["result"], mark["ok"], mark["lookups"]), (NQ.RESULT_SEARCHED, True, len(looked)))

    def test_with_no_lookup_behind_it_the_attempt_is_no_result_and_the_next_write_asks_again(self):
        """The completion rule alone, with the controller's push-back switched off (the code of 84fad9d): a draft with zero lookups, while an item has no reason, does not settle the page."""
        script = Script(one_amount, nav_claims)
        with mock.patch.object(CT.AgentController, "_demand_a_look", lambda self, *a, **k: None):
            result, work = self.run_book(script, agent=PYTHON)
            mark = work.source.bridge_asked["__QoE__"]
            self.assertEqual((mark["result"], mark["ok"], mark["lookups"]), (NQ.RESULT_NO_LOOKUP, False, 0))
            self.assertEqual(work.source.bridge_status["QoE"]["Impairment of receivables"], NQ.STATUS_NOT_SEARCHED)
            before = list(script.asked)
            NQ.write(work)
            self.assertGreater(len(script.asked), len(before), "the page is asked again: a draft nobody searched for is not an answer")
        NQ.write(work)                                                         # the controller is itself again: it makes the writer look
        self.assertEqual(work.source.bridge_asked["__QoE__"]["result"], NQ.RESULT_SEARCHED)
        settled = list(script.asked)
        NQ.write(work)
        self.assertEqual(script.asked, settled, "with the lookups behind it the page is settled")

    def test_a_writer_that_looks_by_itself_is_not_sent_back(self):
        script = Script(reason_only(REASON), nav_claims, look=LOOK)
        result, work = self.run_book(script, agent=PYTHON)
        self.assertFalse(any("answered before looking" in u for u in script.users["__QoE__"]))
        self.assertFalse(any(x.get("seeded") for x in work.source.bridge_lookups["__QoE__"]))
        self.assertIn(FOUND, self.qoe_text(self.pages(result)))

    def test_a_search_that_comes_back_empty_is_no_hit_and_not_not_searched(self):
        script = Script(one_amount, nav_claims)
        result, work = self.run_book(script, agent=PYTHON)
        self.assertEqual(set(work.source.bridge_status["QoE"].values()), {NQ.STATUS_NO_HIT}, "Python looked for every item and the databook has nothing for them")
        line = next(l for l in self.qoe_text(self.pages(result)).splitlines() if l.startswith("1. Impairment of receivables"))
        self.assertTrue(line.endswith("（待补充：调整原因、处理方式及影响）"), line)

    def test_a_model_fault_is_its_own_state_and_is_asked_again(self):
        from test_agent_workflow import writer_view
        good = Script(reason_only(REASON), nav_claims, look=LOOK)
        state = {"fail": True}

        def flaky(system, user, n):
            if state["fail"] and writer_view(user)["account"] == "__QoE__":
                raise RuntimeError("the gateway timed out")
            return good(system, user, n)
        from test_nav_qoe_auto import _Wrapped
        result, work = self.run_book(_Wrapped(good, flaky), agent=PYTHON)
        mark = work.source.bridge_asked["__QoE__"]
        self.assertEqual((mark["result"], mark["ok"]), (NQ.RESULT_MODEL_ERROR, False))
        self.assertEqual(set(work.source.bridge_status["QoE"].values()), {NQ.STATUS_MODEL_ERROR})
        line = next(l for l in self.qoe_text(self.pages(result)).splitlines() if l.startswith("1. Impairment of receivables"))
        self.assertIn("模型出错", line)
        state["fail"] = False
        NQ.write(work)
        self.assertEqual(work.source.bridge_asked["__QoE__"]["result"], NQ.RESULT_SEARCHED)

    def test_the_lookups_that_were_about_an_item_are_told_from_the_page_s(self):
        looked = [{"tool": "search_notes", "ok": True, "hits": 0, "args": "query=Impairment", "item": "Impairment of receivables", "seeded": True},
                  {"tool": "search_notes", "ok": True, "hits": 2, "args": "query=receivables"}, {"tool": "search_notes", "ok": True, "hits": 1, "args": "query=免租期"}]
        own = NQ.lookups_of_item(looked, "Impairment of receivables")
        self.assertEqual([x["args"] for x in own], ["query=Impairment", "query=receivables"], "by the tag Python gave it, and by a word of the item's name in the writer's own")


@unittest.skipUnless(TEMPLATE.exists(), "the real template is not in the repo; the deck is exported with it")
class EvidenceKept(Run):
    def reason_line(self, path):
        slides = [texts_of(s) for s in Presentation(path).slides]
        return next((l for l in self.qoe_text(slides).splitlines() if l.startswith("1. Impairment of receivables")), "")

    def first_export(self):
        script = Script(reason_only(REASON), nav_claims, look=LOOK)
        result, work = self.run_book(script, agent=PYTHON)
        self.assertIn(FOUND, self.reason_line(result.deck_path), "the first export has the reason from AR!A9")
        return script, result, work

    def test_a_second_write_and_export_in_the_same_session_keep_the_reason_and_ask_nobody(self):
        script, first, work = self.first_export()
        before = list(script.asked)
        contract_before = work.source.contracts["__QoE__"]
        searched = [n["text"] for n in contract_before.notes if n.get("origin") == "search"]
        self.assertTrue(searched)
        NQ.write(work)                                                        # the second write builds the page's contract again
        self.assertEqual(script.asked, before, "and asks nobody: zero extra model calls")
        self.assertIsNot(work.source.contracts["__QoE__"], contract_before, "the contract was built again")
        self.assertEqual([n["text"] for n in work.source.contracts["__QoE__"].notes if n.get("origin") == "search"], searched, "the notes its search filed are on it again")
        second = work.export(out_path=os.path.join(self.dir, "again.pptx"), first_generation=True)["data"]
        self.assertEqual(self.reason_line(second["path"]), self.reason_line(first.deck_path), "the page says the same")
        self.assertIn("Impairment of receivables (AR!A9)", next(f for f in second["delivery"]["findings"] if f["code"] == "BRIDGE_CAUSES_FOUND")["message"])
        self.assertEqual(script.asked, before, "the export asked nobody either")
        a = [texts_of(s) for s in Presentation(first.deck_path).slides]
        b = [texts_of(s) for s in Presentation(second["path"]).slides]
        self.assertEqual(self.qoe_all(a), self.qoe_all(b), "the QoE page is the same text")
        self.assertEqual(self.qoe_all(a).count(FOUND), 1)

    def test_a_remark_that_changes_keeps_what_was_searched_and_a_draft_that_cited_the_old_remark_is_not_used(self):
        script, first, work = self.first_export()
        NQ.prepare(work, {"__QoE__": "Management says the receivable is a one-off"})
        notes = [n for n in work.source.contracts["__QoE__"].notes]
        self.assertTrue(any(n.get("origin") == "search" and "免租期" in n["text"] for n in notes), "the searched note is kept")
        self.assertTrue(any(n.get("origin") == "person" for n in notes))
        candidate = work.source.candidates["__QoE__"]
        self.assertFalse(candidate.invalid_reason, "the draft cited the searched note and the table, which are all still there: it is bound again")
        commentary, _findings = NQ.commentary_from(work.source)
        self.assertEqual(NQ.session_of(work).bridge_causes["QoE"]["Impairment of receivables"], FOUND)

    def test_a_session_saved_and_opened_again_exports_the_same_reason_offline_and_asks_nobody(self):
        script, first, work = self.first_export()
        path = os.path.join(self.dir, "s.agent-session.json")
        work.save(path)
        saved = json.load(open(path, encoding="utf-8"))
        self.assertIn("bridge_lookups", saved["bridges"], "what the pages looked up is kept with the file")
        self.assertTrue(saved["bridges"]["bridge_asked"]["__QoE__"]["ok"])
        # the same workbook, read again: a fresh session on the same bytes (what SourceSession.load gives), with the box ticked as the file says
        from test_book import two_account_work
        fresh = two_account_work(script, config=work.config).source
        self.assertEqual(fresh.source_version, work.source.source_version, "the same bytes: the same reading")
        fresh.bridge_located = B.Located(bridges={"QoE": bridge(), "NAV": nav_bridge()})
        fresh.load_params = {"workbook": fresh.workbook_path}
        with mock.patch.object(SourceSession, "load", classmethod(lambda cls, **_k: fresh)):
            reopened = W.WorkSession.open(fresh.workbook_path, session_path=path, model=script, model_name="m")
        script.work = reopened
        self.assertTrue(reopened.source.include_bridges)
        self.assertNotIn("__QoE__", reopened.source.contracts, "the page's contract is not built until it is needed")
        asked = list(script.asked)
        out = reopened.export(out_path=os.path.join(self.dir, "reopened.pptx"), first_generation=True)
        data = out["data"]
        self.assertEqual(self.reason_line(data["path"]), self.reason_line(first.deck_path), "the offline export has the same reason")
        self.assertEqual(script.asked, asked, "and asked nobody")
        self.assertIn(("search", True), {(n.get("origin"), True) for n in reopened.source.contracts["__QoE__"].notes if n.get("origin") == "search"})
        self.assertEqual(NQ.write(reopened), {"accounts": [], "rows": [], "ok": [], "not_finished": []}, "a write on the reopened session asks nobody either")
        self.assertEqual(script.asked, asked)


def nav_tax_bridge():
    """The company's NAV: the net assets, an adjustment, and under 'other considerations' the tax exposure with its four taxes (the left table has all of them)."""
    rows = [row(4, "Management net assets", (313468,)), row(5, "Adjustments", (None,), "header"), row(6, "Write-down of equipment", (-300,), note="1"),
            row(8, "Adjusted net assets", (313168,), "subtotal"), row(9, "Other considerations", (None,), "header"),
            row(10, "Tax exposure", (-175059,), "subtotal", note="6"), row(11, "房产税", (-2993,)), row(12, "增值税", (-1061,)),
            row(13, "印花税", (-49,)), row(14, "所得税", (-170956,))]
    rows[5].formulas = {"D": "=SUM(D11:D14)"}
    return bridge("NAV", rows=rows, periods={"D": "2025-10-31"})


def tax_amounts(contract):
    """A writer asked for reasons that gave the left table's four tax amounts again (and a sentence that is its own summary)."""
    out = []
    for label, text in (("房产税", "2025年10月31日房产税为299.3万元"), ("增值税", "2025年10月31日增值税为106.1万元"), ("印花税", "2025年10月31日印花税为4.9万元"),
                        ("所得税", "2025年10月31日所得税为17,095.6万元")):
        out.append({"kind": "amount", "periods": [P25], "cites": [ref_of(contract, P25, label)], "text": text})
    return out


@unittest.skipUnless(TEMPLATE.exists(), "the real template is not in the repo; the deck is exported with it")
class TheRightColumnOfTheNav(Run):
    def nav_box(self, result):
        return "\n".join(t.get("textMainBullets", "") for t in self.pages(result) if t.get("projTitle", "").startswith(("净资产", "Net assets", "NAV")))

    def nav_all(self, result):
        return "\n".join(t.get("coSummaryShape", "") + "\n" + t.get("textMainBullets", "") for t in self.pages(result) if t.get("projTitle", "").startswith(("净资产", "Net assets", "NAV")))

    def test_amounts_the_left_table_has_are_not_written_again_in_the_right_column(self):
        script = Script(lambda c: qoe_claims(c)[:1], tax_amounts)
        result, work = self.run_book(script, agent=PYTHON, bridges={"QoE": bridge(), "NAV": nav_tax_bridge()})
        self.assertEqual(len(NQ.python_band_of(work.source, "NAV")), 3, "the page's own band is its three sentences, so what follows it would be the box's free paragraphs")
        passed = [v for v in work.source.candidates["__NAV__"].outcome["verdicts"] if v.get("verdict") == "verified"]
        self.assertEqual(len(passed), 4, "the four amounts are sentences the verifier PASSED: only where they go decides")
        text = self.nav_all(result)
        for sentence in ("2025年10月31日房产税为299.3万元", "2025年10月31日增值税为106.1万元", "2025年10月31日印花税为4.9万元", "2025年10月31日所得税为17,095.6万元"):
            self.assertNotIn(sentence, text, "a sentence that hangs on no item is not a free paragraph of the box")
        self.assertIn("BRIDGE_SENTENCES_NOT_ATTACHED", self.codes(result), "the delivery says what was left out")
        self.assertIn("税务", text, "the fixed tax sentence under the exposure is still there")

    def test_a_reason_with_a_cell_behind_it_stays_under_its_item(self):
        script = Script(reason_only(REASON), nav_claims, look=LOOK)
        result, _work = self.run_book(script, agent=PYTHON)
        self.assertIn(FOUND, self.qoe_text(self.pages(result)))


@unittest.skipUnless(TEMPLATE.exists(), "the real template is not in the repo; the deck is exported with it")
class TheSidecar(Run):
    def research(self, result):
        return sidecar_of(result.deck_path)["bridge_research"]

    def test_a_found_reason_is_there_with_its_cell_and_the_lookups(self):
        script = Script(reason_only(REASON), nav_claims, look=LOOK)
        result, _work = self.run_book(script, agent=PYTHON)
        qoe = self.research(result)["QoE"]
        self.assertEqual((qoe["asked"], qoe["why"], qoe["result"], qoe["budget"]), (True, "causes", "searched", False))
        self.assertEqual(qoe["lookups"], 1)
        item = next(i for i in qoe["items"] if i["item"] == "Impairment of receivables")
        self.assertEqual((item["status"], item["cell"]), ("found", "AR!A9"))
        self.assertEqual(qoe["lookup_log"][0]["tool"], "search_notes")
        self.assertGreaterEqual(qoe["lookup_log"][0]["hits"], 1)

    def test_python_s_own_searches_and_what_they_found_nothing_for(self):
        result, _work = self.run_book(Script(one_amount, nav_claims), agent=PYTHON)
        qoe = self.research(result)["QoE"]
        self.assertEqual(qoe["seeded_by_python"], qoe["lookups"])
        self.assertGreater(qoe["lookups"], 0)
        states = {i["item"]: i["status"] for i in qoe["items"]}
        self.assertEqual(states["Impairment of receivables"], "no_hit")
        item = next(i for i in qoe["items"] if i["item"] == "Impairment of receivables")
        self.assertTrue(item["lookups"] and item["lookups"][0]["seeded_by_python"])

    def test_a_model_fault_and_a_budget_stop_are_told_apart(self):
        from test_nav_qoe_auto import _Wrapped
        from test_agent_workflow import writer_view
        good = Script(reason_only(REASON), nav_claims, look=LOOK)

        def fails(system, user, n):
            if writer_view(user)["account"] == "__QoE__":
                raise RuntimeError("the gateway timed out")
            return good(system, user, n)
        result, _work = self.run_book(_Wrapped(good, fails), agent=PYTHON)
        qoe = self.research(result)["QoE"]
        self.assertEqual(qoe["result"], "model_error")
        self.assertTrue(all(i["status"] == "model_error" for i in qoe["items"] if i["status"] != "databook_remark"))
        result, _work = self.run_book(Script(lambda c: [], nav_claims, look=LOOK, looks=99), agent=PYTHON)
        qoe = self.research(result)["QoE"]
        self.assertTrue(qoe["budget"])
        self.assertIn("budget_stopped", {i["status"] for i in qoe["items"]})
        self.assertGreater(qoe["lookups"], 0, "what it looked up before it ran out is in the record")

    def test_the_findings_still_say_it_and_a_run_with_the_research_off_adds_nothing_to_the_sidecar(self):
        result, _work = self.run_book(Script(reason_only(REASON), nav_claims, look=LOOK), agent=dict(PYTHON, nav_qoe_research=False))
        self.assertNotIn("bridge_research", sidecar_of(result.deck_path))
        self.assertNotIn("bridge_research", result.delivery)
        result, _work = self.run_book(Script(reason_only(REASON), nav_claims, look=LOOK), agent=PYTHON, tick=False)
        self.assertNotIn("bridge_research", sidecar_of(result.deck_path), "the box is not ticked: no page, no record")

    def test_the_sidecar_reads_back_into_a_decision_and_a_decision_without_extras_is_what_it_was(self):
        result, _work = self.run_book(Script(reason_only(REASON), nav_claims, look=LOOK), agent=PYTHON)
        again = D.DeliveryDecision.from_dict(sidecar_of(result.deck_path))
        self.assertIn("QoE", again.extras["bridge_research"])
        plain = D.DeliveryDecision()
        self.assertEqual(sorted(plain.to_dict()), ["accounts", "assessed", "deliverable", "findings", "inputs", "status"])
        self.assertEqual(D.apply_dismissals(again, {}).extras, again.extras)


if __name__ == "__main__":
    unittest.main()
