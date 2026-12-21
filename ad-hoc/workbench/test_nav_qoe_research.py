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


def book_read_again(work):
    """A fresh session on the SAME workbook file (what SourceSession.load gives when a saved session is opened): the same bytes, so the same source version. (The tests used to write a second
    workbook, whose bytes differ when the clock crosses a second between the two: openpyxl stamps the file, and the version with it. They failed one run in three.)"""
    from test_agent_workflow import OTHER
    from test_book import build_contract
    from test_workspace import session_on
    fresh = session_on(work.source.workbook_path)
    other = build_contract(account=OTHER)
    other.binding = fresh.binding.to_dict()
    fresh.contracts[OTHER] = other
    return fresh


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
        fresh = book_read_again(work)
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


def digest_cells(sheet, labels, cells):
    """A digest with the given numeric cells of one tab, [(row, col, value)] (0-based), and the label of each row (what explore.grep reads)."""
    return {"sheets": {sheet: {"cells": {"r": [r for r, _c, _v in cells], "c": [c for _r, c, _v in cells], "v": [float(v) for _r, _c, v in cells], "block": [0] * len(cells)},
                               "row_labels": {str(r): text for r, text in labels.items()}, "col_labels": {}, "texts": []}}}


def digest_with(sheet, row_label, value, row=5, col=2):
    """A digest with one cell of one other tab: `value` at row `row` (0-based), column `col`, the row's label beside it (what explore.grep reads)."""
    return {"sheets": {sheet: {"cells": {"r": [row], "c": [col], "v": [float(value)], "block": [0]}, "row_labels": {str(row): row_label}, "col_labels": {}, "texts": []}}}


class WhereAnAmountIsWrittenElsewhere(Run):
    """2026-12-17, the reviewer's reading of the company's deck: an adjustment typed in by hand has no formula to follow, and a search by its NAME never meets the row it came from (only a
    company's name and the figure). The same amount, searched as a number in the other tabs, does. Python does that for nothing and puts the cell in the gap the writer reads."""

    def work_with(self, digest):
        script = Script(lambda c: [], nav_claims)
        work = Run.run_book  # noqa: F841 -- the book is made by run_book below; the digest is put on the session by the script's first call
        return script

    def session_with_digest(self, digest, bridges=None):
        script = Script(lambda c: [], nav_claims)
        result, work = self.run_book(script, agent=dict(PYTHON, nav_qoe_research=False), bridges=bridges)
        work.source.digest = digest
        work.source.text_cache.clear()
        return work

    def test_the_amount_of_an_item_is_found_in_another_tab_and_named_in_its_gap(self):
        work = self.session_with_digest(digest_with("Receivables", "*Tenant A", 40))
        leads = NQ.amount_leads(work.source, "QoE", "Impairment of receivables")
        self.assertEqual([(x["where"], x["row_label"]) for x in leads], [("Receivables!C6", "*Tenant A")], "-40 in 千元 is 40,000 yuan: the cell holds 40 in 千元")
        gap = next(g for g in NQ.page_gaps(work.source, "__QoE__") if g["need"].endswith("Impairment of receivables"))
        self.assertIn("Receivables!C6 (row '*Tenant A'", gap["label"])
        self.assertIn("ask search_notes for that row's name", gap["label"])

    def test_an_amount_written_in_many_cells_or_nowhere_gives_no_lead_and_the_page_s_own_tab_and_a_digest_less_session_give_none(self):
        work = self.session_with_digest({"sheets": {f"T{n}": {"cells": {"r": [n], "c": [2], "v": [40.0], "block": [0]}, "row_labels": {str(n): f"row {n}"}, "col_labels": {}, "texts": []}
                                                    for n in range(NQ.LEAD_COINCIDENCE + 1)}})
        self.assertEqual(NQ.amount_leads(work.source, "QoE", "Impairment of receivables"), [], "seven cells hold it: it says nothing of where it comes from")
        work = self.session_with_digest(digest_with("QoE", "Impairment of receivables", 40))
        self.assertEqual(NQ.amount_leads(work.source, "QoE", "Impairment of receivables"), [], "the page's own tab is the table itself")
        work = self.session_with_digest(None)
        self.assertEqual(NQ.amount_leads(work.source, "QoE", "Impairment of receivables"), [])
        work = self.session_with_digest(digest_with("Receivables", "*Tenant A", 40))
        self.assertEqual(NQ.amount_leads(work.source, "QoE", "Cut-off accruals"), [], "its amounts (50, 20, 5) are nowhere")

    def test_a_cell_that_is_only_near_the_amount_is_not_a_lead(self):
        """grep reads a 万元 cell of 3 as anything from 25,000 to 35,000 yuan (a figure rounded in a table), so it "found" the item of 25,000 and filed an unrelated row for it. Two cells hold the
        same amount when the cell scaled is the amount to the yuan."""
        work = self.session_with_digest(digest_with("Revenue", "*Tenant A", 3))
        self.assertEqual(NQ.amount_leads(work.source, "QoE", "Non-recurring revenue"), [], "3 万元 is 30,000 yuan, not the item's 25,000")
        work = self.session_with_digest(digest_with("Revenue", "*Tenant A", 2.5))
        self.assertEqual([x["where"] for x in NQ.amount_leads(work.source, "QoE", "Non-recurring revenue")], ["Revenue!C6"], "2.5 万元 is the item's 25,000 exactly")

    def test_an_amount_written_on_nine_cells_of_one_row_is_one_row_and_a_lead(self):
        """A line of a schedule has the management, audited and adjusted columns of three periods: the amount of one line is nine cells of ONE row. Counted in cells (more than six) it was thrown
        out as a coincidence, which is every line of every real schedule (2026-12-17, the reviewer's reading of the company's deck: five items, five without a lead)."""
        work = self.session_with_digest(digest_cells("Receivables", {5: "*Tenant A"}, [(5, c, 40.0) for c in range(2, 11)]))
        self.assertEqual([(x["where"], x["row_label"]) for x in NQ.amount_leads(work.source, "QoE", "Impairment of receivables")], [("Receivables!C6", "*Tenant A")])

    def test_cells_that_are_only_near_the_amount_do_not_cut_the_search_short_and_hide_the_exact_row(self):
        """The search stopped at ten cells and called itself truncated, so an item whose amount a dozen cells came near (a 万元 cell of 4.4 is within half a unit of 40,000 yuan) had no lead at
        all, the row that holds it to the yuan included."""
        cells = [(20 + i, 2, 4.4) for i in range(12)] + [(5, 2, 40.0)]
        work = self.session_with_digest(digest_cells("Receivables", {5: "*Tenant A", **{20 + i: f"row {i}" for i in range(12)}}, cells))
        self.assertEqual([x["where"] for x in NQ.amount_leads(work.source, "QoE", "Impairment of receivables")], ["Receivables!C6"])

    def test_an_amount_on_seven_rows_is_still_a_coincidence_and_the_other_page_s_tab_is_not_a_source(self):
        many = digest_cells("Receivables", {n: f"row {n}" for n in range(7)}, [(n, 2, 40.0) for n in range(7)])
        self.assertEqual(NQ.amount_leads(self.session_with_digest(many).source, "QoE", "Impairment of receivables"), [], "seven rows hold it")
        six = digest_cells("Receivables", {n: f"row {n}" for n in range(6)}, [(n, 2, 40.0) for n in range(6)])
        self.assertEqual(len(NQ.amount_leads(self.session_with_digest(six).source, "QoE", "Impairment of receivables")), NQ.LEAD_PER_ITEM, "six rows still say something: three of them are given")
        self.assertEqual(NQ.amount_leads(self.session_with_digest(digest_with("NAV", "Write-down of equipment", 40)).source, "QoE", "Impairment of receivables"), [],
                         "the NAV page's own table is not where a QoE amount comes from")

    def test_a_formula_that_reads_a_cell_of_another_tab_is_a_lead_whatever_the_amount_is_elsewhere(self):
        """NAV item 2 is `=-固定资产!Q21`: the databook says where it comes from, and the amount is also everywhere else (a small figure), so a search by number finds nothing worth having."""
        rows = [row(4, "Reported EBITDA", (1000, 1200, 700)), row(5, "Illustrative accounting adjustments", (None, None, None), "header"),
                B.BridgeRow(6, "Impairment of receivables", "1", {"D": -40, "E": 10, "F": 5}, {"D": "=-FA!Q21", "E": "=FA!R21+FA!S21"}, {}, {}, ["FA"], "line", False),
                row(7, "Illustratively adjusted EBITDA", (960, 1210, 705), "subtotal"), row(8, "Normalised EBITDA", (960, 1210, 705), "subtotal")]
        cells = [(20, 16, 40.0)] + [(n, 2, 40.0) for n in range(8)]
        digest = {"sheets": {"FA": digest_cells("FA", {20: "Electronic equipment"}, cells[:1])["sheets"]["FA"], "T": digest_cells("T", {n: f"row {n}" for n in range(8)}, cells[1:])["sheets"]["T"]}}
        work = self.session_with_digest(digest, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()})
        leads = NQ.amount_leads(work.source, "QoE", "Impairment of receivables")
        self.assertEqual([(x["where"], x["row_label"], x.get("formula")) for x in leads], [("FA!Q21", "Electronic equipment", True)], "the cell the formula reads; the sum of two cells is no amount")

    @staticmethod
    def as_schedules(work, *sheets):
        """What the agent has read of the book: the tabs it holds as an account's schedule (each frame knows its sheet)."""
        import pandas as pd
        for n, name in enumerate(sheets):
            frame = pd.DataFrame({"a": [1]})
            frame.attrs["source_sheet_name"] = name
            work.source.dfs[f"account{n}"] = frame
        work.source.text_cache.clear()

    def test_the_row_called_after_the_item_is_the_lead_whatever_number_of_other_rows_hold_the_amount(self):
        """2026-12-17, the reviewer and the company's run: an adjustment rolls up into a dozen subtotals of the period tabs (2023, 2024, 7M25), so its amount stood in more than six rows and every
        item whose breakdown is in a schedule was thrown out as a coincidence (the first fix: count the account schedules alone). The next deck still had no lead for an item whose row is called
        after it (a 财务尽调费 row against the item 财务尽调费调整): the crowd of other rows is no reason to drop the one that is about the item, and rows that are not about it were dropped anyway."""
        digest = {"sheets": {**digest_cells("Receivables", {5: "*Tenant A"}, [(5, 2, 40.0)])["sheets"], **digest_cells("P2024", {n: f"item {n}" for n in range(9)}, [(n, 2, 40.0) for n in range(9)])["sheets"]}}
        work = self.session_with_digest(digest)
        self.assertEqual([x["where"] for x in NQ.amount_leads(work.source, "QoE", "Impairment of receivables")], ["Receivables!C6"], "ten rows hold it, one is about the item")
        self.as_schedules(work, "Receivables", "P2024")
        self.assertEqual([x["where"] for x in NQ.amount_leads(work.source, "QoE", "Impairment of receivables")], ["Receivables!C6"], "the other nine are schedule rows too and have nothing to do with it")
        crowded = digest_cells("Receivables", {n: f"line {n}" for n in range(NQ.LEAD_COINCIDENCE + 1)}, [(n, 2, 40.0) for n in range(NQ.LEAD_COINCIDENCE + 1)])
        self.assertEqual(NQ.amount_leads(self.session_with_digest(crowded).source, "QoE", "Impairment of receivables"), [], "seven rows of the item's own tab: as good as one another, so it says nothing")

    def test_a_row_that_is_a_total_is_no_source_and_the_row_named_like_the_item_comes_first(self):
        total = digest_cells("Receivables", {5: "合计"}, [(5, 2, 40.0)])
        self.assertEqual(NQ.amount_leads(self.session_with_digest(total).source, "QoE", "Impairment of receivables"), [], "the total of a schedule is not where an amount comes from")
        self.assertEqual(NQ.amount_leads(self.session_with_digest(digest_cells("Receivables", {5: "Total receivables"}, [(5, 2, 40.0)])).source, "QoE", "Impairment of receivables"), [])
        two = {"sheets": {**digest_cells("Notes", {2: "Impairment"}, [(2, 2, 40.0)])["sheets"], **digest_cells("Receivables", {8: "Impairment provision"}, [(8, 2, 40.0)])["sheets"]}}
        leads = NQ.amount_leads(self.session_with_digest(two).source, "QoE", "Impairment of receivables")
        self.assertEqual([x["sheet"] for x in leads], ["Receivables"], "the row whose words the item shares most is the lead, and the one that shares fewer is not a second")

    def test_a_row_with_no_name_in_the_digest_is_named_by_its_leftmost_text(self):
        """2026-12-18, the company's run: the first column of 营业成本 is an account code stored as a number, so the digest (the text nearest to the left of the row's first number) gave the row no
        name, and the row called 财务尽调费 that holds the amount of the item 财务尽调费调整 was dropped for it."""
        digest = digest_cells("Costs", {}, [(7, 0, 6401000000.0), (7, 2, 40.0)])
        digest["sheets"]["Costs"]["texts"] = [[7, 1, "Impairment fee", 0, "remark", ""]]
        work = self.session_with_digest(digest)
        self.assertEqual([(x["where"], x["row_label"]) for x in NQ.amount_leads(work.source, "QoE", "Impairment of receivables")], [("Costs!C8", "Impairment fee")])

    def test_a_row_that_is_only_a_check_is_no_source(self):
        """2026-12-17, the reviewer's reading of the company's deck: the item's amount was given as written in the 'Check' row of the receivables schedule (a row that must read 0 against another),
        and not in the row of the line that holds it."""
        for label in ("Check", "check - difference to Financials", "勾稽", "核对", "应收账款 Check"):
            work = self.session_with_digest(digest_cells("Receivables", {5: label}, [(5, 2, 40.0)]))
            self.assertEqual(NQ.amount_leads(work.source, "QoE", "Impairment of receivables"), [], label)

    def test_a_row_of_a_tab_that_has_nothing_to_do_with_the_item_is_no_lead_but_two_of_its_amounts_on_one_row_are(self):
        """2026-12-17, the reviewer: a vendor's balance in the other payables tab held the same 62.2万元 as a cost cut-off adjustment and was given as its source. A figure alone is a coincidence
        until the row is about the item (the tab's or the row's name shares a word with the item's) or holds two of the item's amounts (the same row in two periods is not one)."""
        work = self.session_with_digest(digest_with("Payables", "Vendor X", 40))
        self.assertEqual(NQ.amount_leads(work.source, "QoE", "Impairment of receivables"), [], "one amount, and nothing in the names in common")
        work = self.session_with_digest(digest_cells("Payables", {5: "Vendor X"}, [(5, 2, 40.0), (5, 3, 10.0)]))
        self.assertEqual([x["where"] for x in NQ.amount_leads(work.source, "QoE", "Impairment of receivables")], ["Payables!C6"], "-40 and 10 are both on the row: no coincidence")
        work = self.session_with_digest(digest_with("Other payables", "Vendor X", 50))
        self.assertEqual(NQ.amount_leads(work.source, "QoE", "Cut-off accruals"), [], "the words every name has (other, adjustments, company) are no words in common")

    def test_only_the_rows_most_about_the_item_are_leads(self):
        """The reviewer: the receivable of one tenant was found in the receivables tab and in the other receivables tab; the first is the item's, so the second is no lead (a wrong lead costs
        more than none)."""
        digest = {"sheets": {**digest_cells("Notes", {2: "Impairment"}, [(2, 2, 40.0)])["sheets"], **digest_cells("Receivables", {8: "Impairment provision"}, [(8, 2, 40.0)])["sheets"],
                             **digest_cells("Other", {3: "Tenant A"}, [(3, 2, 40.0), (3, 3, 10.0)])["sheets"]}}
        leads = NQ.amount_leads(self.session_with_digest(digest).source, "QoE", "Impairment of receivables")
        self.assertEqual([x["sheet"] for x in leads], ["Other"], "a row that holds two of the item's amounts comes before one that holds one, whatever its name")
        digest["sheets"].pop("Other")
        self.assertEqual([x["sheet"] for x in NQ.amount_leads(self.session_with_digest(digest).source, "QoE", "Impairment of receivables")], ["Receivables"])

    def test_a_formula_that_names_the_cell_is_the_lead_and_the_search_by_number_is_not_made(self):
        """2026-12-17, the reviewer: NAV item 2 reads a cell of 固定资产 and still got the rows of other tabs that hold the same figure, among them a gas bill and a valuation fee. The databook
        says where the item comes from; a second opinion by number can only be wrong."""
        rows = [row(4, "Reported EBITDA", (1000, 1200, 700)), row(5, "Illustrative accounting adjustments", (None, None, None), "header"),
                B.BridgeRow(6, "Impairment of receivables", "1", {"D": -40, "E": 10, "F": 5}, {"D": "=-FA!Q21"}, {}, {}, ["FA"], "line", False),
                row(7, "Illustratively adjusted EBITDA", (960, 1210, 705), "subtotal"), row(8, "Normalised EBITDA", (960, 1210, 705), "subtotal")]
        digest = {"sheets": {"FA": digest_cells("FA", {20: "Electronic equipment"}, [(20, 16, 40.0)])["sheets"]["FA"],
                             "Receivables": digest_cells("Receivables", {5: "Impairment provision"}, [(5, 2, 40.0)])["sheets"]["Receivables"]}}
        work = self.session_with_digest(digest, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()})
        self.assertEqual([x["where"] for x in NQ.amount_leads(work.source, "QoE", "Impairment of receivables")], ["FA!Q21"])

    def test_an_item_that_adds_up_lines_is_looked_for_by_its_lines_and_not_by_its_total(self):
        """QoE item 2 (the cut-off adjustment) is the sum of three lines. Searched by its total it met a tenant's row of a rent roll; the lines, each written in a schedule, were never searched."""
        rows = [row(4, "Reported EBITDA", (1000, 1200, 700)), row(5, "Illustrative accounting adjustments", (None, None, None), "header"),
                B.BridgeRow(6, "Cut-off adjustments", "2", {"D": -90, "E": 30, "F": 8}, {"D": "=SUM(D7:D8)", "E": "=SUM(E7:E8)", "F": "=SUM(F7:F8)"}, {}, {}, [], "subtotal", False),
                row(7, "Cut-off of tax", (-60, 20, 5)), row(8, "Cut-off of fees", (-30, 10, 3)),
                row(9, "Illustratively adjusted EBITDA", (910, 1230, 710), "subtotal"), row(10, "Normalised EBITDA", (910, 1230, 710), "subtotal")]
        sheets = {**digest_cells("Tax", {5: "Property tax"}, [(5, 2, 60.0)])["sheets"], **digest_cells("Costs", {7: "Outsourcing fees"}, [(7, 2, 30.0)])["sheets"],
                  **digest_cells("Rent roll", {3: "Tenant Z"}, [(3, 2, 90.0)])["sheets"]}
        work = self.session_with_digest({"sheets": sheets}, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()})
        leads = NQ.amount_leads(work.source, "QoE", "Cut-off adjustments")
        self.assertEqual([(x["where"], x["row_label"], x["child"]) for x in leads], [("Tax!C6", "Property tax", "Cut-off of tax"), ("Costs!C8", "Outsourcing fees", "Cut-off of fees")],
                         "one lead for each line, and nothing from the rent roll that happens to hold the total")
        gap = next(g for g in NQ.page_gaps(work.source, "__QoE__") if g["need"].endswith("Cut-off adjustments"))
        self.assertIn("for its line 'Cut-off of tax'", gap["label"])

    def test_a_line_is_also_found_in_the_tabs_of_the_other_periods_under_the_same_name(self):
        """2026-12-18, the reviewer: the tax line of the cut-off item was found in the tab of one period and written with that period's amount only; the other two periods are in the tabs of
        their own, in a row of the same name. The first lead and the rows of that name (at most LEAD_CHILD_ROWS) are the line's leads."""
        rows = [row(4, "Reported EBITDA", (1000, 1200, 700)), row(5, "Illustrative accounting adjustments", (None, None, None), "header"),
                B.BridgeRow(6, "Cut-off adjustments", "2", {"D": -90, "E": 30, "F": 8}, {"D": "=SUM(D7:D8)", "E": "=SUM(E7:E8)", "F": "=SUM(F7:F8)"}, {}, {}, [], "subtotal", False),
                row(7, "Cut-off of tax", (-60, 20, 5)), row(8, "Cut-off of fees", (-30, 10, 3)),
                row(9, "Illustratively adjusted EBITDA", (910, 1230, 710), "subtotal"), row(10, "Normalised EBITDA", (910, 1230, 710), "subtotal")]
        sheets = {**digest_cells("Tax", {5: "Property tax"}, [(5, 2, 60.0)])["sheets"], **digest_cells("Tax2024", {5: "Property tax"}, [(5, 2, 20.0)])["sheets"],
                  **digest_cells("Tax2025", {5: "Property tax"}, [(5, 2, 5.0)])["sheets"], **digest_cells("Costs", {7: "Outsourcing fees"}, [(7, 2, 30.0)])["sheets"]}
        work = self.session_with_digest({"sheets": sheets}, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()})
        leads = NQ.amount_leads(work.source, "QoE", "Cut-off adjustments")
        self.assertEqual([(x["where"], x["child"]) for x in leads], [("Tax!C6", "Cut-off of tax"), ("Tax2024!C6", "Cut-off of tax"), ("Tax2025!C6", "Cut-off of tax"), ("Costs!C8", "Cut-off of fees")])

    def test_the_financials_tab_is_not_a_place_the_page_names(self):
        rows = [row(4, "Reported EBITDA", (1000, 1200, 700)), row(5, "Illustrative accounting adjustments", (None, None, None), "header"),
                B.BridgeRow(6, "Impairment of receivables", "1", {"D": -40, "E": 10, "F": 5}, {"D": "=-Financials!K29"}, {}, {}, ["Financials"], "line", False),
                row(7, "Illustratively adjusted EBITDA", (960, 1210, 705), "subtotal"), row(8, "Normalised EBITDA", (960, 1210, 705), "subtotal")]
        digest = digest_cells("Financials", {28: "Long-term prepaid expenses"}, [(28, 10, 40.0)])
        digest["sheets"]["Financials"]["status"] = "financials"
        work = self.session_with_digest(digest, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()})
        self.assertEqual(NQ.amount_leads(work.source, "QoE", "Impairment of receivables"), [])

    def test_the_writer_is_asked_for_a_sentence_a_report_would_have_and_in_whole_yuan(self):
        zh, en = NQ.request_for("QoE", "Chi", research=True), NQ.request_for("QoE", "Eng", research=True)
        self.assertIn("不要写“该金额同时写在某某表的某某行”这类对账用语", zh)
        self.assertIn("写整数元（116元，不写116.15元）", zh)
        self.assertIn("每个有这样的表的项目各另写一句", zh, "a sentence for each item that has a row found for it, not for the ones the writer happens to pick (the 21:14 deck had two of three)")
        self.assertIn("不加“表”字", zh)
        self.assertIn("一句只写一个项目", zh, "the 11:48 deck had one sentence for three items, which belongs to none")
        self.assertIn("never two items in one sentence", en)
        self.assertIn("write one more sentence for each such item", en)
        self.assertIn("not the Financials tab", en)
        self.assertIn("whole yuan (116, not 116.15)", en)

    def test_the_writer_is_told_which_period_words_a_balance_row_and_a_profit_and_loss_row_take(self):
        """The 14:45 deck wrote 2023年末 / 2025年7月末 for tax, cost and expense lines (the 12:35 deck had 年度 / 1-7月): the brief's one example was a balance, and the writer copied it."""
        zh, en = NQ.request_for("QoE", "Chi", research=True), NQ.request_for("QoE", "Eng", research=True)
        self.assertIn("资产负债表的行（期末余额）写“2023年末”“2025年7月末”", zh)
        self.assertIn("利润表的行（收入、成本、费用、税金等一段期间的发生额）写“2023年度”“2025年1-7月”", zh)
        self.assertIn("同一句里不要混用", zh)
        self.assertIn("2023年度为35.2万元", zh, "an example of each kind, or the writer copies the only one it has")
        self.assertIn("a profit and loss row (income, cost, expense, tax: an amount over a span) is 'in FY2023'", en)
        self.assertIn("one sentence does not mix the two", en)

    def test_a_hidden_tab_is_no_lead_whether_a_formula_reads_it_or_a_search_finds_it(self):
        """The digest is read through visible_sheets everywhere (test_evidence_contract scans for a reader that does not): a tab the workbook hides is not evidence."""
        rows = [row(4, "Reported EBITDA", (1000, 1200, 700)), row(5, "Illustrative accounting adjustments", (None, None, None), "header"),
                B.BridgeRow(6, "Impairment of receivables", "1", {"D": -40, "E": 10, "F": 5}, {"D": "=-FA!Q21"}, {}, {}, ["FA"], "line", False),
                row(7, "Illustratively adjusted EBITDA", (960, 1210, 705), "subtotal"), row(8, "Normalised EBITDA", (960, 1210, 705), "subtotal")]
        digest = digest_cells("FA", {20: "Electronic equipment"}, [(20, 16, 40.0), (21, 2, 40.0)])
        self.assertTrue(NQ.amount_leads(self.session_with_digest(digest, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()}).source, "QoE", "Impairment of receivables"))
        digest["sheets"]["FA"]["hidden"] = True
        self.assertEqual(NQ.amount_leads(self.session_with_digest(digest, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()}).source, "QoE", "Impairment of receivables"), [])

    @unittest.skipUnless(TEMPLATE.exists(), "the real template is not in the repo; the deck is exported with it")
    def test_python_searches_for_the_name_of_that_row_too_and_this_costs_the_writer_no_lookup(self):
        """Nine items, nine searches by name and one by the row's name: more than the eight lookups a page has. The writer then still has all its eight (its own search finds AR!A9)."""
        from test_nav_qoe_write import P23, P24, P25
        names = ["Impairment of receivables"] + [f"Adjustment {w}" for w in ("alpha", "bravo", "charlie", "delta", "echo", "foxtrot", "golf", "hotel")]
        rows = [row(4, "Reported EBITDA", (1000, 1200, 700)), row(5, "Illustrative accounting adjustments", (None, None, None), "header")]
        rows += [row(6 + i, name, (-40 if i == 0 else -(3 + i) * 7, 10 + i, 5 + 2 * i), note=str(i + 1)) for i, name in enumerate(names)]
        rows += [row(15, "Illustratively adjusted EBITDA", (910, 1230, 710), "subtotal"), row(16, "Normalised EBITDA", (885, 1230, 720), "subtotal")]
        script = Stepper(reason_only(REASON), nav_claims)
        result, work = self.run_book(script, agent=PYTHON, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()},
                                     before=lambda w: setattr(w.source, "digest", digest_with("Receivables", "*Tenant A", 40)))
        looked = work.source.bridge_lookups["__QoE__"]
        by_python = [x for x in looked if x.get("seeded")]
        self.assertGreater(len(by_python), CT.PAGE_LOOKUPS, "Python searched more than a page may ask for")
        self.assertIn("*Tenant A", [x["args"] for x in by_python if "Tenant" in x["args"]][0], "one search is by the name of the row the amount was found on")
        mine = [x for x in looked if not x.get("seeded")]
        self.assertTrue(mine and mine[0]["ok"] and "免租期" in mine[0]["args"], "the writer's own lookup was run, not refused for want of lookups")
        self.assertIn(FOUND, self.qoe_text(self.pages(result)))


class Stepper(Script):
    """The writer that answers twice with a draft and no lookup (the company's), then asks for a lookup of its own, then writes the reason."""

    def __call__(self, system, user, n):
        from test_agent_workflow import writer_view
        view = writer_view(user)
        account = view["account"]
        k = len(self.users.get(account, []))
        if account == "__QoE__" and k < 3:
            self.asked.append(account)
            self.views[account] = view
            self.users.setdefault(account, []).append(user)
            return {"draft": {"claims": [], "unresolved": []}} if k < 2 else LOOK
        return super().__call__(system, user, n)


class AReasonThatSaysTheItemsNameAgain(unittest.TestCase):
    """A reason that rests on the label of a row of the table, on the table's own tab, is the table read back: placed under the item it only says the item's name again."""

    def contract_and_bridge(self, note):
        from fdd_utils.ai import bridge_contract as BC
        b = bridge()
        contract = BC.build_bridge_contract(b, "QoE")
        contract.notes.append(dict(note, id="QoE|note|99", ref="N99", kind="searched_remark", origin="search", period=None))
        return contract, b

    def place(self, note):
        contract, b = self.contract_and_bridge(note)

        class Session:
            language, include_bridges, workspace = "Eng", True, None
            bridge_located = type("L", (), {"bridges": {"QoE": b}, "candidates": [], "ambiguous": {}})()
            workbook_path = ""
        sentence = "Impairment of receivables：the receivable is written off as uncollectable"
        return NQ.place_causes(Session(), "QoE", [sentence], ["cause"], {sentence: ["N99"]}, contract, skip=0)

    def test_the_label_of_the_table_s_own_row_does_not_ground_a_reason(self):
        _kept, _k, placed, _s = self.place({"sheet": "QoE", "address": "B6", "text": "Impairment of receivables"})
        self.assertEqual(placed, {}, "a note that is the label of the item on the table's own tab explains nothing")
        _kept, _k, placed, _s = self.place({"sheet": "QoE", "address": "B6", "text": "*Impairment of receivables"})
        self.assertEqual(placed, {}, "a star in front of the name is still the name")

    def test_a_cell_of_another_tab_or_another_text_of_the_own_tab_still_does(self):
        _kept, _k, placed, _s = self.place({"sheet": "AR", "address": "A9", "text": "Impairment of receivables"})
        self.assertEqual(list(placed), ["Impairment of receivables"], "the same words on another tab are the databook's own record of the item")
        _kept, _k, placed, _s = self.place({"sheet": "QoE", "address": "B30", "text": "Note 1: the tenant has not paid since 2023 and the receivable is written off"})
        self.assertEqual(list(placed), ["Impairment of receivables"], "a footnote of the table's own tab is the databook's word")


#: the row of another tab that holds the amount of "Impairment of receivables" (40 in 千元 in the 2023 column) and two figures of its own in the next columns (nothing else in the book is 7 or 3).
#: Found by its amount it is a lead and not a source (the item's FY2023 turned over, one amount: the second review of 2026-12-18, P0); it is what a formula `=-Receivables!C6` of the item reads
TRACE_DIGEST = {"sheets": {"Receivables": {"cells": {"r": [5, 5, 5], "c": [2, 3, 4], "v": [40.0, 7.0, 3.0], "block": [0, 0, 0]}, "row_labels": {"5": "*Tenant A"}, "col_labels": {}, "texts": []}}}
#: the same row holding the item's FY2023 and FY2024 amounts, each with its sign in its own period (-40 and 10 in 千元; 3 is no amount of it): its source, C6:D6, and not E6
TRACE_SERIES = {"sheets": {"Receivables": {"cells": {"r": [5, 5, 5], "c": [2, 3, 4], "v": [-40.0, 10.0, 3.0], "block": [0, 0, 0]}, "row_labels": {"5": "*Tenant A"}, "col_labels": {},
                                           "texts": []}}}
TRACE_ROW = "同一金额也写在Receivables表“*Tenant A”一行：2023年12月31日为-4.0万元，2024年12月31日为1.0万元"


def fake_stage_columns(source, sheet):
    """What explore.stage_columns reads from the frame of a tab with a stage row and a date row: the three columns of the row above are the three periods of the page."""
    from test_nav_qoe_write import P23
    return {"sheet": sheet, "blocks": [{"stage_row": 0, "date_row": 0, "columns": [{"col": c, "stage": "Indicative adjusted", "period": p} for c, p in ((2, P23), (3, P24), (4, P25))]}]}


def the_traced_row(sentence=TRACE_ROW, periods=None):
    """The writer that, with no note to cite, says where the amount of the first item is also written: it cites the cells Python filed for it."""
    from test_nav_qoe_write import P23

    def plan(contract):
        facts = [f for f in sorted(contract.facts, key=lambda f: f["period"]) if f.get("trace") == "Impairment of receivables"]
        refs = [f["ref"] for f in facts]
        return [{"kind": "amount", "periods": periods or sorted({f["period"] for f in facts}), "cites": refs, "text": sentence}] if refs else []
    return plan


@unittest.skipUnless(TEMPLATE.exists(), "the real template is not in the repo; the deck is exported with it")
class AnAmountTracedAcrossTheTabs(Run):
    """2026-12-17, the owner: the agent traces the source across the tabs and writes what it found, with a note or without. The amount of an item that is written in another tab is a row of that
    tab filed on the page's contract as cells the verifier holds a sentence to; the sentence says where the amount is also written, and the page puts it under the item."""

    def setUp(self):
        super().setUp()
        from fdd_utils.agent import explore as X
        patch = mock.patch.object(X, "stage_columns", fake_stage_columns)
        patch.start()
        self.addCleanup(patch.stop)

    def run_traced(self, plan, agent=None, digest=TRACE_SERIES):
        script = Script(plan, nav_claims, look=LOOK)
        result, work = self.run_book(script, agent=agent or PYTHON, before=lambda w: setattr(w.source, "digest", digest))
        return script, result, work

    def item_line(self, result):
        return next((l for l in self.qoe_text(self.pages(result)).splitlines() if l.startswith("1. Impairment of receivables")), "")

    def test_the_row_of_the_other_tab_is_filed_as_cells_the_writer_is_shown_and_may_cite(self):
        script, _result, work = self.run_traced(the_traced_row())
        filed = NQ.traces_of(work.source, "__QoE__")
        self.assertEqual(list(filed), ["Impairment of receivables"], "only the item whose amount is written in another tab")
        self.assertEqual([(r["where"], r["row_label"], len(r["refs"])) for r in filed["Impairment of receivables"]], [("Receivables!C6:D6", "*Tenant A", 2)],
                         "the cells that hold the item's amounts, not E6 beside them")
        facts = [f for f in work.source.contracts["__QoE__"].facts if f.get("trace")]
        self.assertEqual([(f["period"], f["value"], f["tie"], f["basis"], f["trace_basis"]) for f in facts],
                         [("2023-12-31", -40000.0, "not_comparable", "located_support", "series"), ("2024-12-31", 10000.0, "not_comparable", "located_support", "series")],
                         "the cells are read from the digest by Python, in yuan")
        shown = [t for t in script.views["__QoE__"].get("supporting_tables") or [] if t.get("found_for")]
        self.assertEqual([t["found_for"] for t in shown], ["Impairment of receivables"], "the writer's evidence has the row, said to be found for that item")
        self.assertIn("not why it is there", shown[0]["write"])
        self.assertEqual([r["line"] for r in shown[0]["rows"]], ["*Tenant A"])
        gap = next(g for g in NQ.page_gaps(work.source, "__QoE__") if g["need"].endswith("Impairment of receivables"))
        self.assertIn("filed in EVIDENCE's supporting_tables", gap["label"])

    def test_with_no_note_the_item_says_where_its_amount_is_also_written_and_the_delivery_says_so(self):
        script, result, work = self.run_traced(the_traced_row())
        line = self.item_line(result)
        # the line is Python's in its level's words since the third review of 7490578 (2026-12-20, B.6); it was the writer's 'Receivables表“Tenant A”一行' until then
        self.assertIn("与Receivables中的Tenant A同期金额一致", line, "the item has the tab and the row under it, without the workpaper's * in front of the name")
        self.assertIn("待补充：调整原因、处理方式及影响", line, "and still says its reason is to be added: the row is where the amount is, not why it is there (the pages were eleven markers and nothing else)")
        self.assertLess(line.index("与Receivables"), line.index("待补充"), "the source first, then what is missing")
        finding = next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_SOURCES_TRACED" and "QoE" in f["message"])
        self.assertIn("Impairment of receivables (Receivables!C6:D6)", finding["message"])
        codes = [f["code"] for f in result.delivery["findings"] if "QoE" in f["message"]]
        self.assertNotIn("BRIDGE_CAUSES_FOUND", codes, "it is a source, not a reason: the delivery does not call it one")
        self.assertIn("Impairment of receivables", next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_ITEM_CAUSES_NOT_WRITTEN" and "QoE" in f["message"])["message"],
                      "and the delivery still lists the item as lacking its reason")
        record = NQ.research_record(work.source)["QoE"]
        self.assertEqual(sidecar_of(result.deck_path)["bridge_research"]["QoE"]["items"][0]["traced"][0]["where"], "Receivables!C6:D6", "and the sidecar the company reads has it")
        item = next(i for i in record["items"] if i["item"] == "Impairment of receivables")
        self.assertEqual(item["status"], "traced")
        self.assertEqual(item["cell"], "Receivables!C6:D6")
        self.assertEqual(item["traced"], [{"where": "Receivables!C6:D6", "row_label": "*Tenant A", "written": True}])
        self.assertEqual(item["leads"], [{"where": "Receivables!C6", "row_label": "*Tenant A"}], "and what Python found is in the sidecar whether or not the writer used it")
        self.assertNotIn("formulas", item, "typed in, not calculated: no formula to show")
        other = next(i for i in record["items"] if i["item"] == "Cut-off accruals")
        self.assertNotIn("traced", other)
        self.assertNotEqual(other["status"], "traced")

    def test_the_sidecar_says_why_an_item_has_no_lead_and_which_leads_were_not_filed(self):
        """2026-12-17, the company's paste: an item with an exact row in another tab and no lead, and a lead (a period tab) that gave no figure and was filed nowhere. The sidecar is all there is to
        read on the company's machine, so it says what each amount met, and which leads gave nothing to file."""
        _script, _result, work = self.run_traced(the_traced_row())
        record = NQ.research_record(work.source)["QoE"]["items"]
        cut = next(i for i in record if i["item"] == "Cut-off accruals")
        self.assertNotIn("leads", cut)
        self.assertTrue(any("50,000.00" in line and "0 row(s)" in line for line in cut["no_lead"]), cut)
        # P7's row holds the item's FY2023 amount turned over and its FY2024 amount with its sign (a lead as good as the Receivables row): no one reading gives two of its amounts
        work.source.digest = {"sheets": {**TRACE_SERIES["sheets"], **digest_cells("P7", {3: "Impairment"}, [(3, 2, 40.0), (3, 3, 10.0)])["sheets"]}}
        work.source.text_cache.clear()
        item = next(i for i in NQ.research_record(work.source)["QoE"]["items"] if i["item"] == "Impairment of receivables")
        self.assertEqual([x["where"] for x in item["leads"]], ["Receivables!C6", "P7!C4"])
        self.assertEqual(item["unfiled"], ["P7!C4"], "a lead that gave nothing to file")
        self.assertIn("no one reading", item["unfiled_why"]["P7!C4"], "and why: 40 read as FY2023's is turned over, 10 as FY2024's is not")

    def test_the_sidecar_shows_the_formula_of_an_item_that_has_one(self):
        """2026-12-17, the reviewer: NAV items 2 and 3 were written one version and bare the next, and the sidecar could not say whether their formulas, their leads or the writer changed. An item
        whose own cells are calculated shows the formulas (up to three), so that the company's paste says where the databook takes it from."""
        _script, _result, work = self.run_traced(the_traced_row())
        work.source.bridge_located.bridges["QoE"].rows[2].formulas = {"D": "=-FA!Q21", "E": "=-FA!R21", "F": "=-FA!Q21"}
        item = next(i for i in NQ.research_record(work.source)["QoE"]["items"] if i["item"] == "Impairment of receivables")
        self.assertEqual(item["formulas"], ["=-FA!Q21", "=-FA!R21"])

    def test_a_figure_the_cells_do_not_have_is_refused_and_python_writes_the_line_from_the_cells(self):
        """The writer's sentence has a figure the row does not (0.9万元, the row has 0.7万元): the verifier refuses it. The item is not left bare for that, since the row and its figures are
        Python's: the line is written from the cells (2026-12-18, the same book gave the line one run and none the next, with identical leads)."""
        wrong = TRACE_ROW.replace("1.0万元", "0.9万元")
        script, result, work = self.run_traced(the_traced_row(wrong))
        line = self.item_line(result)
        self.assertNotIn("0.9万元", line)
        # in the words of a series since the third review of 7490578 (2026-12-20, B.6), which were '对应Receivables中的Tenant A，…'
        self.assertIn("与Receivables中的Tenant A同期金额一致，FY2023为-4万元，FY2024为1万元", line, "the table's own period words, the row's name without its *, each amount from its cell")
        self.assertLess(line.index("与Receivables"), line.index("待补充"), "and the item still says its reason is to be added")
        finding = next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_SOURCES_TRACED" and "QoE" in f["message"])
        self.assertIn("1 of those lines are Python's", finding["message"])
        item = next(i for i in NQ.research_record(work.source)["QoE"]["items"] if i["item"] == "Impairment of receivables")
        self.assertEqual((item["status"], item["source_line"]), ("traced", "python"))
        self.assertEqual(item["traced"], [{"where": "Receivables!C6:D6", "row_label": "*Tenant A", "written": True}])

    def test_with_no_sentence_at_all_or_with_the_writer_s_own_python_writes_the_line_in_the_words_of_its_level(self):
        """Named ..._the_writer_s_own_is_kept_when_it_landed until the third review of 7490578 (2026-12-20, B.6): a sentence that passed the verifier was the line. The page now says a
        source only in the words of its level, which a writer's sentence is not held to (that would take a list of words), so the line is Python's either way."""
        script, result, work = self.run_traced(lambda contract: [])
        self.assertIn("与Receivables中的Tenant A同期金额一致", self.item_line(result), "the writer wrote nothing about the row")
        script, result, work = self.run_traced(the_traced_row())
        item = next(i for i in NQ.research_record(work.source)["QoE"]["items"] if i["item"] == "Impairment of receivables")
        self.assertEqual(item["source_line"], "python")
        self.assertIn("与Receivables中的Tenant A同期金额一致", self.item_line(result))
        self.assertNotIn("Receivables表“Tenant A”一行", self.item_line(result), "the writer's sentence for the row is not the line")

    def test_python_s_line_puts_the_rows_of_one_name_in_the_period_tabs_into_one_line(self):
        """The same row in the tabs of three periods is one line of the page, not three clauses that each begin 对应X."""
        script, result, work = self.run_traced(lambda contract: [])
        contract = work.source.contracts["__QoE__"]
        facts = [f for f in contract.facts if f.get("trace")]
        refs = {f["period"]: f for f in facts}
        base = facts[0]
        contract.facts[:] = [f for f in contract.facts if not f.get("trace")]
        # filed as `same_name` since the third review of 7490578 (2026-12-20, B.2): rows of other tabs are no longer one series, and a row of the line's own name is filed cell by cell
        for n, (period, sheet, value) in enumerate([("2023-12-31", "2023", -622000.0), ("2024-12-31", "2024", -648000.0), ("2025-10-31", "7M25", 432000.0)]):
            contract.facts.append(dict(base, ref=f"F9{n}", id=f"trace-{n}", sheet=sheet, table=f"t{n}", period=period, value=value, line="税金及附加", where=f"{sheet}!I78",
                                       trace_basis="same_name"))
        work.source.bridge_trace_text = {}
        NQ.python_source_lines(work.source, "QoE", contract, {})
        self.assertEqual(work.source.bridge_trace_text["QoE"]["Impairment of receivables"], "与同名项目税金及附加同额，FY2023为-62.2万元，FY2024为-64.8万元，10M2025为43.2万元")

    def test_python_s_line_in_english_and_with_one_amount_for_every_period(self):
        script, result, work = self.run_traced(lambda contract: [])
        contract = work.source.contracts["__QoE__"]
        work.source.language = "Eng"
        work.source.bridge_trace_text = {}
        NQ.python_source_lines(work.source, "QoE", contract, {})
        # the words of a series since the third review of 7490578 (2026-12-20, B.6); they were 'Corresponds to Tenant A in Receivables: …' and '对应Receivables中的Tenant A，…'
        self.assertEqual(work.source.bridge_trace_text["QoE"]["Impairment of receivables"], "Same-period amounts agree with Tenant A in Receivables: FY2023: RMB -40,000; FY2024: RMB 10,000")
        for f in contract.facts:                                             # the same amount in each period: said once, from the first period to the last
            if f.get("trace"):
                f["value"] = 411800.0
        work.source.language = "Chi"
        work.source.bridge_trace_text = {}
        NQ.python_source_lines(work.source, "QoE", contract, {})
        self.assertEqual(work.source.bridge_trace_text["QoE"]["Impairment of receivables"], "与Receivables中的Tenant A同期金额一致，FY2023至FY2024均为41.2万元")
        work.source.bridge_trace_text = {}
        NQ.python_source_lines(work.source, "QoE", contract, {"Impairment of receivables": "a reason"})
        self.assertEqual(work.source.bridge_trace_text["QoE"], {}, "an item that has a reason of its own is not given a source line")

    def test_a_second_write_and_a_session_opened_again_keep_the_source_line_and_ask_nobody(self):
        script, first, work = self.run_traced(the_traced_row())
        before = list(script.asked)
        refs_before = NQ.traces_of(work.source, "__QoE__")
        NQ.write(work)                                                        # the page's contract is built again
        self.assertEqual(script.asked, before, "zero extra model calls")
        self.assertEqual(NQ.traces_of(work.source, "__QoE__"), refs_before, "the same cells under the same refs")
        second = work.export(out_path=os.path.join(self.dir, "again.pptx"), first_generation=True)["data"]
        slides = [texts_of(s) for s in Presentation(second["path"]).slides]
        # Python's line in its level's words since the third review of 7490578 (2026-12-20, B.6); the writer's sentence ('Receivables表“Tenant A”一行') was the line until then
        self.assertIn("与Receivables中的Tenant A同期金额一致", self.qoe_text(slides))
        self.assertEqual(script.asked, before)
        path = os.path.join(self.dir, "s.agent-session.json")
        work.save(path)
        fresh = book_read_again(work)
        fresh.bridge_located = B.Located(bridges={"QoE": bridge(), "NAV": nav_bridge()})
        fresh.digest = TRACE_SERIES
        fresh.load_params = {"workbook": fresh.workbook_path}
        with mock.patch.object(SourceSession, "load", classmethod(lambda cls, **_k: fresh)):
            reopened = W.WorkSession.open(fresh.workbook_path, session_path=path, model=script, model_name="m")
        script.work = reopened
        out = reopened.export(out_path=os.path.join(self.dir, "reopened.pptx"), first_generation=True)["data"]
        slides = [texts_of(s) for s in Presentation(out["path"]).slides]
        self.assertIn("与Receivables中的Tenant A同期金额一致", self.qoe_text(slides), "the offline export has the source line too")
        self.assertEqual(script.asked, before, "and asked nobody")

    def test_a_run_with_the_research_off_files_nothing(self):
        _script, _result, work = self.run_traced(the_traced_row(), agent=dict(PYTHON, nav_qoe_research=False))
        self.assertEqual(NQ.traces_of(work.source, "__QoE__"), {})
        self.assertFalse([f for f in work.source.contracts["__QoE__"].facts if f.get("trace")])

    def test_a_row_found_by_two_of_an_item_s_amounts_is_filed_once_and_a_row_with_no_period_is_filed_as_its_own_cell(self):
        """A tab with no date row gives its cell only when the tab's NAME says the period (a period tab: 7M25, 2023) and it is the period the item has that amount in. 2026-12-18
        (docs/agentic-fdd/PLAN.md B): a tab that says no period at all ('Receivables') was filed under whichever of the item's periods had the amount, as if it had been read there."""
        import copy
        three = copy.deepcopy(TRACE_SERIES)
        three["sheets"]["Receivables"]["cells"]["v"] = [-40.0, 10.0, 5.0]               # the item's three amounts; 5 is also Cut-off accruals' 10M2025 in 千元 and its FY2023 turned over in 万元
        script, _result, work = self.run_traced(the_traced_row(), digest=three)
        rows = NQ.traces_of(work.source, "__QoE__")["Impairment of receivables"]
        self.assertEqual([(r["where"], len(r["refs"])) for r in rows], [("Receivables!C6:E6", 3)], "the same row, found by three amounts, is one table of cells")
        self.assertEqual(sorted(NQ.traces_of(work.source, "__QoE__")), ["Impairment of receivables"], "one cell that reads as 5 thousand and as 50 thousand is not two of Cut-off accruals' amounts")
        no_dates = lambda source, sheet: {"sheet": sheet, "blocks": []}                  # noqa: E731
        with mock.patch("fdd_utils.agent.explore.stage_columns", no_dates):
            work.source.text_cache.clear()
            self.assertEqual(NQ.file_traces(work.source, "QoE", work.source.contracts["__QoE__"]), 0, "no date row and a name that says no period: the amount alone does not say which")
            item = next(i for i in NQ.research_record(work.source)["QoE"]["items"] if i["item"] == "Impairment of receivables")
            self.assertIn("no period", item["unfiled_why"]["Receivables!C6"])
        # AUDIT.md P0, 2026-12-18: under a tab called 2023 the row '*Tenant A' is about nothing of the item's and holds its FY2023 turned over; it was filed until then. The second review the
        # same day: a row whose name shares a word with the item's ('*Tenant A receivables') was filed as about the item, turned over or not. Only a row of the item's own name is filed on
        # one amount, with the item's sign.
        for label, first, why in (("*Tenant A", 40.0, "a sign turned over"), ("*Tenant A receivables", 40.0, "a sign turned over"), ("*Tenant A receivables", -40.0, "one amount"),
                                  ("Impairment of receivables", 40.0, "a sign turned over")):
            tab = copy.deepcopy(TRACE_DIGEST["sheets"]["Receivables"])
            tab["row_labels"], tab["cells"]["v"] = {"5": label}, [first, 5.0, 3.0]
            work.source.digest = {"sheets": {"2023": tab}}
            with mock.patch("fdd_utils.agent.explore.stage_columns", no_dates):
                work.source.text_cache.clear()
                self.assertEqual(NQ.file_traces(work.source, "QoE", work.source.contracts["__QoE__"]), 0, (label, first))
                item = next(i for i in NQ.research_record(work.source)["QoE"]["items"] if i["item"] == "Impairment of receivables")
                self.assertIn(why, item["unfiled_why"]["2023!C6"], (label, first))
        tab = copy.deepcopy(TRACE_DIGEST["sheets"]["Receivables"])
        tab["row_labels"], tab["cells"]["v"] = {"5": "Impairment of receivables"}, [-40.0, 5.0, 3.0]
        work.source.digest = {"sheets": {"2023": tab}}
        with mock.patch("fdd_utils.agent.explore.stage_columns", no_dates):
            work.source.text_cache.clear()
            self.assertEqual(NQ.file_traces(work.source, "QoE", work.source.contracts["__QoE__"]), 1)
            filed = [(f["period"], f["value"], f["where"], f["trace_basis"]) for f in work.source.contracts["__QoE__"].facts if f.get("trace")]
        self.assertEqual(filed, [("2023-12-31", -40000.0, "2023!C6", "same_name")], "a period tab gives the cell as the period its name says, which is the item's")

    def test_a_formula_that_reads_another_period_s_cell_keeps_both_ends_and_the_line_says_which(self):
        """docs/agentic-fdd/PLAN.md B, 2026-12-18: the item's FY2023 is `=-Receivables!D6`, the FY2024 column of that tab. The whole row was filed under each cell's own period and Python's line
        said 'FY2023为7,000元' beside an item whose FY2023 the formula takes from the FY2024 cell, which pairs the wrong periods. The cell the formula reads is filed under its own period with
        both ends and the sign kept (the item is its negative, not its absolute value), and the line says which period of the item it is."""
        import copy
        from test_bridge_contract import qoe_rows
        later = copy.deepcopy(TRACE_DIGEST)
        later["sheets"]["Receivables"]["cells"]["v"] = [7.0, 40.0, 3.0]
        rows = qoe_rows()
        rows[2].formulas = {"D": "=-Receivables!D6"}
        script = Script(lambda contract: [], nav_claims, look=LOOK)
        _result, work = self.run_book(script, agent=PYTHON, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()}, before=lambda w: setattr(w.source, "digest", later))
        traced = [f for f in work.source.contracts["__QoE__"].facts if f.get("trace")]
        self.assertEqual([(f["period"], f["value"], f["where"], f.get("trace_basis")) for f in traced], [("2024-12-31", 40000.0, "Receivables!D6", "formula")],
                         "the cell the formula reads, under the period its column has")
        link = traced[0]["trace_link"]
        self.assertEqual((link["item"], link["item_value"], link["source_period"], link["source_value"], link["sign"]), ("2023-12-31", -40000.0, "2024-12-31", 40000.0, "reversed"))
        # a formula's cell is the one source the line says the amount is taken from (the third review of 7490578, 2026-12-20, B.6); the line began '对应Receivables中的Tenant A' until then
        self.assertEqual(work.source.bridge_trace_text["QoE"]["Impairment of receivables"], "取自Receivables中的Tenant A（公式引用），FY2024为4万元（本项FY2023金额为该数的相反数）")
        item = next(i for i in NQ.research_record(work.source)["QoE"]["items"] if i["item"] == "Impairment of receivables")
        self.assertEqual(item["traced"][0]["link"]["sign"], "reversed", "the sidecar keeps both ends")

    def test_a_lead_is_a_source_only_in_the_period_the_item_has_the_amount_in_and_of_this_entity(self):
        """docs/agentic-fdd/PLAN.md B: the same amount is a lead, not a source. The row of another period, a tab named for another period, and a tab of another company are not filed and the
        sidecar says why; the same period of the same entity is (the positive case stays)."""
        import copy
        later = copy.deepcopy(TRACE_DIGEST)
        later["sheets"]["Receivables"]["cells"]["v"] = [7.0, 40.0, 3.0]                  # the item's FY2023 amount, in the FY2024 column
        _script, _result, work = self.run_traced(the_traced_row(), digest=later)
        self.assertEqual(NQ.traces_of(work.source, "__QoE__"), {}, "another period's cell is not the item's source")
        item = next(i for i in NQ.research_record(work.source)["QoE"]["items"] if i["item"] == "Impairment of receivables")
        self.assertIn("another period", item["unfiled_why"]["Receivables!D6"])
        self.assertNotIn("traced", item)
        self.assertNotEqual(item.get("status"), "traced")
        other = {"sheets": {"Receivables - Other Holdings": copy.deepcopy(TRACE_SERIES["sheets"]["Receivables"])}}            # a source, were it this entity's
        _script, _result, work = self.run_traced(the_traced_row(), digest=other)
        work.source.entity_name = "Target Co"
        work.source.text_cache.clear()
        self.assertEqual(NQ.file_traces(work.source, "QoE", work.source.contracts["__QoE__"]), 0, "a tab of another company is not where this entity's item comes from")
        item = next(i for i in NQ.research_record(work.source)["QoE"]["items"] if i["item"] == "Impairment of receivables")
        self.assertIn("another entity", next(iter(item["unfiled_why"].values())))
        _script, _result, work = self.run_traced(the_traced_row())
        self.assertEqual(list(NQ.traces_of(work.source, "__QoE__")), ["Impairment of receivables"], "the same period of the same entity is still filed")


class ATraceOnlyBelongsToItsItem(unittest.TestCase):
    """place_causes keeps the sentence that cites the cells traced for ONE item as that item's source line (apart from its reasons), whether it begins with the item's name or not, and never
    under another item or for a sentence that cites cells of two."""

    def contract_with_traces(self):
        from fdd_utils.ai import bridge_contract as BC
        b = bridge()
        contract = BC.build_bridge_contract(b, "QoE")
        last = max(int(f["ref"][1:]) for f in contract.facts)
        for n, item in enumerate(("Impairment of receivables", "Cut-off accruals"), 1):
            contract.facts.append({"id": f"t{n}", "ref": f"F{last + n}", "account": contract.account, "period": P24, "basis": "located_support", "role": "supporting", "line": "*Tenant A",
                                   "value": 1.0, "unit": "yuan", "sheet": "Receivables", "table": f"t{n}", "where": f"Receivables!C{n}", "trace": item})
        return contract, b, last

    def place(self, sentence, refs, sort="amount"):
        contract, b, _last = self.contract_with_traces()

        class Session:
            language, include_bridges, workspace = "Eng", True, None
            bridge_located = type("L", (), {"bridges": {"QoE": b}, "candidates": [], "ambiguous": {}})()
            workbook_path = ""
        session = Session()
        return NQ.place_causes(session, "QoE", [sentence], [sort], {sentence: []}, contract, skip=0, cites={sentence: refs}), session

    def test_the_sentence_is_the_source_line_of_the_item_its_cells_were_found_for_and_is_not_a_reason(self):
        _l, _b, last = self.contract_with_traces()
        (kept, _k, placed, sources), session = self.place("The amount is also written in the Receivables tab, row *Tenant A", [f"F{last + 1}"])
        self.assertEqual((placed, sources, kept), ({}, {}, []), "no reason was found: the item still lacks one")
        self.assertEqual(session.bridge_trace_text, {"QoE": {"Impairment of receivables": "The amount is also written in the Receivables tab, row Tenant A"}})
        self.assertEqual(session.bridge_traced, {"QoE": {"Impairment of receivables": "Receivables!C1"}})

    def test_the_source_line_has_no_star_before_a_name_and_a_small_amount_in_whole_yuan(self):
        """2026-12-17, the reviewer: the company's deck had 'x *Tenant A' and '-9,433.96元' in the source lines, though the brief asks for neither. Python does both after the verifier has
        passed the sentence; a figure of 万元 and one of 10,000 yuan or more are left as they are."""
        self.assertEqual(NQ.clean_trace("对应*Tenant A的款项，2024年为-9,433.96元，2025年为116.15元，2023年为12,345.67元，411.8万元，3*4"),
                         "对应Tenant A的款项，2024年为-9,434元，2025年为116元，2023年为12,345.67元，411.8万元，3*4")
        self.assertEqual(NQ.clean_trace("金额为1.0万元，12.0亿元，1.05万元"), "金额为1万元，12亿元，1.05万元", "a 万元 figure of one decimal that is 0 has none, as the rest of the page writes it")
        self.assertEqual(NQ.clean_trace("对应财务尽调费，2023年度为8.1万元，2024年度为-8.6万元，2025年1-7月为0万元"), "对应财务尽调费，2023年度为8.1万元，2024年度为-8.6万元", "a period that is nothing is left out, as the table's own line leaves it out")
        self.assertEqual(NQ.clean_trace("对应X，2025年为0元"), "对应X，2025年为0元", "but never the only figure")
        _l, _b, last = self.contract_with_traces()
        (_kept, _k, _placed, _s), session = self.place("Matches the *Tenant A balance, -9,433.96元 in 2024", [f"F{last + 1}"])
        self.assertEqual(session.bridge_trace_text["QoE"], {"Impairment of receivables": "Matches the Tenant A balance, -9,434元 in 2024"})

    def test_a_name_in_front_is_cut_and_cells_of_two_items_or_none_place_nothing(self):
        _l, _b, last = self.contract_with_traces()
        (_kept, _k, _placed, _s), session = self.place("Impairment of receivables: also written in the Receivables tab, row *Tenant A", [f"F{last + 1}"])
        self.assertEqual(session.bridge_trace_text["QoE"], {"Impairment of receivables": "also written in the Receivables tab, row Tenant A"})
        (kept, _k, _placed, _s), session = self.place("also written in two tabs", [f"F{last + 1}", f"F{last + 2}"])
        self.assertEqual((session.bridge_trace_text["QoE"], len(kept)), ({}, 1), "cells found for two items belong to neither")
        (kept, _k, _placed, _s), session = self.place("something else", [])
        self.assertEqual((session.bridge_trace_text["QoE"], len(kept)), ({}, 1))


class ASourceIsProvedCellByCell(unittest.TestCase):
    """AUDIT.md P0, 2026-12-18 (docs/agentic-fdd/review/regression_cases.py Sources), and its second review the same day: each rule of confirm_leads, plan_traces and file_traces with a
    case it refuses and one it still files. The page is
    test_bridge_contract's QoE in 千元 (Impairment of receivables -40, 10, 5; Cut-off accruals -50, 20, 5 over FY2023, FY2024, 10M2025); each tab of the digest has one row (row 6, C:E)
    whose three columns are the page's three periods (fake_stage_columns), unless a test says its tab has no date row."""

    ITEM, SECOND = "Impairment of receivables", "Cut-off accruals"
    NO_DATES = staticmethod(lambda source, sheet: {"sheet": sheet, "blocks": []})

    def setUp(self):
        patch = mock.patch("fdd_utils.agent.explore.stage_columns", fake_stage_columns)
        patch.start()
        self.addCleanup(patch.stop)

    @staticmethod
    def session(*tabs):
        """A session whose digest has one row per tab: (tab, the row's name, its three values)."""
        import copy
        from types import SimpleNamespace as NS
        from fdd_utils.ai.bridge_contract import build_bridge_contract
        sheets = {}
        for sheet, label, values in tabs:
            one = copy.deepcopy(TRACE_DIGEST["sheets"]["Receivables"])
            one["row_labels"] = {"5": label}
            one["cells"]["v"] = [float(v) for v in values]
            sheets[sheet] = one
        b = bridge()
        return NS(language="Chi", workspace=NS(config={}), source_version="v1", bridge_located=NS(bridges={"QoE": b}), text_cache={}, digest={"sheets": sheets},
                  contracts={"__QoE__": build_bridge_contract(b, "QoE")})

    def propose(self, session, where, item=None):
        return NQ.propose_source(session, "__QoE__", item or self.ITEM, where)

    @staticmethod
    def filed(session):
        """{ref: (item, tab, row, column, period, amount)} of the cells filed as a source."""
        return {f["ref"]: (f["trace"], f["sheet"], f["row"], f["column_index"], f["period"], f["value"]) for f in session.contracts["__QoE__"].facts if f.get("trace")}

    def line(self, s):
        """Python's source line of the item from what is filed (python_source_lines)."""
        NQ.python_source_lines(s, "QoE", s.contracts["__QoE__"], {})
        return ((getattr(s, "bridge_trace_text", None) or {}).get("QoE") or {}).get(self.ITEM, "")

    def test_the_cell_named_is_held_to_itself_and_not_to_the_rest_of_its_row(self):
        s = self.session(("Ledger", "Tenant A", [7, 40, 5]))
        out = self.propose(s, "Ledger!D6")
        self.assertFalse(out["ok"], "D6 is FY2024's 40, which is the item's FY2023: E6 being the item's 10M2025 says nothing for D6")
        self.assertIn("another period", out["why"])
        self.assertEqual(self.filed(s), {})
        out = self.propose(s, "Ledger!E6")
        self.assertFalse(out["ok"], "E6 is the item's 10M2025 amount with its sign, and the only one of its amounts on the row (the second review of 2026-12-18: one amount is a lead)")
        self.assertIn("one amount", out["why"])
        s = self.session(("Ledger", "Tenant A", [-40, 7, 5]))
        out = self.propose(s, "Ledger!D6")
        self.assertFalse(out["ok"], "D6 holds 7, which is none of the item's amounts, on a row whose C6 and E6 are")
        self.assertTrue(self.propose(s, "Ledger!E6")["ok"], "E6 and C6 are the item's 10M2025 and FY2023 amounts read one way")
        self.assertEqual(set(self.filed(s).values()), {(self.ITEM, "Ledger", 5, 2, "2023-12-31", -40000.0), (self.ITEM, "Ledger", 5, 4, "2025-10-31", 5000.0)},
                         "the cells that hold the amounts, never D6 between them")

    def test_a_word_in_common_with_the_item_files_nothing(self):
        """The second review of 2026-12-18 (P0): each row holds the item's FY2023 amount turned over and nothing else of it, and shares a word with it (impairment, receivable, or the tab's
        name). Each was filed with its whole row, by Python's own search and by the writer's choice, and Python's line said '对应Ledger中的Impairment of machinery，FY2023为4万元，FY2024为
        7,000元，10M2025为3,000元'. The words rank leads; they file nothing."""
        for tab, label in (("Ledger", "Impairment of machinery"), ("Ledger", "Trade receivables"), ("Receivables", "Office electricity"), ("Ledger", "Office electricity"),
                           ("Ledger", "Receivables impairment - Tenant A")):
            s = self.session((tab, label, [40, 7, 3]))
            self.assertEqual(NQ.file_traces(s, "QoE", s.contracts["__QoE__"]), 0, (tab, label))
            self.assertEqual(self.line(s), "", (tab, label))
            out = self.propose(s, f"{tab}!C6")
            self.assertFalse(out["ok"], (tab, label))
            self.assertIn("a sign turned over", out["why"], (tab, label))
            # not filed. Until the third review of 7490578 (2026-12-20) the proposal was also not kept; it is now, with the reading of the workbook, so that what is filed depends on
            # what was named and not on the order (P0-6: dropping it lost the record of a conflict)
            self.assertEqual(self.filed(s), {})
            self.assertEqual([p["where"] for p in s.bridge_proposed["__QoE__"]], [f"{tab}!C6"])

    def test_one_amount_in_its_own_period_is_a_lead_even_when_the_writer_names_it(self):
        """The second review (P0): the writer named D6 of a row about electricity, which holds the item's FY2024 amount with its sign in its own period, and it was filed and written on
        the slide as the item's source. One amount is a lead: the writer is told so and nothing is filed."""
        s = self.session(("Ledger", "Office electricity", [7, 10, 3]))
        out = self.propose(s, "Ledger!D6")
        self.assertFalse(out["ok"])
        self.assertIn("one amount", out["why"])
        # the proposal is kept since the third review of 7490578 (2026-12-20, P0-6), filed or not: see test_a_word_in_common_with_the_item_files_nothing. Stage 0 dropped the
        # assertion that it is kept (it had been `bridge_proposed == {}`), and none took its place; the third feedback of 2026-12-21 asked for it back
        self.assertEqual((self.filed(s), self.line(s)), ({}, ""))
        self.assertEqual([p["where"] for p in s.bridge_proposed["__QoE__"]], ["Ledger!D6"], "the cell the writer named is kept with the reading of the workbook, filed or not")

    def test_amounts_turned_over_in_two_periods_are_a_source_and_the_line_says_the_item_is_their_negative(self):
        s = self.session(("Ledger", "Office electricity", [40, -10, 3]))
        self.assertEqual(NQ.file_traces(s, "QoE", s.contracts["__QoE__"]), 1)
        self.assertEqual(set(self.filed(s).values()), {(self.ITEM, "Ledger", 5, 2, "2023-12-31", 40000.0), (self.ITEM, "Ledger", 5, 3, "2024-12-31", -10000.0)},
                         "as read, never made absolute, and not E6")
        facts = [f for f in s.contracts["__QoE__"].facts if f.get("trace")]
        self.assertEqual({(f["trace_basis"], f["trace_link"]["sign"], f["trace_link"]["source_period"] == f["trace_link"]["item"]) for f in facts}, {("series", "reversed", True)})
        # a series is said in its level's words since the third review of 7490578 (2026-12-20, B.6): the amounts agree, turned over; it was '对应…（本项金额为该数的相反数）'
        self.assertEqual(self.line(s), "与Ledger中的Office electricity同期金额互为相反数，FY2023为4万元，FY2024为-1万元")

    def test_a_row_called_by_the_item_s_name_is_its_source_on_one_amount_with_the_item_s_sign(self):
        s = self.session(("Ledger", "*Impairment of receivables", [-40, 7, 3]))
        self.assertEqual(NQ.file_traces(s, "QoE", s.contracts["__QoE__"]), 1)
        self.assertEqual(set(self.filed(s).values()), {(self.ITEM, "Ledger", 5, 2, "2023-12-31", -40000.0)}, "the cell, not its row")
        self.assertEqual({f["trace_basis"] for f in s.contracts["__QoE__"].facts if f.get("trace")}, {"same_name"})
        s = self.session(("Ledger", "Impairment of receivables", [40, 7, 3]))
        self.assertEqual(NQ.file_traces(s, "QoE", s.contracts["__QoE__"]), 0, "turned over, the name is not enough")

    def test_a_row_is_read_one_way_whatever_cell_is_named_first(self):
        """The second review (P0): a row was read in the scale that fitted the cell named first. In [-40, 1, 3] C6 is the item's FY2023 in 千元 and D6 its FY2024 in 万元: naming C6 then D6
        filed -40,000 / 1,000 / 3,000, and D6 then C6 -400,000 / 10,000 / 30,000. Neither reading gives two of its amounts, so neither order files anything; and a row that reads one
        way files the same cells whichever is named first."""
        both = {(self.ITEM, "Ledger", 5, 2, "2023-12-31", -40000.0), (self.ITEM, "Ledger", 5, 3, "2024-12-31", 10000.0)}
        for values, expected in (([-40, 1, 3], set()), ([-40, 10, 3], both)):
            got = []
            for order in (("Ledger!C6", "Ledger!D6"), ("Ledger!D6", "Ledger!C6")):
                s = self.session(("Ledger", "Tenant A", values))
                answers = [self.propose(s, where) for where in order]
                NQ.file_traces(s, "QoE", s.contracts["__QoE__"])
                got.append(set(self.filed(s).values()))
                cells = [(x[1], x[2], x[3]) for x in self.filed(s).values()]
                self.assertEqual(len(cells), len(set(cells)), "a cell is filed once, with one value")
                self.assertEqual([a["ok"] for a in answers], [bool(expected)] * 2, (values, order, answers))
                if not expected:
                    self.assertIn("no one reading", answers[-1]["why"])
            self.assertEqual(got[0], got[1], values)
            self.assertEqual(got[0], expected, values)

    def test_a_row_read_in_two_scales_for_two_items_is_filed_for_neither(self):
        """One row, one reading: C6:D6 read in 千元 are Impairment of receivables' FY2023 and FY2024, and E6 read in 万元 is Cut-off accruals' 10M2025 on a row of that name. Each would be
        filed alone; together they read the row two ways, so it is filed for neither, and both say why."""
        s = self.session(("Ledger", "Cut-off accruals", [-40, 10, 0.5]))
        self.assertEqual(NQ.file_traces(s, "QoE", s.contracts["__QoE__"]), 0)
        plan = NQ.plan_traces(s, "QoE", s.contracts["__QoE__"])
        for item in (self.ITEM, self.SECOND):
            self.assertEqual(plan[item]["filed"], [], item)
            self.assertTrue(any("read two ways" in w for w in plan[item]["why"].values()), plan[item]["why"])
        s = self.session(("Ledger", "Cut-off accruals", [-40, 10, 3]))
        self.assertEqual(NQ.file_traces(s, "QoE", s.contracts["__QoE__"]), 1, "read one way it is the first item's")

    def test_a_tab_that_says_no_period_gives_a_cell_none_by_the_amount_it_holds(self):
        """`_own_cell` (2026-12-18, the company's run) gave a cell of a tab with no date row the period of the one amount of the item it held; AUDIT.md P0 the same day: the amount choosing
        its own period proves nothing. A cell is read under its column's date or the period its tab's name says, and under nothing else."""
        s = self.session(("Ledger", "Impairment of receivables", [6, 7, 5]))
        with mock.patch("fdd_utils.agent.explore.stage_columns", self.NO_DATES):
            self.assertEqual(NQ.file_traces(s, "QoE", s.contracts["__QoE__"]), 0, "5 is the item's 10M2025 alone, and that says nothing of the cell's period")
            self.assertIn("no period", NQ.plan_traces(s, "QoE", s.contracts["__QoE__"])[self.ITEM]["why"]["Ledger!E6"])

    def test_a_formula_s_cell_with_no_date_files_nothing_of_its_row(self):
        """The second review (P0): `=-Ledger!C6`, where C is the one column of the row with no date. The formula proves C6 and its sign, not its period, and the dated cells beside it are
        not what it reads; D6 and E6 were filed as its source."""
        def dated_but_c(source, sheet):
            return {"sheet": sheet, "blocks": [{"stage_row": 0, "date_row": 0, "columns": [{"col": c, "stage": "Indicative adjusted", "period": p} for c, p in ((3, P24), (4, P25))]}]}
        s = self.session(("Ledger", "Tenant A", [40, 7, 3]))
        s.bridge_located.bridges["QoE"].rows[2].formulas = {"D": "=-Ledger!C6"}
        contract = s.contracts["__QoE__"]
        with mock.patch("fdd_utils.agent.explore.stage_columns", dated_but_c):
            NQ.file_traces(s, "QoE", contract)
            line = self.line(s)
            self.assertEqual((self.filed(s), line), ({}, ""))
            self.assertIn("no period", NQ.plan_traces(s, "QoE", contract)[self.ITEM]["why"]["Ledger!C6"])

    def test_python_s_own_search_files_a_row_about_nothing_of_the_item_s_only_on_two_of_its_amounts_with_their_signs(self):
        s = self.session(("Ledger", "Office electricity", [40, 10, 3]))           # FY2024's 10 with its sign; FY2023's 40 turned over
        self.assertEqual(NQ.file_traces(s, "QoE", s.contracts["__QoE__"]), 0)
        item = next(i for i in NQ.research_record(s)["QoE"]["items"] if i["item"] == self.ITEM)
        self.assertIn("no one reading", " ".join(item.get("unfiled_why", {}).values()), "40 is FY2023's turned over and 10 FY2024's with its sign: two readings, neither with two amounts")
        s = self.session(("Ledger", "Office electricity", [-40, 10, 3]))          # FY2023 and FY2024, each with its sign: no coincidence
        self.assertEqual(NQ.file_traces(s, "QoE", s.contracts["__QoE__"]), 1)
        self.assertTrue({(self.ITEM, "Ledger", 5, 2, "2023-12-31", -40000.0), (self.ITEM, "Ledger", 5, 3, "2024-12-31", 10000.0)} <= set(self.filed(s).values()))

    def test_a_tab_s_name_gives_a_period_only_when_its_window_is_the_page_s(self):
        for tab, files in (("FY2025", False), ("10M25", True)):
            s = self.session((tab, "Impairment of receivables", [6, 7, 5]))
            with mock.patch("fdd_utils.agent.explore.stage_columns", self.NO_DATES):
                out = self.propose(s, f"{tab}!E6")
            self.assertEqual(out["ok"], files, (tab, out.get("why")))
            if not files:
                self.assertIn("another period", out["why"], "twelve months of 2025 are not the page's ten")

    def formula(self, tab, cell, values):
        s = self.session((tab, "Impairment of receivables", values))
        s.bridge_located.bridges["QoE"].rows[2].formulas = {"D": f"=-'{tab}'!{cell}"}
        contract = s.contracts["__QoE__"]
        with mock.patch("fdd_utils.agent.explore.stage_columns", self.NO_DATES):
            NQ.file_traces(s, "QoE", contract)
            NQ.python_source_lines(s, "QoE", contract, {})
        return [f for f in contract.facts if f.get("trace") == self.ITEM], (getattr(s, "bridge_trace_text", {}) or {}).get("QoE", {}).get(self.ITEM, "")

    def test_a_formula_proves_its_cell_and_its_sign_and_only_its_tab_says_the_period(self):
        facts, line = self.formula("Receivables", "C6", [40, 7, 3])
        self.assertEqual(facts, [], "no date row and a name that names no period: the formula's own column is not the cell's period")
        self.assertNotIn("FY2023为4万元", line)
        facts, line = self.formula("FY2024", "C6", [40, 7, 3])
        self.assertEqual([(f["period"], f["value"], f["trace_basis"]) for f in facts], [("2024-12-31", 40000.0, "formula")], "the tab's name says FY2024")
        link = facts[0]["trace_link"]
        self.assertEqual((link["item"], link["item_value"], link["source_period"], link["sign"]), ("2023-12-31", -40000.0, "2024-12-31", "reversed"))
        self.assertNotIn("FY2023为4万元", line)
        self.assertIn("FY2024", line)

    def test_a_ref_keeps_its_cell_when_another_item_is_filed_and_a_proposal_answers_with_its_own_refs(self):
        """Each row holds two of an item's amounts (the second review of 2026-12-18: one amount is no source, and the rows this test named until then held one each). Python's search keeps
        the Receivables row for the first item (its words rank it above One and Three, which then only the writer names) and Two for the second."""
        s = self.session(("Receivables", "Impairment provision", [-40, 10, 3]), ("One", "Part A", [-40, 10, 3]), ("Two", "Part B", [-50, 20, 4]), ("Three", "Part C", [-40, 10, 3]))
        second = self.propose(s, "Two!D6", self.SECOND)
        self.assertTrue(second["ok"] and second["refs"])
        before = {r: self.filed(s)[r] for r in second["refs"]}
        first = self.propose(s, "One!D6")
        self.assertTrue(first["ok"])
        self.assertEqual({r: self.filed(s)[r] for r in second["refs"]}, before, "the item filed before it took none of its refs")
        self.assertEqual({self.filed(s)[r][1] for r in first["refs"]}, {"One"})
        third = self.propose(s, "Three!D6")
        self.assertTrue(third["ok"])
        self.assertEqual({self.filed(s)[r][1] for r in third["refs"]}, {"Three"}, "the proposal of One is not answered again")
        everything = self.filed(s)
        NQ.file_traces(s, "QoE", s.contracts["__QoE__"])
        self.assertEqual(self.filed(s), everything, "the contract built again: every ref, its cell")
        given = s.bridge_trace_refs["__QoE__"]["refs"]
        self.assertEqual(len(set(given.values())), len(given), "a number is given once")


class SourcesByLevelInAnyOrder(unittest.TestCase):
    """The third review of 7490578 (2026-12-20, P0-3 to P0-6 and the P1 of two formulas on one row): what is filed as an item's source, and how the page says it, depends on the
    cells and the formulas alone, never on the order or the batches the places were named in. The page is test_bridge_contract's QoE in 千元; each tab's row has the page's three
    periods in C:E (fake_stage_columns). A level for each source: `formula` (a formula of the item of a shape Python reads, =±Ref, =±Ref*k, =±Ref/k or references added and
    subtracted, that gives the item's amount from the cell), `series` (one row of one tab, two periods or more, one scale and one sign, amounts not all the same) and `same_name`
    (one amount with its sign on a row of the item's own name); anything else is a lead and stays off the page."""

    ITEM, SECOND = "Impairment of receivables", "Cut-off accruals"
    #: a formula in which Ledger!C6 (40, the item's FY2023 turned over) is written and contributes nothing, or not alone: none is the item's source (P0-3)
    FAMILY = ("=-40+0*Ledger!C6", "=-40+Ledger!C6-Ledger!C6", "=IF(Ledger!C6>0,-40,0)", "=-40*(Ledger!C6/Ledger!C6)", "=-SUM(Ledger!C6,0)+0",
              "=-Ledger!C6+Ledger!D6-Ledger!D6")

    def setUp(self):
        patch = mock.patch("fdd_utils.agent.explore.stage_columns", fake_stage_columns)
        patch.start()
        self.addCleanup(patch.stop)

    @staticmethod
    def tab(labels, cells):
        return {"cells": {"r": [r for r, _, _ in cells], "c": [k for _, k, _ in cells], "v": [float(v) for _, _, v in cells], "block": [0] * len(cells)},
                "row_labels": {str(r): t for r, t in labels.items()}, "col_labels": {}, "texts": []}

    @classmethod
    def one(cls, label, values, r=5):
        return cls.tab({r: label}, [(r, 2 + i, v) for i, v in enumerate(values)])

    @staticmethod
    def stating(tab, *markers):
        """The tab as the digest holds one that heads its numbers with a unit (`unit_markers`, found in its first rows). Only some units are found that way: CNY'000, 人民币千元, million,
        百万. A tab in 万元 or in yuan carries none, so a marker of either here is the test's own."""
        return dict(tab, unit_markers=list(markers))

    @staticmethod
    def session(sheets, rows=None, formulas=None):
        from types import SimpleNamespace as NS
        from fdd_utils.ai.bridge_contract import build_bridge_contract
        b = bridge(rows=rows) if rows is not None else bridge()
        for r in b.rows:
            if r.label in (formulas or {}):
                r.formulas = dict(formulas[r.label])
        return NS(language="Chi", workspace=NS(config={}), source_version="v1", bridge_located=NS(bridges={"QoE": b}), text_cache={}, digest={"sheets": sheets},
                  contracts={"__QoE__": build_bridge_contract(b, "QoE")})

    @staticmethod
    def filed(s):
        return {(f["trace"], f["sheet"], f["row"], f["column_index"], f["period"], f["value"], f["trace_basis"]) for f in s.contracts["__QoE__"].facts if f.get("trace")}

    @staticmethod
    def lines(s):
        NQ.file_traces(s, "QoE", s.contracts["__QoE__"])
        NQ.python_source_lines(s, "QoE", s.contracts["__QoE__"], {})
        return dict((getattr(s, "bridge_trace_text", None) or {}).get("QoE") or {})

    TWO = staticmethod(lambda: [row(4, "Reported EBITDA", (1000, 1200, 700)), row(5, "Illustrative accounting adjustments", (None, None, None), "header"),
                                row(6, "Impairment of receivables", (-40, 10, 5), note="1"), row(7, "Cut-off accruals", (-400, 100, 50), note="2"),
                                row(8, "Illustratively adjusted EBITDA", (560, 1310, 755), "subtotal")])
    FLAT = staticmethod(lambda: [row(4, "Reported EBITDA", (1000, 1200, 700)), row(5, "Illustrative accounting adjustments", (None, None, None), "header"),
                                 row(6, "Management fee normalisation", (-300, -300, -300), note="1"), row(7, "Illustratively adjusted EBITDA", (700, 900, 400), "subtotal")])

    def test_a_formula_in_which_the_cell_contributes_nothing_or_not_alone_is_no_source(self):
        """P0-3: the cell was filed and written on the page as the item's source whenever its text was in the formula. Only a formula of a shape Python reads, which gives the item's
        amount from the cell, makes it the source; any other is a lead, and here the row holds one amount of the item turned over, which files nothing."""
        for formula in self.FAMILY:
            s = self.session({"Ledger": self.one("Office electricity", [40, 7, 3])}, formulas={self.ITEM: {"D": formula}})
            self.assertEqual((self.lines(s).get(self.ITEM), self.filed(s)), (None, set()), formula)

    def test_a_formula_of_a_shape_python_reads_that_gives_the_amount_is_the_source_and_says_so(self):
        # a factor that is a unit (/1000 from yuan, *10 from 万元) turns the tab's own unit into the page's, so the tab says which: the two tabs that are not in the page's unit state theirs
        # (the third feedback on 126e613, 2026-12-21, T8: a tab that states a unit is read in it)
        in_yuan, in_wan = ("人民币元",), ("人民币万元",)
        for formula, values, value, marks in (("=-Ledger!C6", [40, 7, 3], 40000.0, ()), ("=-Ledger!C6/1000", [40000, 7, 3], 40000.0, in_yuan),
                                              ("=-Ledger!C6*10", [4, 7, 3], 40000.0, in_wan), ("=-Ledger!C6-Ledger!C7", [40, 7, 3], 40000.0, ()),
                                              ("=-1*Ledger!C6", [40, 7, 3], 40000.0, ())):
            s = self.session({"Ledger": self.stating(self.one("Office electricity", values), *marks)}, formulas={self.ITEM: {"D": formula}})
            line = self.lines(s).get(self.ITEM)
            self.assertEqual(self.filed(s), {(self.ITEM, "Ledger", 5, 2, "2023-12-31", value, "formula")}, formula)
            self.assertEqual(line, "取自Ledger中的Office electricity（公式引用），FY2023为4万元（本项金额为该数的相反数）", formula)
        for formula, values in (("=-Ledger!C6", [41, 7, 3]), ("=-Ledger!C6*0.25", [160, 7, 3]), ("=-Ledger!C6-Ledger!D6", [25, 15, 3]), ("=-(Ledger!C6)", [40, 7, 3])):
            s = self.session({"Ledger": self.one("Office electricity", values)}, formulas={self.ITEM: {"D": formula}})
            self.lines(s)
            self.assertEqual(self.filed(s), set(), f"{formula}: not the cell's amount ({values}), a factor that is no unit, two cells that add up to it, or a shape Python does not read")

    UNIT_ROW = "取自Ledger中的Office electricity（公式引用），FY2023为4万元（本项金额为该数的相反数）"

    def test_a_tab_that_states_its_unit_is_read_in_it_and_a_formula_that_contradicts_it_files_nothing(self):
        """The third feedback on 126e613 (2026-12-21, T8, reproduced before the change). The page is in 千元. The scale a formula's cell was filed in was the one its factor made of
        the page's unit, whatever the tab said of itself: =-Ledger!C6*10 over a tab headed 千元 filed 4 as 4万元, and a tab headed in millions, which the factor 1000 turns into
        the page's unit, was filed nowhere, as no scale of the three was a million. A tab that states a unit is read in it; a factor that is not the one from that unit to the page's
        files nothing."""
        def run(formula, values, *marks):
            s = self.session({"Ledger": self.stating(self.one("Office electricity", values), *marks)}, formulas={self.ITEM: {"D": formula}})
            line = self.lines(s).get(self.ITEM)                     # the lines are what files the sources: read them first
            return self.filed(s), line
        filed_in_wan = {(self.ITEM, "Ledger", 5, 2, "2023-12-31", 40000.0, "formula")}
        self.assertEqual(run("=-Ledger!C6*10", [4, 7, 3], "人民币千元"), (set(), None), "a tab in 千元 is not what *10 turns into the page's 千元")
        self.assertEqual(run("=-Ledger!C6/1000", [40000, 7, 3], "CNY'000"), (set(), None), "nor is it what /1000 turns it into")
        self.assertEqual(run("=-Ledger!C6*1000", [0.04, 0.007, 0.003], "million"), (filed_in_wan, self.UNIT_ROW), "a tab in millions, *1000 into the page's 千元")
        self.assertEqual(run("=-Ledger!C6*1000", [0.04, 0.007, 0.003], "人民币千元"), (set(), None), "the same factor over a tab in 千元")
        self.assertEqual(run("=-Ledger!C6", [40, 7, 3], "人民币千元"), (filed_in_wan, self.UNIT_ROW), "a tab in the page's unit, factor 1: as before")
        self.assertEqual(run("=-Ledger!C6", [40, 7, 3], "人民币千元", "million"), (filed_in_wan, self.UNIT_ROW), "two units stated: the factor says which of them")
        self.assertEqual(run("=-Ledger!C6", [0.04, 7, 3], "million"), (set(), None), "a tab in millions, factor 1, over a page in 千元")

    def test_a_cell_in_a_tab_that_states_its_unit_is_read_in_it_whoever_named_it(self):
        """The same for the cells a search, a proposal or a formula Python does not read gives: they were read in each of yuan, 千元 and 万元, so a tab headed 千元 whose cells hold
        -4 and 1 had them filed as the item's -40 and 10 (千元) in 万元, and a tab headed in millions had none."""
        def proposed(values, *marks):
            s = self.session({"Ledger": self.stating(self.one("Trade receivables", values), *marks)})
            answers = NQ.propose_sources(s, "__QoE__", [(self.ITEM, "Ledger!C6"), (self.ITEM, "Ledger!D6")])
            return [a["outcome"] for a in answers], {x[3] for x in self.filed(s) if x[0] == self.ITEM}
        self.assertEqual(proposed([-4, 1, 0.3]), (["filed", "filed"], {2, 3}), "a tab that states no unit: read in the one that fits, as before")
        self.assertEqual(proposed([-4, 1, 0.3], "人民币千元"), (["refused", "refused"], set()), "a tab in 千元 does not hold them in 万元")
        s = self.session({"Ledger": self.stating(self.one("Trade receivables", [-4, 1, 0.3]), "人民币千元")})
        said = NQ.propose_sources(s, "__QoE__", [(self.ITEM, "Ledger!C6")])[0]["text"]
        self.assertIn("千元", said, "the refusal says which unit the tab was read in")
        self.assertEqual(proposed([-40, 10, 3], "人民币千元"), (["filed", "filed"], {2, 3}), "and holds them as they are")
        self.assertEqual(proposed([-0.04, 0.01, 0.003], "million"), (["filed", "filed"], {2, 3}), "a tab in millions holds them in millions")

    @unittest.expectedFailure
    def test_a_tab_that_states_no_unit_and_a_formula_with_a_factor_files_nothing(self):
        """WAITING for the owner (the third feedback on 126e613, 2026-12-21, T8). A digest finds a unit only where the tab heads its numbers with CNY'000, 人民币千元, million or 百万: a tab in
        万元 or in yuan states none. Where it states none, the factor of a formula (*10, /1000) is the only thing that says what unit the cell is in, and Python takes it at its word, as it
        always has. The feedback's conservative reading is that a cell whose unit nothing but the formula's own factor gives is filed nowhere. Nothing is changed until the owner says
        which: this test is that reading, expected to fail, and the test above holds the two cases with the unit stated."""
        for formula, values in (("=-Ledger!C6*10", [4, 7, 3]), ("=-Ledger!C6/1000", [40000, 7, 3])):
            s = self.session({"Ledger": self.one("Office electricity", values)}, formulas={self.ITEM: {"D": formula}})
            self.lines(s)
            self.assertEqual(self.filed(s), set(), formula)

    def test_two_rows_of_one_name_are_never_one_series(self):
        """P0-4: two rows called Trade receivables in one tab, C6 the item's FY2023 and D7 its FY2024, were filed as one series. A series is one row."""
        sheets = {"Ledger": self.tab({5: "Trade receivables", 6: "Trade receivables"}, [(5, 2, -40), (5, 3, 7), (6, 2, 9), (6, 3, 10)])}
        s = self.session(sheets)
        self.assertEqual((self.lines(s).get(self.ITEM), self.filed(s)), (None, set()), "Python's own search")
        s = self.session(sheets)
        NQ.propose_sources(s, "__QoE__", [(self.ITEM, "Ledger!C6"), (self.ITEM, "Ledger!D7")])
        self.assertEqual((self.lines(s).get(self.ITEM), self.filed(s)), (None, set()), "the writer naming both")
        s = self.session({"Ledger": self.tab({5: "Trade receivables"}, [(5, 2, -40), (5, 3, 10)])})
        self.lines(s)
        self.assertEqual({x[2:5] for x in self.filed(s)}, {(5, 2, "2023-12-31"), (5, 3, "2024-12-31")}, "the same amounts on ONE row are")

    def test_what_is_filed_is_what_the_leads_left_after_a_row_read_two_ways_give_alone(self):
        """P0-5: S1's row reads in 千元 and in 万元 and was taken out after S2's FY2024 had been joined to it as a series; S2 alone gives nothing, and so must the two."""
        s = self.session({"S1": self.one("Trade receivables", [-40, 2, 0.5]), "S2": self.one("Trade receivables", [6, 10, 0.5])})
        self.assertEqual((self.lines(s).get(self.ITEM), {x for x in self.filed(s) if x[0] == self.ITEM}), (None, set()))
        self.assert_removal_is_recomputing(s)
        s = self.session({"Ledger": self.one("Cut-off accruals", [-40, 10, 0.5])})
        self.assert_removal_is_recomputing(s)

    def assert_removal_is_recomputing(self, s):
        """The plan equals confirm_leads run again on the leads that are left once every row read in two scales is taken out (the third review's 剔除一致)."""
        contract, bridge_ = s.contracts["__QoE__"], s.bridge_located.bridges["QoE"]
        plan = NQ.plan_traces(s, "QoE", contract)
        scales = {}
        for item, planned in plan.items():
            for x in NQ.confirm_leads(s, bridge_, contract, item, planned["leads"])[0]:
                scales.setdefault((x["sheet"], x["row"]), set()).add(float(x["scale"]))
        torn = {k for k, v in scales.items() if len(v) > 1}
        key = lambda xs: sorted((x["sheet"], x["cell"], float(x["scale"]), round(float(x["value"]), 2), x["basis"]) for x in xs)     # noqa: E731
        for item, planned in plan.items():
            left = [l for l in planned["leads"] if (l.get("sheet"), l.get("row")) not in torn]
            self.assertEqual(key(planned["filed"]), key(NQ.confirm_leads(s, bridge_, contract, item, left)[0]), item)

    def claimed_twice(self):
        """R!C6:D6 reads as the first item's FY2023 and FY2024 in 千元 and as the second's in 万元; each item's formula reads a cell of Calc."""
        return self.session({"R": self.one("Tenant A", [-40, 10, 3]), "Calc": self.tab({5: "Workings A", 6: "Workings B"}, [(5, 2, -40), (6, 2, -400)])}, rows=self.TWO(),
                            formulas={self.ITEM: {"D": "=Calc!C6"}, self.SECOND: {"D": "=Calc!C7"}})

    def test_a_cell_two_items_claim_in_two_scales_is_filed_for_neither_whatever_the_order(self):
        """P0-6: the item named first kept R!C6 and the page said -4万元 or -40万元 by the order. Each proposal is kept for this reading of the workbook, filed or not, so the
        conflict stays on record; both items keep their formula's cell."""
        outs = []
        for order in ((self.ITEM, self.SECOND), (self.SECOND, self.ITEM)):
            s = self.claimed_twice()
            for item in order:
                NQ.propose_source(s, "__QoE__", item, "R!C6")
            outs.append((self.filed(s), self.lines(s)))
            plan = NQ.plan_traces(s, "QoE", s.contracts["__QoE__"])
            for item in order:
                self.assertIn("read two ways", plan[item]["why"].get("R!C6", ""), (order, item))
            self.assertEqual(len(s.bridge_proposed["__QoE__"]), 2, "the proposal that was not filed is kept, with the reading of the workbook")
        self.assertEqual(outs[0], outs[1])
        self.assertEqual(outs[0][1], {self.ITEM: "取自Calc中的Workings A（公式引用），FY2023为-4万元", self.SECOND: "取自Calc中的Workings B（公式引用），FY2023为-40万元"})
        s = self.claimed_twice()
        answers = NQ.propose_sources(s, "__QoE__", [(self.SECOND, "R!C6"), (self.ITEM, "R!C6")])
        self.assertEqual([a["outcome"] for a in answers], ["not_a_source", "not_a_source"], "one reply's proposals are judged together")
        self.assertEqual((self.filed(s), self.lines(s)), outs[0])
        s.source_version = "v2"
        self.assertNotIn("R!C6", NQ.plan_traces(s, "QoE", s.contracts["__QoE__"])[self.ITEM]["why"], "another reading of the workbook starts without them")

    def test_a_reply_that_takes_back_what_an_earlier_one_filed_says_which_refs_are_gone(self):
        """The third feedback on 126e613 (2026-12-21, Finding 5.1, reproduced before the change). Reply 1 named R!C6 for one item and was answered 'cite F..'; reply 2 named it for the
        other, the row now read two ways, and neither item keeps it: the contract no longer held the refs of reply 1, and reply 2 said nothing of them. A writer that kept them cites a
        ref that is not there and learns it when the sentence is refused. The reply that rules says which refs it took back, in the order of the refs, whichever item came first; a reply
        that takes none back says nothing, and the next one does not say it again."""
        for first, second in ((self.ITEM, self.SECOND), (self.SECOND, self.ITEM)):
            s = self.claimed_twice()
            one = NQ.propose_sources(s, "__QoE__", [(first, "R!C6")])[0]
            self.assertEqual(one["outcome"], "filed", first)
            given = list(one["refs"])
            self.assertTrue(given)
            self.assertNotIn("withdrawn", one["text"], "nothing was taken back by the first")
            self.assertNotIn("withdrawn", one)
            two = NQ.propose_sources(s, "__QoE__", [(second, "R!C6")])[0]
            self.assertEqual(two["outcome"], "not_a_source", first)
            held = {f["ref"] for f in s.contracts["__QoE__"].facts}
            self.assertEqual(set(given) & held, set(), "the contract holds none of what reply 1 was told to cite")
            self.assertEqual(two["withdrawn"], given, "the refs reply 1 gave, in the order of their numbers")
            self.assertIn(f"{', '.join(given)} are withdrawn: do not cite them", two["text"])
            again = NQ.propose_sources(s, "__QoE__", [(first, "R!C6")])[0]
            self.assertNotIn("withdrawn", again, "they were taken back once; this ruling takes back nothing")
            self.assertNotIn("withdrawn", again["text"])
        s = self.claimed_twice()
        NQ.propose_sources(s, "__QoE__", [(self.ITEM, "R!C6")])
        two = NQ.propose_sources(s, "__QoE__", [(self.SECOND, "R!C6"), (self.ITEM, "Nowhere!A1")])
        self.assertEqual([a["outcome"] for a in two], ["not_a_source", "refused"])
        self.assertTrue(two[0]["withdrawn"] and two[0]["withdrawn"] == two[1]["withdrawn"], "every reply of the call carries what the call took back")
        s = self.claimed_twice()
        NQ.propose_sources(s, "__QoE__", [(self.ITEM, "R!C6")])
        refused = NQ.propose_sources(s, "__QoE__", [(self.SECOND, "Nowhere!A1")])[0]
        self.assertNotIn("withdrawn", refused, "a reply that names no cell rules nothing")

    def test_two_formulas_on_the_item_s_row_are_both_read_whatever_their_order(self):
        """P1: amount_leads kept one cell per row, so {D: =Ledger!C6, E: =Ledger!D6} gave FY2023 or FY2024 by the order of the formulas."""
        got = []
        for formulas in ({"D": "=Ledger!C6", "E": "=Ledger!D6"}, {"E": "=Ledger!D6", "D": "=Ledger!C6"}):
            s = self.session({"Ledger": self.one("Tenant A", [-40, 10, 3])}, formulas={self.ITEM: formulas})
            line = self.lines(s).get(self.ITEM)
            got.append((self.filed(s), line))
            self.assertEqual([x["cell"] for x in NQ.amount_leads(s, "QoE", self.ITEM)], ["C6", "D6"], formulas)
        self.assertEqual(got[0], got[1])
        self.assertEqual(got[0][1], "取自Ledger中的Tenant A（公式引用），FY2023为-4万元，FY2024为1万元")

    def test_an_item_of_the_same_amount_in_every_period_is_not_filed_on_amounts_that_are_all_the_same(self):
        """The third review (3.3): -300 in every period, matched in two periods of a row by chance (bank charges, a headcount read in 千元, days read in 万元) was written on the
        page as the item's source. Amounts that are all the same are a lead."""
        item = "Management fee normalisation"
        for t, label, values in (("Fees", "Bank charges", [-300, -300, -280]), ("Ledger", "Property management income", [-300, -300, 12])):
            s = self.session({t: self.one(label, values)}, rows=self.FLAT())
            self.assertEqual((self.lines(s).get(item), self.filed(s)), (None, set()), label)
        for t, label, values in (("HR", "Headcount", [300, 300, 310]), ("KPI", "Occupancy days", [30, 30, 31])):
            s = self.session({t: self.one(label, values)}, rows=self.FLAT())
            out = NQ.propose_source(s, "__QoE__", item, f"{t}!C6")
            self.assertEqual((out["outcome"], self.lines(s).get(item), self.filed(s)), ("not_a_source", None, set()), label)

    def test_each_level_has_its_own_words_and_only_a_formula_says_taken_from(self):
        series = self.session({"Ledger": self.one("Office electricity", [40, -10, 3])})
        named = self.session({"Ledger": self.one("*Impairment of receivables", [-40, 7, 3])})
        self.assertEqual(self.lines(series)[self.ITEM], "与Ledger中的Office electricity同期金额互为相反数，FY2023为4万元，FY2024为-1万元")
        self.assertEqual(self.lines(named)[self.ITEM], "与Ledger中的同名项目同额，FY2023为-4万元")
        series = self.session({"Ledger": self.one("Tenant A", [-40, 10, 3])})
        series.language = "Eng"
        self.assertEqual(self.lines(series)[self.ITEM], "Same-period amounts agree with Tenant A in Ledger: FY2023: RMB -40,000; FY2024: RMB 10,000")

    def proposals(self):
        """Four places named for two items whose formulas read Calc: R's row is the first item's in 千元 and the second's in 万元, Q's the first item's FY2023 and 10M2025, and P's
        the second's FY2023 and FY2024 in 千元."""
        s = self.claimed_twice()
        s.digest["sheets"].update({"Q": self.one("Tenant C", [-40, 3, 5]), "P": self.one("Tenant B", [-400, 100, 7])})
        return s, [(self.ITEM, "R!C6"), (self.SECOND, "R!D6"), (self.SECOND, "P!C6"), (self.ITEM, "Q!E6")]

    def test_the_order_and_the_batches_of_the_proposals_change_nothing(self):
        """The third review's 次序不變 and 分批不變: every order of four proposals, one at a time, in one batch and in two give the same cells and the same lines."""
        import itertools
        outs = set()
        s, places = self.proposals()
        for order in itertools.permutations(places):
            s, _ = self.proposals()
            for item, where in order:
                NQ.propose_source(s, "__QoE__", item, where)
            outs.add((frozenset(self.filed(s)), tuple(sorted(self.lines(s).items()))))
        s, _ = self.proposals()
        NQ.propose_sources(s, "__QoE__", places)
        outs.add((frozenset(self.filed(s)), tuple(sorted(self.lines(s).items()))))
        s, _ = self.proposals()
        NQ.propose_sources(s, "__QoE__", places[2:])
        NQ.propose_sources(s, "__QoE__", places[:2])
        outs.add((frozenset(self.filed(s)), tuple(sorted(self.lines(s).items()))))
        self.assertEqual(len(outs), 1, outs)
        filed = {x[:2] + (x[6],) for x in next(iter(outs))[0]}
        self.assertEqual(filed, {(self.ITEM, "Calc", "formula"), (self.SECOND, "Calc", "formula"), (self.ITEM, "Q", "series"), (self.SECOND, "P", "series")},
                         "R is read two ways and filed for neither; Q and P are")
        self.assert_removal_is_recomputing(s)


if __name__ == "__main__":
    unittest.main()
