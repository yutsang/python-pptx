"""The agent writes the QoE and NAV pages (2026-12-14, agent.nav_qoe, phases 2b to 4): a scripted writer, no model, the real verifier, the real exporter.

    python ad-hoc/workbench/test_nav_qoe_write.py

What this holds, through run_book on a two-account book with the tick box on and the flag on:
  * the two bridge tables are accounts of their own (`__QoE__`, `__NAV__`) the writer is asked about with the table as evidence, and nothing else is asked of it;
  * only a sentence the verifier passed reaches the page; a wrong figure, a movement across columns of different length and a reason nothing supports are
    left out and the delivery says so, the last of them as what the databook does not have (BRIDGE_CONTEXT_NEEDED);
  * a line of guidance a script passes for a page is a note a sentence may cite, and with it the same reason passes and the delivery says it rests on
    the person's word (the app has no box for it since 2026-12-14);
  * a table that is blocked (no unit, a header that is no period) is drawn and not written about, and the reason is in the delivery;
  * the bridge accounts are no account of the statements: not in the finished list, not marked, not in the overview, not in the deck's own export, not in
    the entity's accounts; the ceilings count them;
  * with the tick off or the flag off the writer is never asked, no contract is added and the deck is the file it always was.

What it cannot show: what a model writes against these tables, or how the pages look in real PowerPoint.
"""
from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from pptx import Presentation  # noqa: E402

from fdd_utils.agent import book as BK  # noqa: E402
from fdd_utils.agent import nav_qoe as NQ  # noqa: E402
from fdd_utils.workbook import bridges as B  # noqa: E402
from test_agent_workflow import writer_view  # noqa: E402
from test_book import finishes_one_account, two_account_work  # noqa: E402
from test_bridge_contract import bridge, derived_ref, qoe_rows, ref_of, row  # noqa: E402
from test_nav_qoe_pages import texts_of  # noqa: E402

P23, P24, P25 = "2023-12-31", "2024-12-31", "2025-10-31"
CAUSE = "该调整系管理层预计相关应收款无法收回所致"
REMARK = "管理层预计相关应收款无法收回，因客户在2024年进入破产程序。"


def nav_bridge():
    rows = [row(4, "Management net assets", (8000,)), row(5, "Adjustments", (None,), "header"), row(6, "Write-down of equipment", (-300,)),
            row(8, "Adjusted net assets", (7700,), "subtotal")]
    return bridge("NAV", rows=rows, periods={"D": "2025-10-31"})


class Script:
    """The writer: ordinary accounts as test_book writes them; the bridge accounts as `plan` says. Records every account it was asked about."""

    def __init__(self, qoe_plan, nav_plan=None, look=None, looks=1):
        self.qoe_plan, self.nav_plan, self.asked, self.views = qoe_plan, nav_plan, [], {}
        self.work = None
        #: every prompt a page's writer was sent, by account; `look` is the reply the QoE writer gives first (a request for lookups, agent.nav_qoe_research)
        self.users, self.look, self.looks = {}, look, looks

    def __call__(self, system, user, n):
        view = writer_view(user)
        account = view["account"]
        self.asked.append(account)
        self.views[account] = view
        self.users.setdefault(account, []).append(user)
        if account == "__QoE__" and self.look is not None and len(self.users[account]) <= self.looks:
            return self.look
        if account not in ("__QoE__", "__NAV__"):
            return finishes_one_account(system, user, n)
        contract = self.work.source.contracts[account]
        plan = self.qoe_plan if account == "__QoE__" else self.nav_plan
        claims = plan(contract) if plan else []
        if "REJECTED" in user:                          # the repair round: the same sentences again (what the verifier refused stays refused)
            return {"fix": [], "add": [], "draft": {"claims": claims, "unresolved": []}}
        return {"draft": {"claims": claims, "unresolved": []}}


def qoe_claims(contract, with_cause=False, remark_ref=""):
    total24 = ref_of(contract, P24, "TOTAL")
    claims = [
        {"kind": "amount", "periods": [P24], "cites": [total24], "text": "2024年度正常化EBITDA为123.0万元"},
        {"kind": "movement", "periods": [P23, P24], "cites": [ref_of(contract, P23, "TOTAL"), total24, derived_ref(contract, "movement", P24)],
         "text": "正常化EBITDA由2023年度的88.5万元增至2024年度的123.0万元"},
        {"kind": "amount", "periods": [P24], "cites": [ref_of(contract, P24, "Reported EBITDA")], "text": "2024年度报告EBITDA为130.0万元"},           # a wrong figure
    ]
    if with_cause:
        cause = {"kind": "cause", "periods": [P24], "cites": [ref_of(contract, P24, "Impairment of receivables")], "text": CAUSE}
        if remark_ref:
            cause["cause_cites"] = [remark_ref]
        claims.append(cause)
    return claims


#: the pages as they were written until 2026-12-16: the writer's three sentences under the title. agent.nav_qoe_band is "python" by default now (the band from the table), and a test of what
#: the writer's sentences go through (the verifier, the repeat rule, the causes) pins the old path the way test_workspace.PLAIN_AGENT does for the four flags.
MODEL_BAND = {"nav_qoe": True, "nav_qoe_band": "model"}


def nav_claims(contract):
    return [{"kind": "amount", "periods": [P25], "cites": [ref_of(contract, P25, "TOTAL")], "text": "2025年10月31日调整后的净资产为770.0万元"}]


class Run(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="nqw_")

    def run_book(self, script, *, tick=True, flag=True, bridges=None, guidance=None, agent=None, before=None, **kwargs):
        config = {"agent": dict(MODEL_BAND, nav_qoe=bool(flag), **(agent or {}))}
        work = two_account_work(script, config=config)
        script.work = work
        if before is not None:                                          # what a test puts on the session before the book is written (a digest, say)
            before(work)
        work.source.include_bridges = tick
        work.source.bridge_located = B.Located(bridges={"QoE": bridge(), "NAV": nav_bridge()} if bridges is None else bridges)
        out = os.path.join(self.dir, f"deck_{len(os.listdir(self.dir))}.pptx")
        result = BK.run_book(work, work.entity_accounts(), overview=False, deck=True, issues_dir=None, out_path=out, guidance=guidance, **kwargs)
        return result, work

    def pages(self, result):
        slides = list(Presentation(result.deck_path).slides)
        return [texts_of(s) for s in slides]

    @staticmethod
    def qoe_text(slides):
        """The commentary of the QoE page: every slide that carries its title (a commentary that does not fit one page goes on to a second, titled (2/2))."""
        return "\n".join(t.get("textMainBullets", "") for t in slides if t.get("projTitle", "").startswith(("盈利质量", "Quality of Earnings")))

    @staticmethod
    def qoe_all(slides):
        """The band and the box of the QoE page: a sentence that is the third passed is in the band (the scripted writer used to repeat its claims, which put it in the box)."""
        return "\n".join(t.get("coSummaryShape", "") + "\n" + t.get("textMainBullets", "") for t in slides if t.get("projTitle", "").startswith(("盈利质量", "Quality of Earnings")))

    def codes(self, result):
        return sorted(f["code"] for f in result.delivery["findings"] if f["code"].startswith("BRIDGE_"))


@unittest.skipUnless((ROOT / "fdd_utils" / "template.pptx").exists(), "the real template is not in the repo; the deck is exported with it")
class ThePythonBand(Run):
    """agent.nav_qoe_band (2026-12-16, "python" unless "model"): the three sentences under a title come from the table, and the model is asked about a page only when a person's remark
    for it is given."""

    def test_without_a_remark_a_page_with_an_item_that_has_no_reason_is_asked_for_the_reasons_alone_and_the_band_is_the_tables(self):
        """2026-12-17, the owner's check of 671dddc: the reason was in AR!A9 and the default mode made 0 lookups, because the pages were asked about only with a remark or with
        agent.nav_qoe_band model. A page with an item that has no reason beside it is asked now, for the reasons alone; the band is still the table's. (The old acceptance condition
        here was "without a remark the pages are not asked": it is replaced by this one.)"""
        script = Script(lambda c: qoe_claims(c, with_cause=True), nav_claims)
        result, work = self.run_book(script, agent={"nav_qoe_band": "python"})
        self.assertIn("__QoE__", script.asked, "the QoE has an item (Impairment of receivables) with no reason")
        self.assertNotIn("__NAV__", script.asked, "the NAV's table has no item with a note number, so nothing is missing")
        first = script.users["__QoE__"][0]
        self.assertIn("页面顶部的摘要句和各项目的金额都由页面自己写", first, "the writer is asked for the reasons alone")
        self.assertNotIn("第一句写最后的合计", first, "and not for the three sentences of the band")
        qoe = self.qoe_all(self.pages(result))
        self.assertIn("下表列示了目标公司经", qoe)
        self.assertIn("示意性会计调整包括Impairment of receivables以及Cut-off accruals", qoe)
        self.assertIn("BRIDGE_BAND_PYTHON", self.codes(result))
        self.assertNotIn("BRIDGE_NOT_WRITTEN", self.codes(result), "a page with no draft is not a page with nothing to say")

    def test_a_page_whose_items_all_have_a_reason_is_not_asked(self):
        rows = qoe_rows()
        for r in rows:
            if r.note or r.label == "Tax exposure not provided":       # the items of the page: the numbered ones, and what is listed under the other considerations
                r.remark = "Management says so."
        script = Script(lambda c: qoe_claims(c), nav_claims)
        self.run_book(script, agent={"nav_qoe_band": "python"}, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()})
        self.assertNotIn("__QoE__", script.asked)

    def test_with_the_research_switch_off_the_python_pages_are_asked_only_for_a_remark(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        self.run_book(script, agent={"nav_qoe_band": "python", "nav_qoe_research": False})
        self.assertNotIn("__QoE__", script.asked)
        self.assertNotIn("__NAV__", script.asked)

    def test_the_model_is_the_old_path_with_model(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        result, _ = self.run_book(script, agent={"nav_qoe_band": "model"})
        self.assertIn("__QoE__", script.asked)
        self.assertIn("__NAV__", script.asked)
        self.assertNotIn("BRIDGE_BAND_PYTHON", self.codes(result))
        self.assertNotIn("下表列示了目标公司经", self.qoe_all(self.pages(result)))

    def remark_plan(self, item=True):
        def plan(contract):
            note = next((n for n in contract.notes if n["kind"] == "person_remark"), None)
            claims = qoe_claims(contract, with_cause=True, remark_ref=note["ref"] if note else "")
            if item:                                                   # what the brief asks for: the sentence begins with the item's name
                claims[-1]["text"] = "Impairment of receivables：" + CAUSE
            return claims
        return plan

    def test_a_remark_asks_the_writer_about_that_page_only_and_its_band_sentences_are_not_on_the_page(self):
        script = Script(self.remark_plan(), nav_claims)
        result, _ = self.run_book(script, agent={"nav_qoe_band": "python"}, guidance={"__QoE__": REMARK})
        self.assertIn("__QoE__", script.asked)
        self.assertNotIn("__NAV__", script.asked)
        qoe = self.qoe_all(self.pages(result))
        self.assertIn("下表列示了目标公司经", qoe, "the band is the table's")
        self.assertNotIn("由2023年度的88.5万元增至2024年度的123万元", qoe, "the writer's own second sentence is not the band any more")
        self.assertIn("1. Impairment of receivables：" + CAUSE, qoe, "the reason that rests on the person's remark is under its item")

    def test_a_reason_that_names_no_item_is_not_a_free_paragraph_of_the_box_even_when_it_rests_on_the_remark(self):
        """2026-12-17 (the company's NAV): the right column holds what hangs on an item with evidence, and nothing else. Before, whatever the writer gave that no item took followed the band."""
        script = Script(self.remark_plan(item=False), nav_claims)
        result, _ = self.run_book(script, agent={"nav_qoe_band": "python"}, guidance={"__QoE__": REMARK})
        qoe = self.qoe_all(self.pages(result))
        self.assertNotIn("无法收回", qoe)
        self.assertIn("BRIDGE_SENTENCES_NOT_ATTACHED", self.codes(result), "and the delivery says what was left out")

    def test_the_default_is_python(self):
        from fdd_utils.agent import flag
        self.assertEqual(flag.nav_qoe_band({}), "python")
        self.assertEqual(flag.nav_qoe_band({"agent": {"nav_qoe_band": ""}}), "python")
        self.assertEqual(flag.nav_qoe_band({"agent": {"nav_qoe_band": "Model"}}), "model")
        self.assertEqual(flag.nav_qoe_band({"agent": {"nav_qoe_band": "anything else"}}), "python")


@unittest.skipUnless((ROOT / "fdd_utils" / "template.pptx").exists(), "the real template is not in the repo; the deck is exported with it")
class Written(Run):
    def test_only_the_sentences_the_verifier_passed_are_on_the_pages_and_the_rest_is_listed(self):
        script = Script(lambda c: qoe_claims(c, with_cause=True), nav_claims)
        result, work = self.run_book(script)
        self.assertEqual(sorted(set(script.asked)), sorted(["__NAV__", "__QoE__"] + work.entity_accounts()))
        pages = self.pages(result)
        qoe, nav = pages[-2], pages[-1]
        self.assertIn("123万元", qoe["coSummaryShape"] + qoe["textMainBullets"], "the first three sentences are the band, the rest the box (and a repeat of them is no longer in it)")
        self.assertIn("88.5万元", qoe["coSummaryShape"] + qoe["textMainBullets"])
        self.assertNotIn("130.0", qoe["textMainBullets"], "the wrong figure never reaches the page")
        self.assertNotIn("破产", qoe["textMainBullets"])
        self.assertNotIn(CAUSE[:6], qoe["textMainBullets"], "a reason nothing supports is not on the page")
        self.assertIn("770万元", nav["coSummaryShape"] + nav["textMainBullets"], "the NAV sentence is the band when it is the only one")
        codes = set(self.codes(result))
        self.assertIn("BRIDGE_CONTEXT_NEEDED", codes)
        self.assertIn("BRIDGE_SENTENCES_LEFT_OUT", codes)
        self.assertNotIn("BRIDGE_COMMENTARY_PENDING", codes, "both pages have sentences")
        left = next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_SENTENCES_LEFT_OUT")
        self.assertIn("AMOUNT_UNMATCHED", left["message"])
        needed = next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_CONTEXT_NEEDED")
        self.assertIn("supports, so they are left out of the page", needed["message"])
        self.assertNotIn("remark box", needed["message"], "the app has no remark box any more: the message must not send the reader to one")

    def test_a_sentence_after_the_third_that_says_only_what_the_schedule_says_is_not_put_above_it_and_the_delivery_says_so(self):
        """2026-12-16, a company run: the writer wrote a fourth sentence (the tax exposure of each period) and the page had it above the schedule, whose seventh item says the same
        figures. The first three sentences are the band; one after them whose figures are all in the band or the schedule is left out and listed."""
        repeat = "2024年度应收账款减值调整为1.0万元"

        def plan(contract):
            return [{"kind": "amount", "periods": [P24], "cites": [ref_of(contract, P24, "TOTAL")], "text": "2024年度正常化EBITDA为123.0万元"},
                    {"kind": "amount", "periods": [P23], "cites": [ref_of(contract, P23, "TOTAL")], "text": "2023年度正常化EBITDA为88.5万元"},
                    {"kind": "movement", "periods": [P23, P24], "cites": [ref_of(contract, P23, "TOTAL"), ref_of(contract, P24, "TOTAL"), derived_ref(contract, "movement", P24)],
                     "text": "正常化EBITDA由2023年度的88.5万元增至2024年度的123.0万元"},
                    {"kind": "amount", "periods": [P24], "cites": [ref_of(contract, P24, "Impairment of receivables")], "text": repeat}]
        result, work = self.run_book(Script(plan, nav_claims))
        qoe = self.qoe_text(self.pages(result))
        self.assertNotIn(repeat, qoe, "it is the schedule's seventh item said again")
        self.assertIn("1. Impairment of receivables", qoe, "the item itself is on the page, from its own cells")
        self.assertIn("BRIDGE_SENTENCES_REPEAT_PAGE", self.codes(result))
        said = next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_SENTENCES_REPEAT_PAGE")
        self.assertIn("2024年度应收账款减值调整为1万元", said["message"], "the page writes its amounts without a .0 (the team writes 1万元)")
        self.assertEqual(said["severity"], "info")

    # -- agent.nav_qoe_research (2026-12-16): the writer of a page may look in the databook for the reason of an item --------------------------------------------------

    @staticmethod
    def band_then(extra):
        """The three sentences of the band, then `extra(contract)`: a sentence after the band is what the page may place under an item."""
        def plan(contract):
            return [{"kind": "amount", "periods": [P24], "cites": [ref_of(contract, P24, "TOTAL")], "text": "2024年度正常化EBITDA为123.0万元"},
                    {"kind": "amount", "periods": [P23], "cites": [ref_of(contract, P23, "TOTAL")], "text": "2023年度正常化EBITDA为88.5万元"},
                    {"kind": "movement", "periods": [P23, P24], "cites": [ref_of(contract, P23, "TOTAL"), ref_of(contract, P24, "TOTAL"), derived_ref(contract, "movement", P24)],
                     "text": "正常化EBITDA由2023年度的88.5万元增至2024年度的123.0万元"}] + extra(contract)
        return plan

    LOOK = {"look": [{"tool": "search_notes", "args": {"query": "免租期"}}]}
    FOUND = "应收甲公司的租金因装修免租期延迟收取"

    def found_cause(self, text):
        def extra(contract):
            note = next(n for n in contract.notes if n["kind"] == "searched_remark")
            return [{"kind": "cause", "periods": [P24], "cites": [ref_of(contract, P24, "Impairment of receivables")], "cause_cites": [note["ref"]], "text": text}]
        return extra

    def test_the_writer_of_a_page_is_told_which_items_have_no_reason_and_may_look_and_the_writer_of_an_account_is_not(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        self.run_book(script)
        first = script.users["__QoE__"][0]
        self.assertIn("NOT IN EVIDENCE", first)
        self.assertIn("Impairment of receivables", first, "each item with no reason is a line of the gaps")
        self.assertIn('"look"', first)
        self.assertIn("then ask search_notes", first, "the hands of a page only show where to look")
        self.assertNotIn('"tool": "bind"', first, "a page has no Financials line to bind a range to")
        self.assertIn("databook里查找", first, "the brief says the writer may look, and how a reason is written")
        for account, users in script.users.items():
            if account not in ("__QoE__", "__NAV__"):
                self.assertTrue(users)
                for user in users:
                    self.assertNotIn('"look"', user, "an account is written as before: agent.research is off")
                    self.assertNotIn("NOT IN EVIDENCE", user)

    def test_with_the_switch_off_the_page_is_asked_what_it_was_asked(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        self.run_book(script, agent={"nav_qoe_research": False})
        for user in script.users["__QoE__"] + script.users["__NAV__"]:
            self.assertNotIn('"look"', user)
            self.assertNotIn("NOT IN EVIDENCE", user)
            self.assertNotIn("databook里查找", user)
        self.assertNotIn("BRIDGE_CAUSES_NOT_FOUND", self.codes(self.run_book(Script(self.band_then(lambda c: []), nav_claims), agent={"nav_qoe_research": False})[0]))

    def test_a_reason_the_writer_found_in_the_databook_is_written_under_its_item_and_the_delivery_says_which_cell(self):
        reason = f"Impairment of receivables：{self.FOUND}"
        script = Script(self.band_then(self.found_cause(reason)), nav_claims, look=self.LOOK)
        result, work = self.run_book(script)
        self.assertGreaterEqual(len(script.users["__QoE__"]), 2, "one request for a lookup, then the draft (and the repair rounds the fixture's own notes ask for)")
        self.assertIn(self.FOUND, script.users["__QoE__"][1], "what the lookup found is in the next prompt")
        qoe = self.qoe_text(self.pages(result))
        self.assertEqual(qoe.count(self.FOUND), 1, "once, under the item, and not again in the box above the schedule")
        line = next(l for l in qoe.splitlines() if self.FOUND in l)
        self.assertIn("1. Impairment of receivables", line, "it is the item's own paragraph")
        found = next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_CAUSES_FOUND")
        self.assertIn("Impairment of receivables (AR!A9)", found["message"])
        self.assertEqual(found["severity"], "info")
        bare = next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_CAUSES_NOT_FOUND")
        self.assertNotIn("Impairment of receivables", bare["message"], "an item that has its reason is not listed as one without")

    def test_a_writer_that_keeps_asking_to_look_is_told_once_to_write_and_the_band_is_not_lost(self):
        """A page's three sentences come from its table. A writer that asked for lookups in every reply (the cap is two plus the rounds, so the sixth reply with no draft) used to stop the page on STOP_SOURCE_GAP and
        the page had no band at all; now it is told once that no lookups are left, and the page is written when it then does."""
        script = Script(self.band_then(lambda c: []), nav_claims, look=self.LOOK, looks=6)
        result, _ = self.run_book(script)
        self.assertIn("123万元", self.qoe_all(self.pages(result)), "the band is on the page")
        self.assertTrue(any("no more lookups" in u for u in script.users["__QoE__"]), "the writer was told")
        self.assertNotIn("BRIDGE_NOT_WRITTEN", self.codes(result))
        stubborn = Script(self.band_then(lambda c: []), nav_claims, look=self.LOOK, looks=99)
        result, _ = self.run_book(stubborn)
        self.assertIn("BRIDGE_NOT_WRITTEN", self.codes(result), "a writer that never writes still ends the page, as before")

    def test_a_reason_that_begins_with_no_item_name_stays_in_the_box_and_places_nothing(self):
        script = Script(self.band_then(self.found_cause(f"该调整系{self.FOUND}")), nav_claims, look=self.LOOK)
        result, _ = self.run_book(script)
        qoe = self.qoe_text(self.pages(result))
        self.assertEqual(qoe.count(self.FOUND), 1)
        line = next(l for l in qoe.splitlines() if self.FOUND in l)
        self.assertNotIn("Impairment of receivables", line)
        self.assertNotIn("BRIDGE_CAUSES_FOUND", self.codes(result))
        self.assertIn("BRIDGE_CAUSES_NOT_FOUND", self.codes(result), "no item has a reason, and the delivery says so")

    def test_a_reason_nothing_supports_is_not_placed_under_an_item(self):
        """A sentence that begins with an item's name but cites no note of the evidence is a reason nothing supports: left out as ever, not written under the item."""
        script = Script(self.band_then(lambda c: [{"kind": "cause", "periods": [P24], "cites": [ref_of(c, P24, "Impairment of receivables")],
                                                  "text": "Impairment of receivables：客户破产所致"}]), nav_claims)
        result, _ = self.run_book(script)
        self.assertNotIn("破产", self.qoe_text(self.pages(result)))
        self.assertIn("BRIDGE_CONTEXT_NEEDED", self.codes(result))

    def test_a_reason_resting_on_a_note_with_no_cell_is_not_placed_under_an_item(self):
        """The run of 2026-12-16 on the real QoE wrote a reason under '潜在税务风险' that rested on the page's own table read back (a note with its sheet and no address, 'QoE!None').
        A reason goes under an item only when a cell can be named or the person said it."""
        def extra(contract):
            note = next(n for n in contract.notes if n["kind"] == "other_consideration")
            self.assertFalse(note.get("address"), "the fixture's own note has a row and no address")
            return [{"kind": "cause", "periods": [P24], "cites": [ref_of(contract, P24, "Impairment of receivables")], "cause_cites": [note["ref"]],
                     "text": "Impairment of receivables：Tax exposure not provided"}]
        result, _ = self.run_book(Script(self.band_then(extra), nav_claims, look=self.LOOK))
        self.assertNotIn("BRIDGE_CAUSES_FOUND", self.codes(result))
        self.assertNotIn("Tax exposure not provided", "\n".join(l for l in self.qoe_text(self.pages(result)).splitlines() if l.startswith("1. ")))

    def test_an_item_that_has_the_databooks_own_remark_is_not_given_a_second_reason(self):
        rows = qoe_rows()
        next(r for r in rows if r.label == "Impairment of receivables").remark = "Management expects the receivable to be recovered in full."
        script = Script(self.band_then(self.found_cause(f"Impairment of receivables：{self.FOUND}")), nav_claims, look=self.LOOK)
        result, _ = self.run_book(script, bridges={"QoE": bridge(rows=rows), "NAV": nav_bridge()})
        qoe = self.qoe_text(self.pages(result))
        self.assertIn("recovered in full", qoe, "the databook's own remark is written")
        line = next(l for l in qoe.splitlines() if l.startswith("1. "))
        self.assertNotIn(self.FOUND, line, "and nothing the writer found is added to it")
        self.assertNotIn("BRIDGE_CAUSES_FOUND", self.codes(result))

    def test_the_delivery_says_what_the_writer_of_a_page_looked_for_and_what_it_found(self):
        result, _ = self.run_book(Script(self.band_then(self.found_cause(f"Impairment of receivables：{self.FOUND}")), nav_claims, look=self.LOOK))
        said = next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_LOOKUPS" and "QoE" in f["message"])
        self.assertIn("search_notes(", said["message"])
        self.assertIn("免租期", said["message"], "the query it asked")
        self.assertRegex(said["message"], r"\d+ hit\(s\)")
        self.assertEqual(said["severity"], "info")
        silent = next(f for f in self.run_book(Script(self.band_then(lambda c: []), nav_claims))[0].delivery["findings"] if f["code"] == "BRIDGE_LOOKUPS" and "QoE" in f["message"])
        self.assertIn("asked for none", silent["message"], "a writer that never looked is said to have not looked, not left unreported")

    def test_the_band_is_written_in_yi_where_the_threshold_is_reached_and_the_schedule_agrees(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        result, _ = self.run_book(script, agent={"nav_qoe_yi_from": 1200000})            # 1.2 million yuan, so the fixture's 123.0万元 reaches it and its 88.5万元 does not
        band = self.qoe_all(self.pages(result))
        self.assertIn("2024年度正常化EBITDA为0.01亿元", band)
        self.assertIn("2023年度的88.5万元", band, "a figure under the threshold is as the writer wrote it")
        self.assertNotIn("2024年度正常化EBITDA为123.0万元", band)

    def test_the_gaps_of_a_page_are_its_items_with_no_reason_and_an_account_has_none_of_them(self):
        result, work = self.run_book(Script(lambda c: qoe_claims(c), nav_claims))
        gaps = NQ.page_gaps(work.source, "__QoE__")
        self.assertIn("Impairment of receivables", [g["need"].split(":", 1)[1] for g in gaps])
        self.assertTrue(all(g["facet"] == "cause" and g["query"] for g in gaps))
        self.assertEqual(NQ.page_gaps(work.source, "AR"), [])

    def test_a_remark_the_person_pasted_is_a_note_the_reason_can_cite(self):
        def plan(contract):
            note = next(n for n in contract.notes if n["kind"] == "person_remark")
            return qoe_claims(contract, with_cause=True, remark_ref=note["ref"])
        script = Script(plan, nav_claims)
        result, work = self.run_book(script, guidance={"__QoE__": REMARK})
        qoe = self.qoe_all(self.pages(result))
        self.assertIn("无法收回", qoe, "the reason is on the page once a person's note stands behind it")
        codes = set(self.codes(result))
        self.assertNotIn("BRIDGE_CONTEXT_NEEDED", codes)
        self.assertIn("BRIDGE_PERSON_REMARK", codes)
        self.assertTrue(any(n["kind"] == "person_remark" for n in script.views["__QoE__"]["notes"]), "the writer sees it as a note of the evidence")

    def test_a_page_written_again_with_the_remark_gets_the_reason_and_the_statements_are_not_written_again(self):
        def plan(contract):
            note = next((n for n in contract.notes if n["kind"] == "person_remark"), None)
            return qoe_claims(contract, with_cause=True, remark_ref=note["ref"] if note else "")
        script = Script(plan, nav_claims)
        first, work = self.run_book(script)
        self.assertIn("BRIDGE_CONTEXT_NEEDED", self.codes(first))
        self.assertNotIn("无法收回", self.qoe_text(self.pages(first)))
        asked = len(script.asked)
        NQ.write(work, {"__QoE__": REMARK})
        self.assertEqual(script.asked[asked:].count("__NAV__") + script.asked[asked:].count("__QoE__"), len(script.asked) - asked,
                         "only the two pages' accounts were asked about")
        second = work.export(out_path=os.path.join(self.dir, "again.pptx"), first_generation=True)["data"]
        self.assertIn("无法收回", self.qoe_all([texts_of(s) for s in Presentation(second["path"]).slides]))
        self.assertNotIn("BRIDGE_CONTEXT_NEEDED", {f["code"] for f in second["delivery"]["findings"]})
        self.assertIn("BRIDGE_PERSON_REMARK", {f["code"] for f in second["delivery"]["findings"]})

    def test_the_pages_say_what_they_could_not_say_when_the_writer_gave_nothing(self):
        script = Script(lambda c: [], None)
        result, _ = self.run_book(script)
        codes = set(self.codes(result))
        self.assertIn("BRIDGE_NOT_WRITTEN", codes)
        self.assertIn("BRIDGE_COMMENTARY_PENDING", codes)
        self.assertEqual(len(self.pages(result)), len(self.pages(self.run_book(Script(lambda c: [], None), tick=False)[0])) + 2, "the tables are on the pages")

    def test_a_page_the_model_failed_on_says_what_it_stopped_on(self):
        """The first real run came back with a blank page and nothing to say why: the finding named no reason."""
        def fails(contract):
            raise RuntimeError("gateway timeout")
        result, work = self.run_book(Script(fails, nav_claims))
        said = [f["message"] for f in result.delivery["findings"] if f["code"] == "BRIDGE_NOT_WRITTEN" and "QoE" in f["message"]]
        self.assertTrue(said, self.codes(result))
        self.assertIn("gateway timeout", said[0])
        self.assertFalse([f for f in result.delivery["findings"] if f["code"] == "BRIDGE_NOT_WRITTEN" and "NAV" in f["message"]], "the other page was written")

    def test_a_run_that_stopped_before_the_pages_says_so_on_them(self):
        result, work = self.run_book(Script(lambda c: qoe_claims(c), nav_claims), max_calls=1)
        self.assertTrue(result.stopped)
        said = [f["message"] for f in result.delivery["findings"] if f["code"] == "BRIDGE_NOT_WRITTEN"]
        self.assertTrue(any("stopped" in m and "QoE" in m for m in said), said)

    def test_a_blocked_table_is_drawn_and_not_written_about_and_the_reason_is_given(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        result, work = self.run_book(script, bridges={"QoE": bridge(unit=""), "NAV": nav_bridge()})
        self.assertNotIn("__QoE__", script.asked, "no writer call for a table whose figures could be a thousand times what is said")
        self.assertIn("__NAV__", script.asked)
        blocked = next(f for f in result.delivery["findings"] if f["code"] == "BRIDGE_NOT_WRITTEN")
        self.assertIn("QoE", blocked["message"])
        self.assertEqual(len(self.pages(result)), len(self.pages(self.run_book(Script(lambda c: [], None), tick=False)[0])) + 2)

    def test_the_bridge_accounts_are_no_account_of_the_statements(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        result, work = self.run_book(script)
        self.assertFalse([a for a in work.entity_accounts() if a.startswith("__")])
        self.assertFalse([a for a in result.finished if a.startswith("__")])
        self.assertFalse([a for a in result.marked if a.startswith("__")])
        self.assertIn("__QoE__", work.source.candidates)
        from fdd_utils.agent.overview import eligible
        nav = work.source.candidates["__NAV__"]
        self.assertTrue(nav.validated, "every sentence of the NAV page verified, so only the account's name keeps it out of the overview")
        self.assertFalse(eligible(work.source, "__NAV__", nav))
        self.assertFalse([a for a in work.first_generation_accounts() if a.startswith("__")])
        self.assertEqual({k for k in work.deck["bridges"]}, {"__QoE__", "__NAV__"})
        plain = self.run_book(Script(lambda c: [], None), tick=False)[0]
        self.assertEqual([p.get("projTitle") for p in self.pages(result)[:-2]], [p.get("projTitle") for p in self.pages(plain)],
                         "the statements' pages are the ones of the run without the pages")

    # neon, 2026-12-14: six more places walked every contract or candidate of the session and took `__QoE__` and `__NAV__` for accounts of the statements. One test each,
    # so that taking any one filter out is seen by its own test.
    def pages_session(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        work = self.run_book(script)[1]
        source = work.source
        self.assertTrue(all(source.contracts[k].periods for k in ("__QoE__", "__NAV__")), "the pages' contracts are there, with periods: the filter is what keeps them out")
        return work, source

    def test_the_pairing_with_the_financials_counts_the_statements_only(self):
        from fdd_utils.agent import tools as T
        _work, source = self.pages_session()
        counted = sum(1 for k, c in source.contracts.items() if not k.startswith("__") and c.periods
                      and (c.check(c.periods[-1], "total_vs_financials") or {}).get("status") in ("pass", "mismatch"))
        self.assertEqual(T.financials_pairing(source)["compared"], counted, "the two pages' CHECK rows pass and would raise the count by two")

    def test_what_the_session_read_lists_the_statements_only(self):
        from fdd_utils.agent import tools as T
        _work, source = self.pages_session()
        self.assertEqual([a["account"] for a in T.inspect_sources(source)["accounts"] if a["account"].startswith("__")], [])

    def test_the_draft_cards_and_the_status_are_the_statements_only(self):
        work, _source = self.pages_session()
        self.assertEqual([v["account"] for v in work.candidates_view() if v["account"].startswith("__")], [])
        self.assertEqual([k for k in work.status()["candidates"] if k.startswith("__")], [])

    def test_the_numerical_summary_is_of_the_statements_only(self):
        from fdd_utils.agent import summary as SM
        _work, source = self.pages_session()
        self.assertEqual([r["account"] for r in SM.build_numerical_summary(source)["rows"] if r["account"].startswith("__")], [])

    def test_the_escalation_model_is_not_asked_to_read_the_pages_drafts_as_a_statements_account(self):
        from unittest import mock
        work, _source = self.pages_session()
        asked = []

        class Reviewer:
            def __init__(self, *a, **k):
                pass

            def review_draft(self, key):
                asked.append(key)
                return {"status": "ok"}
        with mock.patch("fdd_utils.agent.workspace.AgentController", Reviewer):
            work.review_pass()
        self.assertEqual([k for k in asked if k.startswith("__")], [])
        self.assertTrue(asked, "and the statements' drafts are still read")

    def test_reading_the_sources_again_does_not_list_the_pages_drafts_as_accounts_to_write_again(self):
        """neon on 42dae4e: `candidates_to_redo` listed `__QoE__` and `__NAV__` (the pages' drafts are not validated after a re-read, as the statements' are not)."""
        import types

        from fdd_utils.agent import tools as T
        made = lambda ok: types.SimpleNamespace(validated=ok)       # noqa: E731
        session = types.SimpleNamespace(refresh=lambda: {}, contracts={}, workspace=None, source_version="v",
                                        candidates={"应收账款": made(False), "__QoE__": made(False), "__NAV__": made(False), "其他应收款": made(True)})
        self.assertEqual(T.refresh_sources(session)["candidates_to_redo"], ["应收账款"])

    def test_an_export_of_every_candidate_is_the_statements_deck_and_the_pages_are_added_after_it_is_saved(self):
        from unittest import mock

        from fdd_utils.agent import tools as T
        _work, source = self.pages_session()
        candidate_type = type(source.candidates["__QoE__"])
        # the book's second account is not validated in this fixture, and the export tool refuses an unvalidated one before it exports
        with mock.patch.object(candidate_type, "validated", new_callable=mock.PropertyMock, return_value=True), \
                mock.patch("fdd_utils.agent.export.export_session_deck") as export:
            export.return_value = {}
            T.export_candidate(source)
        self.assertEqual([a for a in export.call_args[0][1] if a.startswith("__")], [])
        self.assertTrue(export.call_args[0][1], "and the statements are still there")

    def test_the_ceilings_count_the_pages_accounts(self):
        ticked = self.run_book(Script(lambda c: [], None))[1]
        unticked = self.run_book(Script(lambda c: [], None), tick=False)[1]
        self.assertEqual(ticked.max_model_calls, BK.book_cap(ticked.config, 4))
        self.assertEqual(unticked.max_model_calls, BK.book_cap(unticked.config, 2))

    def test_unticked_or_flag_off_the_writer_is_never_asked_and_the_deck_is_the_same(self):
        base_script = Script(lambda c: qoe_claims(c), nav_claims)
        base, base_work = self.run_book(base_script, tick=False)
        off_script = Script(lambda c: qoe_claims(c), nav_claims)
        off, off_work = self.run_book(off_script, flag=False)
        for script, work, result in ((base_script, base_work, base), (off_script, off_work, off)):
            self.assertFalse([a for a in script.asked if a.startswith("__")])
            self.assertFalse([k for k in work.source.contracts if k.startswith("__")])
            self.assertFalse([f for f in result.delivery["findings"] if f["code"].startswith("BRIDGE_")])
            self.assertNotIn("bridges", work.deck)
        self.assertEqual([p.get("projTitle") for p in self.pages(base)], [p.get("projTitle") for p in self.pages(off)])


class ThePagesAlone(unittest.TestCase):
    """`fdd_agent.py book --pages-only` (2026-12-15): the two pages' commentary without a statement account, an overview or a deck, so a person can see at the price of two
    accounts whether the pages come out and, when one does not, why. No template is needed: no deck is made."""

    def work_with(self, script, *, flag=True, tick=True, bridges=None):
        work = two_account_work(script, config={"agent": dict(MODEL_BAND, nav_qoe=bool(flag))})
        script.work = work
        work.source.include_bridges = tick
        work.source.bridge_located = B.Located(bridges={"QoE": bridge(), "NAV": nav_bridge()} if bridges is None else bridges)
        return work

    def test_only_the_two_pages_are_asked_about_and_the_sentences_that_passed_are_printed_in_full(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        work = self.work_with(script)
        self.assertEqual(BK.run_pages(work), ["__QoE__", "__NAV__"])
        self.assertEqual(sorted(set(script.asked)), ["__NAV__", "__QoE__"], "no statement account is written")
        lines = NQ.report_lines(work)
        printed = [line for line in lines if line.startswith("  - ")]
        self.assertTrue(any("123万元" in line for line in printed) and any("770万元" in line for line in printed), lines)
        self.assertFalse(any("130.0" in line for line in printed), "the wrong figure is not printed as a sentence of the page")
        self.assertEqual(len(set(printed)), 3, "the two sentences of the QoE page and the one of the NAV page (the script's repair rounds say the same ones again)")
        self.assertTrue(any(line.startswith("QoE: ") and "would be on the page" in line for line in lines), lines)
        self.assertTrue(any("AMOUNT_UNMATCHED" in line for line in lines), "and the report says why it was left out")

    def test_a_sentence_the_verifier_refused_is_printed_in_full_with_its_own_reason(self):
        """2026-12-15, company machine: three of the pages' core sentences were left out and the paste held 80 characters of each and two codes, so it could not be said
        whether the verifier or the writer was wrong. The page report now gives the whole sentence and the verifier's message under it."""
        tail = "这句话特意写得比八十个字符还要长一些，用来确认整句都会被打印出来而不是在八十个字符处被截断，末尾标记ENDMARK"

        def plan(contract):
            claims = qoe_claims(contract)
            claims[2] = {**claims[2], "text": claims[2]["text"] + "，" + tail}
            return claims

        work = self.work_with(Script(plan, nav_claims))
        BK.run_pages(work)
        lines = NQ.report_lines(work)
        at = next(i for i, line in enumerate(lines) if line.startswith("QoE: not on the page:"))
        self.assertTrue(lines[at].endswith("ENDMARK"), "the sentence is whole, not cut at 80 characters")
        self.assertGreater(len(lines[at]), 100)
        self.assertRegex(lines[at + 1], r"^    AMOUNT_UNMATCHED: .*130\.0")
        self.assertFalse(any("NAV: not on the page" in line for line in lines), "a page whose sentences all passed lists none")

    def test_nothing_is_listed_as_not_on_the_page_when_every_sentence_passed(self):
        work = self.work_with(Script(lambda c: qoe_claims(c)[:2], nav_claims))
        BK.run_pages(work)
        self.assertFalse([line for line in NQ.report_lines(work) if "not on the page" in line])

    def test_a_page_with_none_says_why_in_the_report(self):
        def fails(contract):
            raise RuntimeError("gateway timeout")
        work = self.work_with(Script(fails, nav_claims))
        BK.run_pages(work)
        text = "\n".join(NQ.report_lines(work))
        self.assertIn("QoE: 0 sentence(s)", text)
        self.assertIn("not generated yet", text)
        self.assertIn("gateway timeout", text)
        self.assertIn("NAV: 1 sentence(s)", text)

    def test_the_ceilings_are_the_books_for_two_accounts(self):
        work = self.work_with(Script(lambda c: qoe_claims(c), nav_claims))
        BK.run_pages(work)
        self.assertEqual(work.max_model_calls, BK.book_cap(work.config, 2))

    def test_with_either_switch_off_nothing_is_asked(self):
        for flag, tick in ((False, True), (True, False)):
            script = Script(lambda c: qoe_claims(c), nav_claims)
            work = self.work_with(script, flag=flag, tick=tick)
            self.assertEqual(BK.run_pages(work), [])
            self.assertEqual(script.asked, [])

    def test_the_plan_names_a_blocked_table_and_what_is_ready_without_a_model(self):
        script = Script(lambda c: qoe_claims(c), nav_claims)
        work = self.work_with(script, bridges={"QoE": bridge(unit=""), "NAV": nav_bridge()})
        NQ.prepare(work)
        text = "\n".join(NQ.plan_lines(work))
        self.assertIn("nothing will be written for the QoE page", text)
        self.assertIn("NAV: ready to write", text)
        self.assertEqual(script.asked, [])

    def test_the_command_prints_the_plan_and_the_preflight_for_a_dry_run_and_the_pages_for_a_run(self):
        import argparse
        import contextlib
        import io
        import fdd_agent as CLI
        script = Script(lambda c: qoe_claims(c), nav_claims)
        work = self.work_with(script)
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = CLI._pages_only(argparse.Namespace(dry_run=True, ping=False, max_calls=None, max_tokens=None), work)
        self.assertEqual(code, 0, out.getvalue())
        self.assertIn("PREFLIGHT  2 account(s) in scope: __QoE__, __NAV__", out.getvalue())
        self.assertEqual(script.asked, [], "a dry run asks nothing")
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = CLI._pages_only(argparse.Namespace(dry_run=False, ping=False, max_calls=None, max_tokens=None), work)
        self.assertEqual(code, 0, out.getvalue())
        self.assertIn("would be on the page", out.getvalue())
        self.assertIn("123万元", out.getvalue())
        self.assertIn("model calls", out.getvalue())

    def test_the_flag_is_on_the_book_command_and_implies_the_tick_and_the_switch(self):
        import contextlib
        import io
        from unittest import mock
        import fdd_agent
        script = Script(lambda c: qoe_claims(c), nav_claims)
        work = self.work_with(script, tick=False)
        out = io.StringIO()
        with mock.patch.object(BK, "open_book", return_value=work) as opened, contextlib.redirect_stdout(out):
            code = fdd_agent.main(["book", "wb.xlsx", "--model", "dashscope", "--model-name", "m", "--pages-only"])
        self.assertEqual(opened.call_args.kwargs["config"]["agent"]["nav_qoe"], True, "the switch is on for this run")
        self.assertTrue(work.source.include_bridges, "and so is the tick")
        self.assertEqual(sorted(set(script.asked)), ["__NAV__", "__QoE__"], "no statement account, and no deck: the model was asked about the two pages only")
        self.assertIn("123万元", out.getvalue())
        self.assertEqual(code, 0)


class ThePagesCommandsAreShort(unittest.TestCase):
    """2026-12-15: `book DATABOOK --pages-only --model dashscope --model-name ... --routing single` was too long to hand over. The model is written into the command
    (Flash), the routing is single, and `pages DATABOOK` is `book DATABOOK --pages-only`."""

    def call(self, *argv):
        import contextlib
        import io
        from unittest import mock
        import fdd_agent
        work = ThePagesAlone.work_with(self, Script(lambda c: qoe_claims(c), nav_claims))
        out = io.StringIO()
        with mock.patch.object(BK, "open_book", return_value=work) as opened, contextlib.redirect_stdout(out):
            code = fdd_agent.main(list(argv))
        return opened, out.getvalue(), code

    def test_pages_alone_writes_with_flash_and_one_model(self):
        import fdd_agent
        opened, text, code = self.call("pages", "wb.xlsx")
        self.assertEqual((opened.call_args.kwargs["model_type"], opened.call_args.kwargs["model_name"]), fdd_agent.PAGES_MODEL)
        self.assertEqual(opened.call_args.kwargs["policy"].mode, "single")
        self.assertEqual(code, 0, text)

    def test_the_book_flag_does_the_same_and_a_model_named_wins(self):
        import fdd_agent
        opened, _text, _code = self.call("book", "wb.xlsx", "--pages-only")
        self.assertEqual((opened.call_args.kwargs["model_type"], opened.call_args.kwargs["model_name"]), fdd_agent.PAGES_MODEL)
        opened, _text, _code = self.call("pages", "wb.xlsx", "--model", "deepseek", "--model-name", "other")
        self.assertEqual((opened.call_args.kwargs["model_type"], opened.call_args.kwargs["model_name"]), ("deepseek", "other"))
        opened, _text, _code = self.call("pages", "wb.xlsx", "--model-name", "dashscope_deepseek-v4-pro-0813")
        self.assertEqual((opened.call_args.kwargs["model_type"], opened.call_args.kwargs["model_name"]), ("dashscope", "dashscope_deepseek-v4-pro-0813"))

    def test_the_book_without_the_flag_still_writes_with_the_model_of_the_app(self):
        from unittest import mock
        with mock.patch("fdd_agent._default_choice", return_value=("deepseek", "the-apps-model")):
            opened, _text, _code = self.call("book", "wb.xlsx", "--dry-run")
        self.assertEqual((opened.call_args.kwargs["model_type"], opened.call_args.kwargs["model_name"]), ("deepseek", "the-apps-model"), "only the pages' command has Flash written into it")


@unittest.skipUnless((ROOT / "fdd_utils" / "template.pptx").exists(), "the real template is not in the repo; the deck is exported with it")
class ThePagesInADeck(unittest.TestCase):
    """`pages DATABOOK --deck`: the first account and the pages, the deck saved, and the pages' text read back from the saved file."""

    work_with = ThePagesAlone.work_with

    def call(self, script):
        import contextlib
        import io
        from unittest import mock
        import fdd_agent
        work = self.work_with(script)
        folder = tempfile.mkdtemp(prefix="pdk_")
        out = io.StringIO()
        with mock.patch.object(BK, "open_book", return_value=work), contextlib.redirect_stdout(out):
            code = fdd_agent.main(["pages", "wb.xlsx", "--deck", "--out", os.path.join(folder, "check.pptx")])
        return folder, out.getvalue(), code

    def test_the_text_of_the_pages_is_read_back_from_the_deck_and_written_to_a_file(self):
        folder, text, code = self.call(Script(lambda c: qoe_claims(c), nav_claims))
        self.assertEqual(code, 0, text)
        self.assertIn("123万元", text)
        self.assertIn("770万元", text)
        self.assertIn("0 of 2 page(s) still read 'not generated yet'", text)
        files = [f for f in os.listdir(folder) if f.endswith("_pages.txt")]
        self.assertEqual(len(files), 1, os.listdir(folder))
        with open(os.path.join(folder, files[0]), encoding="utf-8") as fh:
            self.assertIn("123万元", fh.read())

    def test_the_deck_run_lists_every_slide_and_says_it_holds_one_account_on_purpose(self):
        """A deck of one account looks like a broken deck (the other statements' pages are not in it); the first real try read it so (2026-12-15)."""
        _folder, text, _code = self.call(Script(lambda c: qoe_claims(c), nav_claims))
        self.assertIn("holds 1 of 2 accounts on purpose", text)
        self.assertIn("slides:", text)
        outline = [line for line in text.splitlines() if line.startswith("  slide ")]
        self.assertGreaterEqual(len(outline), 3, text)
        self.assertTrue(all("commentary" in line and "table(s)" in line for line in outline), outline)

    def test_the_whole_book_with_the_pages_reads_them_back_too(self):
        import contextlib
        import io
        from unittest import mock
        import fdd_agent
        work = self.work_with(Script(lambda c: qoe_claims(c), nav_claims))
        folder = tempfile.mkdtemp(prefix="pdk_")
        out = io.StringIO()
        with mock.patch.object(BK, "open_book", return_value=work), contextlib.redirect_stdout(out):
            fdd_agent.main(["book", "wb.xlsx", "--nav-qoe", "--model", "dashscope", "--model-name", "m", "--out", os.path.join(folder, "all.pptx")])
        text = out.getvalue()
        self.assertIn("slides:", text)
        self.assertIn("123万元", text)
        self.assertIn("page(s) still read 'not generated yet'", text)
        self.assertTrue([f for f in os.listdir(folder) if f.endswith("_pages.txt")], os.listdir(folder))
        plain = io.StringIO()
        work = self.work_with(Script(lambda c: [], None))
        with mock.patch.object(BK, "open_book", return_value=work), contextlib.redirect_stdout(plain):
            fdd_agent.main(["book", "wb.xlsx", "--model", "dashscope", "--model-name", "m", "--out", os.path.join(folder, "plain.pptx")])
        self.assertNotIn("slides:", plain.getvalue(), "without --nav-qoe the book prints what it always printed")

    def test_a_page_without_commentary_is_said_to_be_blank_and_the_exit_is_not_ok(self):
        _folder, text, code = self.call(Script(lambda c: [], None))
        self.assertEqual(code, 2)
        self.assertIn("2 of 2 page(s) still read 'not generated yet'", text)
        self.assertIn("BRIDGE_COMMENTARY_PENDING", text)


class ThePage(unittest.TestCase):
    """The commentary section of the app, after a run with the pages: what passed and what will be said, and a button that writes only the pages again."""

    def run_page(self, *, tick):
        from unittest import mock

        from streamlit.testing.v1 import AppTest

        from fdd_utils.ui import agent_run
        from test_app_book import page
        script = Script(lambda c: qoe_claims(c, with_cause=True), nav_claims)
        work = two_account_work(script, config={"agent": dict(MODEL_BAND)})
        script.work = work
        work.source.include_bridges = tick
        work.source.bridge_located = B.Located(bridges={"QoE": bridge(), "NAV": nav_bridge()})

        def scripted(session_state, *, progress_callback=None):
            return BK.run_book(work, work.entity_accounts(), overview=False, deck=False, issues_dir=None)
        mappings = {a: {"type": "BS"} for a in work.entity_accounts()}
        with mock.patch.object(agent_run, "run_for_state", side_effect=scripted):
            at = AppTest.from_function(page, kwargs={"mappings": mappings}, default_timeout=60).run()
        return at, work

    def test_the_page_shows_what_will_be_on_the_pages_and_what_is_missing(self):
        at, work = self.run_page(tick=True)
        self.assertFalse(at.exception, at.exception)
        self.assertEqual([b.key for b in at.button if b.key == "nav_qoe_rewrite"], ["nav_qoe_rewrite"])
        text = " ".join(m.value for m in at.markdown) + " ".join(w.value for w in at.warning)
        self.assertIn("QoE", text)
        self.assertIn("BRIDGE_CONTEXT_NEEDED", " ".join(w.value for w in at.warning), "the reason nothing supports is said, with what to do about it")

    def test_the_button_writes_only_the_pages_again_with_the_remark_boxes_and_marks_the_deck_out_of_date(self):
        from unittest import mock
        at, work = self.run_page(tick=True)
        at.session_state["account_comments"]["__QoE__"] = REMARK
        at.session_state["account_comments"]["应收账款"] = "must not go to the pages"
        seen = []
        with mock.patch.object(NQ, "write", side_effect=lambda w, guidance=None, on_account=None: seen.append(dict(guidance or {})) or {}):
            at.button(key="nav_qoe_rewrite").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(seen, [{"__QoE__": REMARK}])
        self.assertFalse(at.session_state["pptx_ready"])

    def test_without_the_tick_the_section_is_not_there(self):
        at, work = self.run_page(tick=False)
        self.assertFalse(at.exception, at.exception)
        self.assertEqual([b.key for b in at.button if b.key == "nav_qoe_rewrite"], [])


class Asked(unittest.TestCase):
    """What the writer is told (no deck, no template needed)."""

    def test_the_request_names_the_structure_and_the_rule_and_holds_no_figure_and_no_client_word(self):
        for language in ("Chi", "Eng"):
            for kind in ("QoE", "NAV"):
                text = NQ.request_for(kind, language)
                self.assertIn("EBITDA" if kind == "QoE" else "NAV", text)
                self.assertRegex(text, r"person_remark")
                self.assertFalse([c for c in text if c.isdigit()], "no figure in a brief: the figures are the table's")

    def test_both_briefs_ask_for_the_three_sentences_the_band_is_made_of_and_nothing_the_table_already_says(self):
        """2026-12-15 evening, from the team's report: its band is a short paragraph (QoE: the normalised EBITDA and the margin of every period, the names of the adjustments;
        NAV: the adjustments, the adjusted net assets, the other considerations) and its right panel holds the items, so the writer's first three sentences are the band
        (bridge_slides.BAND_SENTENCES) and the four sentences that said again what the table's ratios say are not asked for. A figure of an item is the page's, so only names."""
        for language, three in (("Chi", "前三句"), ("Eng", "first three sentences")):
            for kind in ("QoE", "NAV"):
                text = NQ.request_for(kind, language)
                self.assertIn(three, text)
                self.assertIn("不写金额" if language == "Chi" else "no amount", text, "the names of the items are the sentence, never their figures")
        self.assertIn("每个期间", NQ.request_for("QoE", "Chi"))
        self.assertIn("in every period", NQ.request_for("QoE", "Eng"))

    def test_the_qoe_brief_asks_for_the_one_ratio_row_of_the_total_and_the_nav_brief_asks_for_none(self):
        """First real run (Flash, 2026-12-15): three sentences about the latest period and none about the margin the table states, because the brief only said to quote it. It
        then asked for every ratio row, one sentence each; the run of 2026-12-16 on the company's databook wrote three ratio sentences and the first two were the margins of
        another basis (the band gave the margins of two other totals and not that of the total the first sentence names). Now one row: the one that carries
        the total's name."""
        zh, en = NQ.request_for("QoE", "Chi"), NQ.request_for("QoE", "Eng")
        self.assertIn("第二句只写一行比率", zh)
        self.assertIn("名称里带有第一句那个合计的名称", zh)
        self.assertIn("其他口径的比率行", zh)
        self.assertNotIn("每一行比率单独写一句", zh)
        self.assertIn("write only the one ratio row whose name contains the name of the first sentence's total", en)
        self.assertIn("never write another basis of ratio", en)
        self.assertNotIn("a sentence of its own and never put two ratio rows", en)

    def test_both_briefs_stop_at_three_sentences_and_do_not_call_the_other_considerations_adjustments(self):
        """The same run: the box carried a structure sentence ("正常化调整在示意性调整基础上进一步考虑潜在税务风险") and one that called a consideration "正常化调整中的扣减项",
        both false (the considerations are listed and are in no total), and the NAV said "经上述调整后得出" after naming two of the adjustments."""
        zh, en = NQ.request_for("QoE", "Chi"), NQ.request_for("QoE", "Eng")
        self.assertIn("只写这三句，到此为止", zh)
        self.assertIn("不要把它们称作调整、调减或扣减项", zh)
        self.assertIn("也不说哪个项目属于哪一部分", zh)
        self.assertIn("Write those three sentences and stop", en)
        self.assertIn("they are not adjustments and are in no total", en)
        nav_zh, nav_en = NQ.request_for("NAV", "Chi"), NQ.request_for("NAV", "Eng")
        self.assertIn("只写这三句，到此为止", nav_zh)
        self.assertIn("经上述调整后得出", nav_zh)
        self.assertIn("名称开头的“调减”“调增”也是名称的一部分", nav_zh)
        self.assertIn("Write those three sentences and stop", nav_en)
        self.assertIn("after the adjustments above", nav_en)
        self.assertIn("主要调整包括", nav_zh, "the older rule stays")

    def test_the_qoe_brief_tells_the_writer_to_describe_a_change_and_not_to_give_a_reason_it_has_no_note_for(self):
        """Second real run (Flash): a sentence explaining the fall of adjusted EBITDA 'mainly because' of two items of the table was refused as a reason nothing supports
        (CAUSE_UNSUPPORTED); the items are the table's, the 'because' is what the verifier refuses."""
        self.assertIn("不要用“由于”“因为”“主要由于”", NQ.request_for("QoE", "Chi"))
        self.assertIn("do not use 'because', 'due to' or 'mainly owing to'", NQ.request_for("QoE", "Eng"))
        self.assertNotIn("比率", NQ.request_for("NAV", "Chi"))
        self.assertNotIn("a ratio", NQ.request_for("NAV", "Eng"))

    def test_the_brief_names_the_total_by_its_full_row_name_puts_each_amount_beside_its_own_period_and_asks_one_direction_to_a_sentence(self):
        """Company-machine run, 2026-12-15 (neon against the team's report): 'the adjusted EBITDA is 1,155.9' could be either of two total rows; a sentence about 2024
        against 2023 put an adjustment that belongs to 2023 under 2024 (WRONG_PERIOD); 'all reductions' over two lines was refused DIRECTION_UNSUPPORTED."""
        zh, en = NQ.request_for("QoE", "Chi"), NQ.request_for("QoE", "Eng")
        self.assertIn("完整名称", zh)
        self.assertIn("紧跟在它自己的期间后面", zh)
        self.assertIn("同一句里各项方向必须一致", zh)
        self.assertIn("the full name of its row in the table", en)
        self.assertIn("right after its own period", en)
        self.assertIn("moves the same way", en)
        self.assertIn("紧跟在它自己的日期后面", NQ.request_for("NAV", "Chi"))
        self.assertIn("right after its own date", NQ.request_for("NAV", "Eng"))
        self.assertIn("同一句里各项方向必须一致", NQ.request_for("NAV", "Chi"))

    def test_the_writer_is_given_the_name_of_the_last_total_row_and_an_ordinary_account_is_given_none(self):
        """Second company-machine run, 2026-12-15: the totals of the writer's evidence said '(total)' and nothing else, so a brief asking for the row's full name could not be
        followed and the page called the normalised EBITDA 'adjusted EBITDA' beside a subtotal that has its name. An account that is no table's last total has no name key."""
        script = Script(lambda c: qoe_claims(c), nav_claims)
        work = ThePagesAlone.work_with(self, script)
        BK.run_pages(work)
        totals = script.views["__QoE__"]["totals"]
        self.assertEqual({t["name"] for t in totals}, {"Normalised EBITDA"})
        self.assertEqual({t["line"] for t in totals}, {"(total)"}, "the line is as it was: other code reads it")
        self.assertEqual({t["name"] for t in script.views["__NAV__"]["totals"]}, {"Adjusted net assets"})
        from fdd_utils.ai import claims as cl
        from test_claims import build
        ordinary = cl.evidence_view(build(notes=[]))["totals"]
        self.assertTrue(ordinary)
        self.assertFalse([t for t in ordinary if "name" in t], "a statement account's totals are the writer's evidence as before")

    def test_both_briefs_leave_every_item_with_a_note_number_to_the_page(self):
        """History: the NAV page of the run on 36499a9 had the writer name two of the items under 'other considerations' and leave two small ones (116 yuan, 10,000 yuan)
        the team's page has; 690b9f4 and cfd4a05 then taught it 'nested_in' / 'a part of' so a nested item was not listed twice (taxes were, in 5 of 5 runs). The page now
        lists every item itself, from the databook's cells (bridge_slides.item_schedule, children from the sheet's own formulas), so the brief no longer asks the writer for
        the list: a writer that listed them again would say each item twice on the page (2026-12-15, "内文也远远不够")."""
        for kind in ("QoE", "NAV"):
            self.assertIn("页面会另外逐项列出", NQ.request_for(kind, "Chi"))
            self.assertIn("listed by the page itself", NQ.request_for(kind, "Eng"))
            for asked, language in (("里每个有金额的项目", "Chi"), ("that has an amount", "Eng"), ("nested_in", "Chi"), ("nested_in", "Eng")):
                self.assertNotIn(asked, NQ.request_for(kind, language), "the list is the page's now")

    def test_only_the_nav_brief_tells_the_writer_lines_that_miss_the_total_are_the_main_adjustments(self):
        """NAV page of the run on 690b9f4: "经A、B后得出" with the two lines 0.5万元 short. The QoE page never wrote it, and the same words in its brief came back as 主要调整包括
        in four of five runs of 1719557, a subtotal listed as a fourth adjustment and the signs gone: the QoE brief keeps its old wording."""
        self.assertIn("主要调整包括", NQ.request_for("NAV", "Chi"))
        self.assertIn("经A、B后得出", NQ.request_for("NAV", "Chi"))
        self.assertIn("the main adjustments include", NQ.request_for("NAV", "Eng"))
        self.assertIn("after A and B", NQ.request_for("NAV", "Eng"))
        self.assertNotIn("主要调整包括", NQ.request_for("QoE", "Chi"))
        self.assertNotIn("the main adjustments include", NQ.request_for("QoE", "Eng"))

    def test_the_language_picks_the_brief(self):
        self.assertIn("盈利质量", NQ.request_for("QoE", "Chn"))
        self.assertIn("quality of earnings", NQ.request_for("QoE", "Eng").lower())


if __name__ == "__main__":
    unittest.main(verbosity=2)
