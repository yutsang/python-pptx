"""ACCEPTANCE B: what the agent does with a databook, shown with a scripted model in the model's place.

Each test goes through the product's entry (product.run_report), the provider adapter, the tool registry and the report session the real
model uses. The scripted analysts (tests/analysts.py) choose their next call from what the tools answered; a test here asserts what was
asked of the tools and what the report then says. No test counts lookups as a goal: where a lookup is asserted it is because the data of
that book made it the next step, and the same analyst is shown taking none on a book that needs none."""
from __future__ import annotations

import contextlib
import io
import json
import os
import unittest
from collections import Counter
from pathlib import Path

from fdd_utils import product
from fdd_utils.demo.databook import answers
from fdd_utils.runtime.budget import Budget
from fdd_utils.runtime.provider import Provider, ScriptedBackend
from fdd_utils.runtime.scripted import DemoAnalyst, call, say

from tests import analysts as A
from tests.support import OfflineCase, Script, deck_text

LOOKUPS = ("read_cells", "search_workbook", "pin_evidence", "propose_mapping")


class B1UnknownDetail(OfflineCase):
    """The answer is in a table beside the schedule, which no account rule reads."""

    def test_the_agent_reads_the_tab_pins_the_table_and_writes_what_it_found(self):
        session = self.session(self.book(variant=0))
        outcome = self.run_agent(session, Script(A.receivables("AR"), then=DemoAnalyst()))
        self.assertEqual(outcome["status"], "submitted")
        used = self.tools_used(session)
        self.assertEqual(used[:used.index("write_section")], ["get_account_evidence", "read_cells", "pin_evidence", "pin_evidence", "pin_evidence"])
        section = session.report.sections["AR"]
        want = answers(0)
        self.assertEqual(len(section.paragraphs), 2)
        found = section.paragraphs[1]
        self.assertIn(want["disputed_tenant"], found.rendered)
        self.assertIn("CNY1.26 million", found.rendered)                      # 1,260 in CNY'000, printed by Python from the pinned cell
        self.assertEqual(found.reason["status"], "databook")
        how = {c["cite"]: c["how"] for c in found.cites}
        self.assertEqual(sorted(how.values()), ["handle", "handle", "source"])
        # the pinned balance sits inside a table Python tied to the account's own line: it needs no person to confirm its unit or period
        self.assertEqual([m["code"] for p in section.paragraphs for m in p.marks if m["severity"] != "info"], [])
        # the rest of the report was written by the same loop, and the deck carries the sentence
        deck = product.export_report(session, str(self.tmp / "b1.pptx"))
        self.assertTrue(os.path.exists(deck["deck"]))
        self.assertTrue(any(want["disputed_tenant"] in line for slide in deck_text(deck["deck"]) for line in slide))

    def test_another_version_of_the_databook_changes_what_is_written(self):
        texts = {}
        for variant in (0, 1):
            session = self.session(self.book(f"v{variant}.xlsx", variant=variant))
            self.assertEqual(self.run_agent(session, Script(A.then_submit(A.receivables("AR"))))["status"], "submitted")
            texts[variant] = self.text(session, "AR")
            self.assertIn(answers(variant)["disputed_tenant"], texts[variant])
        self.assertNotEqual(answers(0)["disputed_tenant"], answers(1)["disputed_tenant"])
        self.assertIn("CNY1.26 million", texts[0])
        self.assertIn("CNY1.35 million", texts[1])
        self.assertNotIn(answers(0)["disputed_tenant"], texts[1])


class B2NewTableShape(OfflineCase):
    """A tab Python matched to no Financials line, and a table in its own layout and unit."""

    def test_a_proposed_mapping_is_kept_when_it_ties_and_a_schedule_in_yuan_is_pinned_against_the_line_it_equals(self):
        session = self.session()
        before = list(session.report.sections)
        outcome = self.run_agent(session, Script(A.then_submit(A.unmatched_tabs)))
        self.assertEqual(outcome["status"], "submitted")
        added = [key for key in session.report.sections if key not in before]
        self.assertEqual(len(added), 1, added)
        loans = session.report.sections[added[0]]
        self.assertIn("CNY91.00 million", loans.paragraphs[0].rendered)
        self.assertEqual([m["code"] for m in loans.paragraphs[0].marks], [])
        mapping = self.results(session, "propose_mapping")[0]
        self.assertTrue(mapping["kept"])
        self.assertEqual(set(mapping["tie_by_period"].values()), {"pass"})
        pin = self.results(session, "pin_evidence")[0]
        self.assertEqual(pin["tie"]["status"], "pass")
        self.assertEqual(pin["value_yuan"], answers(0)["tenant_deposits_yuan"])
        payables = session.report.sections["OP"].paragraphs[0]
        self.assertIn("agreed to the lease schedule (CNY3.19 million)", payables.rendered)
        # was [] until 2026-12-22. The schedule's total is on a sheet Python mapped to no account: the tie shows it equals the line, and what it is
        # stays the agent's reading, which a person is told (tests.test_financial_safety.Sources: the unrelated cell of the same amount).
        self.assertEqual([m["code"] for m in payables.marks if m["severity"] != "info"], ["FROM_ANOTHER_SHEET"])
        self.assertIn("'Total'", payables.marks[-1]["message"])

    def test_a_mapping_that_does_not_tie_is_taken_back(self):
        session = self.session()
        before = (list(session.report.sections), dict(session.source.load_params.get("mapping_overrides") or {}))
        self.refused(self.tool(session, "propose_mapping", sheet="Loans", financials_line="Paid-in capital"), "DOES_NOT_TIE")
        self.assertEqual((list(session.report.sections), dict(session.source.load_params.get("mapping_overrides") or {})), before)


class B3CrossAccount(OfflineCase):
    """Evidence found under one account changes what another, already written, should say."""

    def test_a_note_sends_the_agent_back_to_a_written_account_and_to_the_summary(self):
        session = self.session()
        self.assertEqual(self.run_agent(session, Script(A.then_submit(A.cross_account())))["status"], "submitted")
        writes = [row["args"]["section"] for row in self.calls(session, "write_section") if row["ok"]]
        self.assertEqual(writes, ["OP", "summary:BS", "OP", "summary:BS", "Financial expenses"])
        payables = session.report.sections["OP"]
        self.assertEqual(len(payables.paragraphs), 2)
        added = payables.paragraphs[1]
        self.assertIn("CNY30.00 million", added.rendered)
        self.assertIn("6% a year", added.rendered)                            # typed from the note the paragraph cites: the cited text holds it
        self.assertIn("Financial expenses:N1", [c["cite"] for c in added.cites if c["how"] == "source"])
        self.assertIn("CNY3.15 million", self.text(session, "summary:BS"))
        self.assertEqual([row["code"] for row in session.trace if not row["ok"]], [])

    def test_without_that_note_the_same_analyst_revisits_nothing(self):
        session = self.session(self.book(edits={("Financial expenses", "M6"): None}))
        self.assertEqual(self.run_agent(session, Script(A.then_submit(A.cross_account())))["status"], "submitted")
        writes = [row["args"]["section"] for row in self.calls(session, "write_section") if row["ok"]]
        self.assertEqual(writes, ["OP", "summary:BS", "Financial expenses"])
        self.assertNotIn("read_report", self.tools_used(session))


class B4DataSufficient(OfflineCase):
    """Nothing makes the agent look further than the evidence when the evidence is enough."""

    def test_an_account_whose_evidence_is_enough_is_written_with_no_lookup_and_nothing_asks_for_one(self):
        session = self.session()
        self.assertEqual(self.run_agent(session, Script(A.then_submit(A.receivables("Cash"))))["status"], "submitted")
        self.assertEqual(self.tools_used(session), ["get_account_evidence", "write_section", "submit_report"])
        self.assertEqual([m for p in session.report.sections["Cash"].paragraphs for m in p.marks], [])
        check = self.tool(session, "check_report")
        about_cash = [f for f in check["findings"] if f.get("section") == "Cash"]
        self.assertEqual(about_cash, [])

    def test_a_whole_report_with_no_lookup_at_all_is_accepted(self):
        session = self.session()
        self.assertEqual(self.run_agent(session, DemoAnalyst())["status"], "submitted")
        self.assertFalse([tool for tool in self.tools_used(session) if tool in LOOKUPS])
        delivery = product.export_report(session, str(self.tmp / "plain.pptx"))
        self.assertEqual(delivery["status"], "review_required")
        blocked = [f for f in delivery["delivery"]["findings"] if f["severity"] == "blocked"]
        self.assertEqual(blocked, [])

    def test_the_same_analyst_reads_the_tab_when_the_evidence_points_beyond_itself(self):
        session = self.session()
        self.run_agent(session, Script(A.then_submit(A.receivables("AR"))))
        self.assertIn("read_cells", self.tools_used(session))


class B5NoAnswer(OfflineCase):
    """The workbook does not say why. The figures are written, the question is recorded, a person reviews."""

    def test_the_figures_are_written_the_question_is_left_open_and_nothing_is_borrowed(self):
        session = self.session()
        self.assertEqual(self.run_agent(session, Script(A.then_submit(A.unexplained("Cost"))))["status"], "submitted")
        used = self.tools_used(session)
        self.assertEqual(used.count("search_workbook"), 2)
        self.assertIn("read_cells", used)
        self.assertNotIn("pin_evidence", used)                                # the budget line with the same amount was read and not made evidence
        cost = session.report.sections["Cost"]
        self.assertEqual(len(cost.paragraphs), 1)
        self.assertFalse(cost.paragraphs[0].reason)
        self.assertIn("CNY980k", cost.paragraphs[0].rendered)
        self.assertIn("CNY335k", cost.paragraphs[0].rendered)
        self.assertNotIn("budget", cost.paragraphs[0].rendered.casefold())
        self.assertEqual(len(cost.open_items), 1)
        self.assertIn("a budget, not a cost of the period", cost.open_items[0])
        delivery = product.export_report(session, str(self.tmp / "b5.pptx"))
        self.assertEqual(delivery["status"], "review_required")
        self.assertIn(("OPEN_ITEM", "Cost"), [(f["code"], f.get("account") or f.get("section")) for f in delivery["delivery"]["findings"]])

    def test_with_a_remark_on_the_line_the_same_analyst_searches_for_nothing(self):
        session = self.session(self.book(edits={("Cost", "M7"): "Roof of one block repaired after storm damage, a one-off"}))
        self.assertEqual(self.run_agent(session, Script(A.then_submit(A.unexplained("Cost"))))["status"], "submitted")
        self.assertEqual(self.tools_used(session), ["get_account_evidence", "write_section", "submit_report"])
        cost = session.report.sections["Cost"]
        self.assertEqual(cost.paragraphs[1].reason["status"], "databook")
        self.assertIn("storm damage", cost.paragraphs[1].rendered)
        self.assertEqual(cost.open_items, [])


class B6LayoutFeedback(OfflineCase):
    """The first trial deck does not fit; the agent sees the measurement and changes the report."""

    def test_an_overflow_names_the_accounts_in_the_slot_and_the_agent_shortens_them(self):
        session = self.session()
        self.assertEqual(self.run_agent(session, A.Verbose())["status"], "submitted")
        previews = self.results(session, "preview_report")
        self.assertGreaterEqual(len(previews), 2)
        overflow = [p for p in previews[0]["problems"] if p["code"] == "LAYOUT_OVERFLOW"]
        self.assertTrue(overflow)
        named = [key for problem in overflow for key in problem["sections"]]
        self.assertGreater(len(named), 1)
        self.assertIn("characters", overflow[0]["message"])
        used = self.tools_used(session)
        first, second = [i for i, tool in enumerate(used) if tool == "preview_report"][:2]
        rewritten = [row["args"]["section"] for row in session.trace[first + 1:second] if row["tool"] == "write_section" and row["ok"]]
        self.assertEqual(sorted(rewritten), sorted(set(named)))
        self.assertEqual([p for p in previews[-1]["problems"] if p["code"].startswith("LAYOUT_")], [])
        self.assertEqual({session.report.sections[key].table for key in named}, {"hide"})
        check = self.tool(session, "check_report")
        self.assertFalse([f for f in check["findings"] if f["code"].startswith("LAYOUT_")])

    def test_a_long_statement_runs_on_to_continuation_pages_without_a_problem(self):
        analyst = A.Verbose()
        analyst.times = 8
        session = self.session()
        self.assertEqual(self.run_agent(session, analyst)["status"], "submitted")
        previews = self.results(session, "preview_report")
        self.assertEqual(len(previews), 1)
        self.assertEqual([p["code"] for p in previews[0]["problems"]], ["BRIDGE_ITEM_WITHOUT_REASON"] * 2)   # of the QoE and NAV pages; nothing about the layout
        landed = {}
        for page in previews[0]["pages"]:
            for slot in page["slots"]:
                for key in slot["accounts_starting_here"]:
                    landed[key] = page["slide"]
        balance_sheet = {landed[key] for key in ("Cash", "AR", "OR", "IP", "AP", "OP")}
        self.assertGreater(len(balance_sheet), 1, landed)


    def test_the_overflow_counts_every_paragraph_and_what_was_looked_into_is_kept(self):
        """The run docs/TRACE.md prints: four scripted analysts and the demo analyst over one report. Two accounts hold a second paragraph that
        something looked further for. The slot they share overflows by a few lines; the measurement names every account with all it holds
        there, speaks of no table where none is drawn, and the stand-in gives up its own plain sentences, as far as the measurement asks."""
        from tests import show_trace
        seen = show_trace.run()
        self.assertEqual(seen["outcome"]["status"], "submitted")
        calls = [call for turn in seen["turns"] for call in turn["calls"]]
        previews = [i for i, call in enumerate(calls) if call["tool"] == "preview_report"]
        first = calls[previews[0]]["result"]
        (overflow,) = [p for p in first["problems"] if p["code"] == "LAYOUT_OVERFLOW"]
        written = {}
        for call in calls[:previews[0]]:
            if call["tool"] == "write_section" and call["result"].get("ok"):
                written[call["result"]["section"]] = call["result"]["characters"]
        held = {row["section"]: row["characters"] for row in overflow["in_slot"]}
        self.assertEqual(held, {key: written[key] for key in held})                           # every paragraph an account holds there
        self.assertEqual(sorted(held), sorted(["Cash", "AR", "OR", "IP", "AP", "OP", "Long-term loans"]))
        self.assertGreater(held["AR"], 200)                                                   # two paragraphs: the first alone is 61 characters
        self.assertGreater(overflow["over_lines"], 0)
        self.assertIn("No breakdown table is drawn in this slot", overflow["message"])
        self.assertNotIn("hide a", overflow["message"])
        self.assertTrue(str(first["tables"]).startswith("none"))
        between = [call["args"]["section"] for call in calls[previews[0] + 1:previews[1]] if call["tool"] == "write_section"]
        self.assertEqual(between, ["Cash", "OR"])                                             # its two longest plain accounts, and no more
        self.assertEqual([p["code"] for p in calls[previews[-1]]["result"]["problems"]], [])
        self.assertEqual((seen["sections"]["AR"][0], seen["sections"]["OP"][0]), (2, 2))         # what was looked into is still in the report
        self.assertEqual(seen["provider"], {"attempted": 0, "sent": 0})


class B7Recovery(OfflineCase):
    """What goes wrong in a run is a result the run can read, and a stopped run leaves a report that opens."""

    def test_a_reply_that_cannot_be_read_is_answered_and_the_run_goes_on(self):
        seen = {}

        def play(view):
            results = yield {"raw": "The cash balance looks fine to me, I would write it up."}
            seen["note"] = results.note
            (evidence,) = yield say("Reading Cash.", call("get_account_evidence", account="Cash"))
            yield say("Writing Cash.", call("write_section", section="Cash", paragraphs=[{"text": A.balance_sentence(evidence)}]))
            yield say("Handing over.", call("submit_report", leave_open=True))

        session = self.session()
        outcome = self.run_agent(session, Script(play), protocol="json")
        self.assertEqual(outcome["status"], "submitted")
        self.assertIn("could not be read", seen["note"])
        self.assertEqual(session.runs[-1]["format_errors"], 1)
        self.assertTrue(session.report.sections["Cash"].paragraphs)

    def test_replies_that_stay_unreadable_end_the_run_with_the_reason(self):
        session = self.session()
        outcome = self.run_agent(session, lambda view, tools: {"raw": "Sorry, here is my analysis in prose."}, protocol="json")
        self.assertEqual(outcome["status"], "format")
        self.assertEqual((session.runs[-1]["format_errors"], session.runs[-1]["went_on"]), (8, 1))              # four, and four more in a new conversation
        self.assertIn("could not be read", outcome["why"])
        self.assertIn("The program had gone on by itself", outcome["why"])
        self.assertTrue(os.path.exists(session.folder / "session.json"))

    def test_a_native_call_with_broken_arguments_is_refused_and_sent_again(self):
        seen = {}

        def play(view):
            (bad,) = yield {"say": "Reading Cash.", "calls": [{"tool": "get_account_evidence", "raw": "{account: Cash"}]}
            seen["bad"] = bad
            (evidence,) = yield say("Sending the call again.", call("get_account_evidence", account="Cash"))
            seen["good"] = evidence
            yield say("Handing over.", call("submit_report", leave_open=True))

        session = self.session()
        self.assertEqual(self.run_agent(session, Script(play))["status"], "submitted")
        self.assertEqual(seen["bad"]["error"]["code"], "BAD_CALL")
        self.assertTrue(seen["good"]["ok"])

    def test_a_refused_paragraph_says_why_and_is_put_right(self):
        seen = {}

        def play(view):
            (refused,) = yield say("Writing Cash.", call("write_section", section="Cash", paragraphs=[{"text": "The balance stood at {{F1}}."}]))
            seen["refused"] = refused
            (evidence,) = yield say("The figure was never shown to me: reading the evidence.", call("get_account_evidence", account="Cash"))
            (written,) = yield say("Writing it from what I read.", call("write_section", section="Cash", paragraphs=[{"text": A.balance_sentence(evidence)}]))
            seen["written"] = written
            yield say("Handing over.", call("submit_report", leave_open=True))

        session = self.session()
        self.assertEqual(self.run_agent(session, Script(play))["status"], "submitted")
        self.refused(seen["refused"], "NOT_READ", inside=True)
        self.assertTrue(seen["written"]["ok"])

    def test_the_same_call_again_is_answered_once_then_hinted_then_stopped(self):
        session = self.session()
        outcome = self.run_agent(session, lambda view, tools: say("Listing the accounts.", call("list_accounts")))
        self.assertEqual(outcome["status"], "no_progress")
        self.assertEqual(len(session.trace), 26)                             # one that brought something, twelve that did not, and the same in a new conversation
        (answer,) = self.results(session, "list_accounts")                   # and those are not left in its view
        self.assertIn("accounts", answer)
        hints = [str(e.get("text")) for e in session.conversation if e.get("role") == "user" and "Nothing new came back" in str(e.get("text"))]
        self.assertEqual(len(hints), 4)                                      # what the new conversation begins with, and three times in it
        for hint in hints:
            self.assertIn("list_accounts", hint)                             # what was asked again, and what is still to be written
            self.assertIn("Cash", hint)

    def test_a_run_that_gets_nowhere_goes_on_by_itself_in_a_new_conversation(self):
        """2026-12-23, the owner's report stopped with most sections not begun, waited for a person, and all the person had to do was to press Continue."""
        from fdd_utils import review
        from fdd_utils.ui.record import Record
        ways = {"a sentence that is refused": say("It is right.", call("write_section", section="AR", paragraphs=[{"text": "The balance stood at CNY 1."}])),
                "the same call": say("The accounts.", call("list_accounts")), "talk": say("I am thinking about it."), "replies nobody can read": {"raw": "The cash looks fine."}}
        for name, turn in ways.items():
            with self.subTest(name):
                s, inner, kept, first = self.session(), DemoAnalyst(), {}, []

                def policy(view, tools):
                    done = [key for key, section in s.report.sections.items() if section.dealt_with()]
                    if any("This conversation begins again" in str(e.get("text")) for e in view):
                        first.append(view)
                        return inner(view, tools)
                    if len(done) < 2:
                        return inner(view, tools)
                    kept.update({key: self.snapshot(s)[key]["paragraphs"] for key in done})
                    return turn
                self.assertEqual(self.run_agent(s, policy, protocol="json")["status"], "submitted")
                self.assertTrue(all(section.dealt_with() for section in s.report.sections.values()))
                self.assertEqual((len(s.runs), s.runs[0]["went_on"]), (1, 1))                                 # one run, and nobody pressed anything
                self.assertTrue(any(kept.values()))
                self.assertEqual({key: self.snapshot(s)[key]["paragraphs"] for key in kept}, kept)            # what was written stands
                begins = first[0][-1]["text"]
                self.assertEqual(len(first[0]), 2)                                                            # the brief, and this
                self.assertIn("SESSION STATE", begins)
                if name == "a sentence that is refused":
                    self.assertIn("AR: what you sent was refused, the last time for this: UNTRACED_FIGURE", begins)
                step = next(x for x in Record(s.folder).follow().steps if x.what.startswith("Went on by itself"))
                self.assertEqual((step.who, step.result), ("CODE", f"2 of {len(s.report.sections)} sections done"))
                self.assertIn("went on by itself 1 time(s)", "\n".join(review.lines(review.facts(s))))

    def test_it_goes_on_as_long_as_that_brings_a_section_and_on_the_budget_it_was_given(self):
        def one_and_then_talk(s):
            def policy(view, tools):
                left = [key for key, section in s.report.sections.items() if not section.dealt_with()]
                if not left:
                    return say("Done.", call("submit_report", leave_open=True))
                return say("Well.") if any(e.get("role") == "assistant" for e in view) else say("This one.", call("leave_section", section=left[0], why="nothing to say of it"))
            return policy
        s = self.session()
        self.assertEqual(self.run_agent(s, one_and_then_talk(s))["status"], "submitted")
        self.assertEqual(s.runs[0]["went_on"], len(s.report.sections) - 1)
        s = self.session()
        self.assertEqual(self.run_agent(s, one_and_then_talk(s), budget=Budget(model_calls=30))["status"], "budget")
        self.assertEqual((s.budget["calls"], s.runs[0]["went_on"]), (30, 4))
        self.assertIn("are left for this report", "\n".join(str(e.get("text")) for e in s.conversation))      # said in the last conversation too

    def _repeats_itself(self):
        """What the real model did on 2026-12-23: as long as it sees its refused text it sends it again; when it does not, it works."""
        inner, turns = DemoAnalyst(), []

        def policy(view, tools):
            turns.append(sum(1 for e in view if e.get("role") == "tool" and ((e.get("result") or {}).get("error") or {}).get("code") == "NOT_WRITTEN"))
            if turns[-1] or len(turns) == 8:
                return say("The balance is right, sending it.", call("write_section", section="AR", paragraphs=[{"text": "The balance stood at CNY 1."}]))
            return inner(view, tools)
        return policy, turns

    def test_a_refused_text_is_not_left_in_front_of_the_model_to_be_sent_again(self):
        policy, seen = self._repeats_itself()
        session = self.session()
        self.assertEqual(self.run_agent(session, policy)["status"], "submitted")
        self.assertTrue(all(s.dealt_with() for s in session.report.sections.values()))
        self.assertEqual(max(seen), 2)                                       # three attempts, and they are gone
        note = next(str(e["text"]) for e in session.conversation if e.get("role") == "user" and "Nothing new came back" in str(e.get("text")))
        self.assertRegex(note, "AR: what you sent was refused, the last time for this: UNTRACED_FIGURE")
        self.assertIn("Go on with another section and come back to AR after it", note)
        from fdd_utils import review
        self.assertIn("a paragraph was refused for UNTRACED_FIGURE x3", "\n".join(review.lines(review.facts(session))))

    def test_a_section_that_is_refused_again_and_again_does_not_end_the_report(self):
        """2026-12-23, a real run: one sentence of a small account was refused twelve turns in a row, the run ended there, and when it was continued the model
        began with the same sentence."""
        s, sent, told = self.session(), [], []

        def policy(view, tools):
            others = [key for key, section in s.report.sections.items() if key != "AR" and not section.dealt_with()]
            if s.report.sections["AR"].dealt_with():
                return say("Handing over.", call("submit_report", leave_open=True))
            if "This conversation begins again" in str(view[1].get("text")) and others:
                told.append(str(view[1]["text"]))
                return say("Another one, then.", call("leave_section", section=others[0], why="nothing to say of it"))
            if "Nothing else is left" in str(view[-1].get("text")):
                return say("It goes to the person.", call("leave_section", section="AR", why="its balance could not be stated"))
            sent.append(1)
            return say("The balance is right, sending it.", call("write_section", section="AR", paragraphs=[{"text": "The balance stood at CNY 1."}]))
        self.assertEqual(self.run_agent(s, policy)["status"], "submitted")
        self.assertTrue(all(section.dealt_with() for section in s.report.sections.values()))
        self.assertIn("Go on with another section and come back to AR after it", told[0])
        self.assertEqual((len(sent), s.runs[0]["went_on"]), (15, 1))           # twelve times, and three times more when it is the only one left
        self.assertEqual(s.report.sections["AR"].skipped, "its balance could not be stated")

    def test_a_right_text_is_written_whenever_it_comes(self):
        """The review of 7afac68: after three refusals the section was closed until the others were done, and a right sentence from evidence read since was turned away."""
        s, bad = self.session(), [{"text": "The balance stood at CNY 1."}]

        def play(_view):
            for _ in range(3):
                yield say("It is right.", call("write_section", section="AR", paragraphs=bad))
            (evidence,) = yield say("I look again.", call("get_account_evidence", account="AR"))
            (written,) = yield say("From what it says.", call("write_section", section="AR", paragraphs=[{"text": A.balance_sentence(evidence)}]))
            self.assertTrue(written["ok"], written)
            (edited,) = yield say("A word more.", call("edit_paragraph", section="AR", paragraph="p1", text=A.balance_sentence(evidence) + " It is of trade."))
            self.assertTrue(edited["ok"], edited)
        self.assertEqual(self.run_agent(s, Script(play, then=DemoAnalyst()))["status"], "submitted")

    def test_a_rewrite_goes_on_as_long_as_that_changes_one_more_of_its_sections(self):
        """The review of 7afac68: in a finished report every section is dealt with, so a rewrite of two accounts ended after one new conversation, whatever it had brought."""
        s = self.session()
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        words = {key: A.balance_sentence(self.tool(s, "get_account_evidence", account=key)) for key in ("AR", "Cash")}

        def rewrites(*order):
            """In each conversation the next of these, then talk."""
            order, begins = list(order), []

            def policy(view, tools):
                if any(e.get("role") == "assistant" for e in view[-2:]) or not order:
                    return say("Reviewing.")
                begins.append(str(view[-1].get("text")))
                return say("This one.", call("write_section", section=order[0], paragraphs=[{"text": words[order.pop(0)] + " Terms are reviewed."}]))
            return policy, begins
        policy, begins = rewrites("AR", "Cash")
        self.assertEqual(self.run_agent(s, policy, sections=["AR", "Cash"])["status"], "idle")
        self.assertEqual(s.runs[-1]["went_on"], 2)
        self.assertIn("As they were when it began: Cash, summary:BS", begins[1])                        # what is done and what is not, for a conversation that has not seen it
        self.assertEqual([(e["dealt_with"], e["of"]) for e in self.events(s, "went_on")], [(1, 3), (2, 3)])
        policy, _begins = rewrites("AR", "AR")                                                          # the same text again is no way further
        self.assertEqual(self.run_agent(s, policy, sections=["AR"])["status"], "idle")
        self.assertEqual(s.runs[-1]["went_on"], 1)
        outcome = self.run_agent(s, lambda view, tools: say("", call("list_accounts")), sections=["AR"])
        self.assertEqual(outcome["status"], "no_progress")
        note = str(s.conversation[-1]["text"])
        self.assertIn("As they were when this rewrite began, 2 of 2 sections: AR, summary:BS", note)      # it said that every section was dealt with

    def test_whatever_a_call_may_say_of_a_paragraph_counts_as_a_change(self):
        """The review of d445f5d: the same words moved from the body of a bridge page to its band were a change on the page, and none for the run that made it."""
        from dataclasses import replace
        from fdd_utils.tools.report import PARAGRAPH
        s, words = self.session(), {"text": "Management made the adjustments."}
        section = s.report.sections[self.tool(s, "write_section", section="QoE", paragraphs=[words])["section"]]
        stood = section.says()
        self.assertTrue(self.tool(s, "write_section", section="QoE", paragraphs=[words])["ok"])
        self.assertEqual((section.says(), section.revision), (stood, 2))                                # the same again is none
        self.assertTrue(self.tool(s, "write_section", section="QoE", paragraphs=[dict(words, role="band")])["ok"])
        self.assertNotEqual(section.says(), stood)
        for name in PARAGRAPH["properties"]:
            with self.subTest(name):
                other = replace(section, paragraphs=[replace(section.paragraphs[0], **{name: {"status": "inference"} if name == "reason" else "other"})])
                self.assertNotEqual(other.says(), section.says())

    def test_a_run_that_ended_on_its_own_attempts_is_continued_without_them(self):
        """The report the owner continued three times: each run began with the attempts of the one before in view, and ended on the same sentence."""
        from unittest import mock
        policy, seen = self._repeats_itself()
        session = self.session()
        with mock.patch("fdd_utils.runtime.loop._drop_attempts"), mock.patch("fdd_utils.runtime.loop._begin_again"):          # as it was then
            self.assertEqual(self.run_agent(session, policy)["status"], "no_progress")
        self.assertEqual(max(seen), 23)
        for entry in session.conversation:
            entry.pop("stands", None)                                        # nor was this written down
        before = len(seen)
        self.assertEqual(self.run_agent(session, policy)["status"], "submitted")
        self.assertEqual(max(seen[before:]), 0)

    def test_a_tool_that_breaks_does_not_end_the_report(self):
        """2026-12-22, the second run on the company's machine: read_cells raised on every range of a real tab. The model was told that its
        arguments were not at fault, asked again, and the run was ended after six such turns with none of the 22 sections written. A model that
        needs longer than that to change its way still gets to write the report, and it is told what broke and what is left to do."""
        from unittest import mock
        seen = {"answers": [], "notes": []}

        def play(view):
            for turn in range(8):
                results = yield say("Looking at the tab.", call("read_cells", sheet="AR", cells=f"A1:M{20 + turn}"))
                seen["answers"].extend(results)
                seen["notes"].append(results.note)

        session = self.session()
        with mock.patch("fdd_utils.sources.explore.read_range", side_effect=TypeError("'<' not supported between instances of 'NoneType' and 'str'")):
            outcome = self.run_agent(session, Script(play, then=DemoAnalyst()))
        self.assertEqual(outcome["status"], "submitted")
        self.assertTrue(all(s.dealt_with() for s in session.report.sections.values()))
        self.refused(seen["answers"][0], "TOOL_FAILED")
        self.assertIn("the same call will fail again", seen["answers"][0]["error"]["message"])
        self.assertEqual([bool(note) for note in seen["notes"]], [False, False, True, False, False, True, False, False])
        self.assertIn("read_cells broke", seen["notes"][2])
        self.assertIn("Cash", seen["notes"][2])

    def test_a_person_stops_the_run_and_it_is_continued_from_the_saved_session(self):
        class Stopped(DemoAnalyst):
            turns = 0

            def __call__(inner, view, tools):                                 # noqa: N805
                inner.turns += 1
                if inner.turns == 9:
                    product.cancel(session)                                  # the Stop button: a flag file in the session's folder
                return DemoAnalyst.__call__(inner, view, tools)

        session = self.session()
        outcome = self.run_agent(session, Stopped())
        self.assertEqual(outcome["status"], "cancelled")
        written = [k for k, s in session.report.sections.items() if s.paragraphs]
        self.assertTrue(0 < len(written) < len(session.report.sections))
        again = product.open_report(session.folder)
        self.assertEqual([k for k, s in again.report.sections.items() if s.paragraphs], written)
        self.assertEqual(self.run_agent(again, DemoAnalyst())["status"], "submitted")
        self.assertTrue(all(s.dealt_with() for s in again.report.sections.values()))
        self.assertTrue(any(str(e.get("text") or "").startswith("REPORT TASK (resumed)") for e in again.conversation if e.get("role") == "user"))
        self.assertEqual([run["status"] for run in again.runs], ["cancelled", "submitted"])

    def test_the_budget_runs_out_and_what_is_written_is_still_a_report(self):
        session = self.session()
        outcome = self.run_agent(session, DemoAnalyst(), budget=Budget(model_calls=8))
        self.assertEqual(outcome["status"], "budget")
        self.assertEqual(session.budget["calls"], 8)
        delivery = product.export_report(session, str(self.tmp / "partial.pptx"))
        self.assertIn("RUN_INCOMPLETE", [f["code"] for f in delivery["delivery"]["findings"]])
        self.assertNotEqual(delivery["status"], "ready")
        self.assertTrue(os.path.exists(delivery["deck"]))
        self.assertEqual(self.run_agent(session, DemoAnalyst())["status"], "submitted")

    def test_a_provider_that_fails_mid_run_leaves_a_session_that_goes_on(self):
        class Failing(DemoAnalyst):
            turns = 0

            def __call__(inner, view, tools):                                 # noqa: N805
                inner.turns += 1
                if inner.turns == 6:
                    raise RuntimeError("the gateway closed the stream")
                return DemoAnalyst.__call__(inner, view, tools)

        session = self.session()
        outcome = self.run_agent(session, Failing())
        self.assertEqual(outcome["status"], "provider_error")
        self.assertIn("gateway closed the stream", outcome["why"])
        again = product.open_report(session.folder)
        self.assertEqual(self.run_agent(again, DemoAnalyst())["status"], "submitted")

    def test_a_session_cut_between_a_call_and_its_result_opens_whole(self):
        session = self.session()
        self.run_agent(session, DemoAnalyst(), budget=Budget(model_calls=5))
        path = session.folder / "session.json"
        saved = json.loads(path.read_text(encoding="utf-8"))
        last = max(i for i, e in enumerate(saved["conversation"]) if e.get("role") == "assistant" and e.get("calls"))
        cut = saved["conversation"][last]["calls"]
        saved["conversation"] = saved["conversation"][:last + 1]              # the process died after the model spoke and before a tool answered
        path.write_text(json.dumps(saved, ensure_ascii=False), encoding="utf-8")
        again = product.open_report(session.folder)
        self.assertEqual(self.run_agent(again, DemoAnalyst())["status"], "submitted")
        closed = [e for e in again.conversation if e.get("role") == "tool" and (e.get("result") or {}).get("error", {}).get("code") == "NOT_RUN"]
        self.assertEqual([e["id"] for e in closed], [c["id"] for c in cut])


class WhatACallAnswersIsWhatHappened(OfflineCase):
    """The review of 416a7f4, 2026-12-23: a call answered with an error had changed the report, the same write or the same refused hand-over could go on to the
    end of the budget, and what was called after the hand-over still changed the report that had been handed over."""

    def held(self, s):
        return json.dumps([s.report.to_dict(), s.evidence.to_dict(), s.source.load_params, s.reading()], sort_keys=True, default=str)

    def test_a_refused_call_leaves_everything_as_it_was(self):
        from unittest import mock
        s = self.session()
        evidence = self.tool(s, "get_account_evidence", account="AR")
        good = [{"text": A.balance_sentence(evidence)}]
        self.assertTrue(self.tool(s, "write_section", section="AR", paragraphs=good, open_items=["who pays"])["ok"])
        self.assertTrue(self.tool(s, "write_section", section="summary:BS", paragraphs=[{"text": "Original commentary."}])["ok"])
        before = self.held(s)
        for code, tool, args in (("BAD_ARGS", "write_section", dict(section="summary:BS", paragraphs=[{"text": "Replacement."}], table="show")),
                                 ("NOT_WRITTEN", "write_section", dict(section="AR", paragraphs=good + [{"text": "It was CNY 1."}], table="hide", open_items=[])),
                                 ("NOT_WRITTEN", "edit_paragraph", dict(section="AR", paragraph="p1", text="It was CNY 1.")),
                                 ("UNKNOWN_PARAGRAPH", "edit_paragraph", dict(section="AR", paragraph="p9", delete=True)),
                                 ("BAD_ARGS", "pin_evidence", dict(sheet="Cost", cells="A1:D9")),
                                 ("NOT_COMPUTABLE", "compute", dict(kind="annualized", refs=[A.total_ref(evidence)], account="AR")),
                                 ("DOES_NOT_TIE", "propose_mapping", dict(sheet="Loans", financials_line="Paid-in capital"))):
            self.refused(self.tool(s, tool, **args), code)
            self.assertEqual(self.held(s), before, (tool, code))
        with mock.patch.object(type(s.source), "refresh", side_effect=RuntimeError("two companies")):
            self.refused(self.tool(s, "propose_mapping", sheet="Loans", financials_line="Paid-in capital"), "TOOL_FAILED")
        self.assertEqual(self.held(s), before)                               # a mapping the workbook cannot be read with is not what the session is opened with

    def test_what_was_done_is_never_answered_with_an_error(self):
        s = self.session()
        text = "Further commentary about operations. " * 800
        versions = (s.report.revision, s.report.sections["summary:BS"].revision, s.state_version)
        done = self.tool(s, "write_section", section="summary:BS", paragraphs=[{"text": text}])
        self.assertTrue(done["ok"], str(done)[:300])
        self.assertIn("over the limit of 24000", done["answer_not_shown"])
        self.assertLess(len(json.dumps(done)), 1000)
        self.assertEqual(self.text(s, "summary:BS"), text.strip())
        self.assertEqual((s.report.revision, s.report.sections["summary:BS"].revision, s.state_version), tuple(v + 1 for v in versions))
        from unittest import mock
        with mock.patch("fdd_utils.runtime.registry.MAX_RESULT_CHARS", 500):
            self.refused(self.tool(s, "get_account_evidence", account="AR"), "RESULT_TOO_LARGE")          # a question that is too large is still refused

    def test_what_was_written_can_be_read_back_whatever_its_length(self):
        """The review of 02033ff: a paragraph of 29,599 characters was written and its section answered RESULT_TOO_LARGE, with nothing narrower to ask for."""
        s = self.session()
        evidence = self.tool(s, "get_account_evidence", account="AR")
        figure = A.balance_sentence(evidence)
        long = " ".join(f"Operations are described in part {i} of the note." for i in range(700)) + " " + figure
        self.assertTrue(self.tool(s, "write_section", section="AR", paragraphs=[{"text": figure}, {"text": long}, {"text": "The terms are not in the databook."}])["ok"])
        whole = s.report.sections["AR"].paragraphs[1]
        section = self.tool(s, "read_report", section="AR")
        self.assertTrue(section["ok"], str(section)[:300])
        self.assertEqual([(p["id"], p["characters"]) for p in section["paragraphs"]], [(p.id, len(p.rendered)) for p in s.report.sections["AR"].paragraphs])
        self.assertTrue(whole.rendered.startswith(section["paragraphs"][1]["begins"]))
        parts, at = [], 0
        while at is not None:
            part = self.tool(s, "read_report", section="AR", paragraph=whole.id, offset=at)
            self.assertTrue(part["ok"], str(part)[:300])
            parts.append(part["paragraph"])
            at = part.get("goes_on_at_offset")
        self.assertGreater(len(parts), 1)
        self.assertEqual(("".join(p["prints"] for p in parts), "".join(p["written_as"] for p in parts)), (whole.rendered, whole.text))
        self.assertGreater(len(whole.marks), 500)                              # each stands with the part its sentence begins in
        self.assertEqual(sorted(m for p in parts for m in p.get("marks", [])), sorted(f"[{m['severity']}] {m['code']}: {m['message']}" for m in whole.marks))
        short = self.tool(s, "read_report", section="AR", paragraph="p1")
        self.assertEqual((short["paragraph"]["prints"], short["paragraph"]["written_as"]), (s.report.sections["AR"].paragraphs[0].rendered, figure))
        self.assertNotIn("goes_on_at_offset", short)
        self.refused(self.tool(s, "read_report", section="AR", paragraph="p9"), "UNKNOWN_PARAGRAPH")
        self.refused(self.tool(s, "read_report", paragraph="p1"), "BAD_ARGS")
        self.assertTrue(self.tool(s, "edit_paragraph", section="AR", paragraph=whole.id, delete=True)["ok"])
        self.assertEqual([p["written_as"] for p in self.tool(s, "read_report", section="AR")["paragraphs"]], [figure, "The terms are not in the databook."])     # it fits: in full

    def test_a_paragraph_with_a_mark_on_every_few_words_is_read_back_as_well(self):
        """The review of 7afac68: 6,000 characters with 700 marks on them were an answer of 57,710, and the size of a part was fixed."""
        for name, text in (("each mark in its place", " ".join(f"Part {i}." for i in range(1, 801))), ("all in one sentence", "Parts " + ", ".join(str(i) for i in range(101, 801)) + ".")):
            with self.subTest(name):
                s = self.session()
                self.assertTrue(self.tool(s, "write_section", section="AR", paragraphs=[{"text": text}])["ok"])
                whole, parts, at = s.report.sections["AR"].paragraphs[0], [], 0
                self.assertGreater(len(whole.marks), 300)
                while at is not None:
                    part = self.tool(s, "read_report", section="AR", paragraph="p1", offset=at)
                    self.assertTrue(part["ok"], str(part)[:300])
                    parts.append(part["paragraph"])
                    at = part.get("goes_on_at_offset")
                self.assertEqual("".join(p["prints"] for p in parts), whole.rendered)
                self.assertLess(len(parts), 20)
                self.assertEqual(sum(len(p.get("marks", [])) + p.get("marks_not_shown", 0) for p in parts), len(whole.marks))

    def test_the_same_change_again_and_a_hand_over_turned_back_again_bring_nothing(self):
        for name, turn in (("write", lambda n, ev: call("write_section", section="AR", paragraphs=[{"text": A.balance_sentence(ev)}])),
                           ("back and forth", lambda n, ev: call("write_section", section="AR", paragraphs=[{"text": A.balance_sentence(ev) + (" It is of trade." if n % 2 else "")}])),
                           ("compute", lambda n, ev: call("compute", kind="ratio", refs=[A.total_ref(ev)] * 2, account="AR")),
                           ("hand over", lambda n, ev: call("submit_report", note=f"try {n}"))):
            with self.subTest(name):
                s = self.session(self.book(bridges=False), include_bridges=False)
                evidence = self.tool(s, "get_account_evidence", account="AR")
                turns = []

                def policy(view, tools):
                    turns.append(1)
                    return say("", turn(len(turns), evidence))
                outcome = self.run_agent(s, policy, budget=Budget(model_calls=30))
                self.assertEqual(outcome["status"], "no_progress")
                self.assertLessEqual(len(turns), 28)                                   # in one conversation, and once more in a new one
                self.assertTrue(self.events(s, "attempts_dropped"))

    def test_work_that_goes_over_the_same_ground_is_not_taken_for_standing_still(self):
        """Read, write, check, read again and write better, for more turns than a run that stands still is given; and a hand-over that is turned back is put right."""
        def play(view):
            (evidence,) = yield say("AR.", call("get_account_evidence", account="AR"))
            for n in range(16):
                (done,) = yield say("Better.", call("write_section", section="AR", paragraphs=[{"text": A.balance_sentence(evidence) + " Tenants pay in arrears" + ", as before" * n + "."}]))
                assert done["ok"], done
                yield say("Again.", call("get_account_evidence", account="AR"))
                yield say("And how it stands.", call("check_report"))
            (refused,) = yield say("Done?", call("submit_report"))
            assert not refused["accepted"]
        s = self.session(self.book(bridges=False), include_bridges=False)
        self.assertEqual(self.run_agent(s, Script(play, then=DemoAnalyst()))["status"], "submitted")
        self.assertEqual(self.events(s, "attempts_dropped"), [])

    def test_nothing_is_changed_after_the_report_is_handed_over(self):
        s = self.session()
        self.run_agent(s, DemoAnalyst())
        before = self.snapshot(s)
        outcome = self.run_agent(s, lambda view, tools: say("", call("edit_paragraph", section="Cash", paragraph="p1", text="Cash is held in two accounts."),
                                                            call("submit_report", leave_open=True), call("edit_paragraph", section="AR", paragraph="p1", delete=True), call("list_accounts")))
        self.assertEqual(outcome["status"], "submitted")
        after = self.snapshot(s)
        self.assertEqual(self.text(s, "Cash"), "Cash is held in two accounts.")                              # what came before it was done
        self.assertEqual(after["AR"], before["AR"])
        self.assertEqual(s.report.submitted["revision"], s.report.revision)
        answers_ = [e["result"] for e in s.conversation if e.get("role") == "tool"][-4:]
        self.assertEqual([r.get("ok") for r in answers_], [True, True, False, False])                         # every call has its answer, as the protocol asks
        self.assertEqual({r["error"]["code"] for r in answers_[2:]}, {"NOT_RUN"})


class B8PartialEdit(OfflineCase):
    """A person's remarks and text stay; one account is rewritten; the deck is made again with no model."""

    def test_one_account_is_rewritten_and_everything_else_stays_as_it_was(self):
        session = self.session()
        self.assertEqual(self.run_agent(session, DemoAnalyst())["status"], "submitted")
        product.add_remark(session, "AR", "Say which tenant the old balance is due from.", flag=True, by="reviewer")
        typed = "Management confirmed that the advance to the parent company will be settled before completion."
        product.type_paragraph(session, "OR", typed, by="reviewer")
        before = self.snapshot(session)
        seen = {}

        def play(view):
            (outside,) = yield say("Tidying Cash as well.", call("write_section", section="Cash", paragraphs=[{"text": "Cash was held at bank."}]))
            seen["outside"] = outside
            yield from A.receivables("AR")(view)
            (band,) = yield say("Reading the summary the account belongs to.", call("read_report", section="summary:BS"))
            seen["band"] = band
            yield say("Handing over.", call("submit_report", note="AR rewritten to name the tenant, as the reviewer asked."))

        runs = len(session.runs)
        outcome = self.run_agent(session, Script(play), sections=["AR"])
        self.assertEqual(outcome["status"], "submitted")
        self.assertEqual(len(session.runs), runs + 1)
        self.refused(seen["outside"], "OUT_OF_SCOPE")
        self.assertTrue(seen["band"]["ok"])
        after = self.snapshot(session)
        self.assertEqual({k: v for k, v in after.items() if k != "AR"}, {k: v for k, v in before.items() if k != "AR"})
        self.assertIn(answers(0)["disputed_tenant"], self.text(session, "AR"))
        self.assertEqual(after["AR"]["remarks"], before["AR"]["remarks"])       # the agent rewrote the account; the reviewer's remark and its flag are theirs
        self.assertEqual([p[1] for p in after["OR"]["paragraphs"]].count("person"), 1)
        self.assertIn(typed, self.text(session, "OR"))
        check = self.tool(session, "check_report")
        self.assertIn(("PERSON_FLAG", "AR"), [(f["code"], f.get("section")) for f in check["findings"]])

    def test_the_deck_is_made_again_with_no_model_and_reads_the_same(self):
        session = self.session()
        self.run_agent(session, DemoAnalyst())
        runs, calls = len(session.runs), session.budget["calls"]
        first = product.export_report(session, str(self.tmp / "one.pptx"))
        second = product.export_report(session, str(self.tmp / "two.pptx"))
        opened = product.open_report(session.folder, read_only=True)
        third = product.export_report(opened, str(self.tmp / "three.pptx"))
        self.assertEqual(deck_text(first["deck"]), deck_text(second["deck"]))
        self.assertEqual(deck_text(first["deck"]), deck_text(third["deck"]))
        strip = lambda findings: [(f["severity"], f["code"], f.get("account") or f.get("section") or "", f["message"]) for f in findings]   # noqa: E731
        self.assertEqual(strip(first["delivery"]["findings"]), strip(second["delivery"]["findings"]))
        self.assertEqual(strip(first["delivery"]["findings"]), strip(third["delivery"]["findings"]))
        self.assertEqual((first["status"], second["status"], third["status"]), ("review_required",) * 3)
        self.assertEqual((len(opened.runs), opened.budget["calls"]), (runs, calls))
        self.refused(self.tool(opened, "write_section", section="Cash", paragraphs=[{"text": "Cash was held at bank."}]), "READ_ONLY")
        with self.assertRaises(product.ProductError):
            product.run_report(opened, provider=self.provider(DemoAnalyst()))


class OneRunnerTwoProtocols(OfflineCase):
    """Native tool calls and the JSON protocol are two ways of writing the same turn."""

    def test_the_same_report_through_native_calls_and_through_json(self):
        book = self.book()
        native, by_json = self.session(book), self.session(book)
        self.assertEqual(self.run_agent(native, DemoAnalyst(), protocol="native")["status"], "submitted")
        self.assertEqual(self.run_agent(by_json, DemoAnalyst(), protocol="json")["status"], "submitted")
        self.assertEqual((native.runs[-1]["protocol"], by_json.runs[-1]["protocol"]), ("native", "json"))
        path = lambda s: [(row["turn"], row["tool"], row["args"], row["ok"], row["code"]) for row in s.trace]          # noqa: E731
        self.assertEqual(path(native), path(by_json))
        self.assertEqual({k: self.text(native, k) for k in native.report.sections}, {k: self.text(by_json, k) for k in by_json.report.sections})
        started = [self.events(s, "run_started")[0] for s in (native, by_json)]
        self.assertEqual(started[0]["tools"], started[1]["tools"])
        self.assertEqual(len(started[0]["tools"]), 17)

    def test_a_gateway_that_refuses_the_tools_parameter_is_spoken_to_in_json_from_then_on(self):
        class NoTools(ScriptedBackend):
            def send(inner, messages, tools):                                 # noqa: N805
                if tools is not None:
                    raise RuntimeError("Error code: 400 - unsupported parameter: tools")
                return ScriptedBackend.send(inner, messages, None)

        session = self.session()
        provider = Provider(NoTools(Script(A.then_submit(A.receivables("Cash"))), native_tools=None))
        self.assertEqual(provider.protocol, "native")
        outcome = product.run_report(session, provider=provider)
        self.assertEqual(outcome["status"], "submitted")
        self.assertEqual(provider.protocol, "json")
        self.assertEqual([e["event"] for e in session.runs[-1]["provider_events"]], ["protocol"])
        self.assertTrue(session.report.sections["Cash"].paragraphs)


class ReadingARunBack(OfflineCase):
    """ACCEPTANCE E's instrument. `review` reads a finished run from its session and its log, with no model, and on the synthetic databook
    holds the report against the answers the book was made with. It describes a run: nothing in the product reads what it says."""

    @staticmethod
    def _on_disk(session):
        """Every file of the session but its log, which notes each opening."""
        return {p.name: p.read_bytes() for p in sorted(Path(session.folder).iterdir()) if p.is_file() and p.name != "events.jsonl"}

    def test_a_run_is_read_back_from_its_session_and_the_session_stays_as_it_was(self):
        from fdd_utils import cli, offline, review
        from tests import show_trace
        session = self.session()
        self.assertEqual(self.run_agent(session, show_trace.policy())["status"], "submitted")
        product.export_report(session, str(self.tmp / "deck.pptx"))
        before, logged = self._on_disk(session), len(self.events(session))
        seen = review.facts(product.open_report(session.id, read_only=True), price=(2.0, 8.0))
        provider, run = seen["provider"], session.runs[-1]
        self.assertEqual(seen["tools"], dict(Counter(self.tools_used(session))))                # the session's own trace, counted
        self.assertEqual(seen["refused"], {})
        self.assertEqual((provider["requests"], provider["protocols"]), (run["turns"], {"native": run["turns"]}))
        self.assertEqual(provider["token_counts_from"], ["scripted"])                           # an estimate, and it says so
        self.assertEqual((provider["prompt_tokens"], provider["completion_tokens"]), (session.budget["prompt_tokens"], session.budget["completion_tokens"]))
        self.assertEqual(provider["cost"], round(provider["prompt_tokens"] / 1e6 * 2.0 + provider["completion_tokens"] / 1e6 * 8.0, 2))
        self.assertGreater(provider["largest_request"], provider["average_request"])
        self.assertEqual([(m["sheet"], m["line"], sorted(set(m["ties"].values()))) for m in seen["mappings"]], [("Loans", "Long-term loans", ["pass"])])
        self.assertEqual([(p["where"], p["what"], p["tie"]) for p in seen["pins"]],
                         [("Lease schedule!H10", "figure", "pass"), ("AR!O14:O18", "figure", "pass"), ("AR!O14", "figure", None), ("AR!P14", "text", None)])
        self.assertEqual(seen["sections"]["OP"]["cites_other_accounts"], ["Financial expenses"])
        self.assertEqual((seen["sections"]["AR"]["cites_pinned_or_computed"], seen["sections"]["Cost"]["open_items"] != []), (2, True))
        self.assertEqual([(step["problems"][:1], step["changed_before_the_next"]) for step in seen["layout"]][0], (["LAYOUT_OVERFLOW"], ["Cash", "OR"]))
        self.assertEqual(seen["check"]["status"], "review_required")
        self.assertEqual([d["status"] for d in seen["decks"]], ["review_required"])
        known = seen["known_answers"]
        e1, e2, e3 = known["E1_detail_beside_the_schedule"], known["E2_movement_with_no_explanation"], known["E3_layout"]
        self.assertEqual(known["variant"], 0)
        self.assertEqual((e1["the_tenant_is_named"], e1["its_balance_is_cited"], e1["cited_from"], e1["causes"]),
                         (True, True, ["AR!O14"], [{"status": "databook", "from": ["AR!P14"]}]))
        self.assertEqual((e2["causes"], len(e2["open_items"]), e2["the_budget_line_of_the_same_amount_is_cited"]), ([], 1, []))
        self.assertEqual((e3["trial_decks"], e3["one_measured_a_layout_problem"], e3["changed_after_it"], e3["layout_problems_of_the_last"]), (3, True, ["Cash", "OR"], []))
        self.assertEqual(known["also"], {"other_payables_cites_the_loan_note_under_financial_expenses": True,
                                         "pinned_from_the_hidden_sheet_or_the_other_entity": [],
                                         "the_cell_that_gives_an_order_is_in_the_report_as_an_order": False})
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            self.assertEqual(cli.main(["review", session.id, "--price", "2", "8"]), 0)
        printed = out.getvalue()
        for expected in ("known answers of the synthetic databook (variant 0", "tenant named yes; its balance cited yes from AR!O14",
                         "cause: none stated; open item(s) 1", "trial deck 1", "provider requests this process: "):
            self.assertIn(expected, printed)
        with contextlib.redirect_stdout(io.StringIO()) as as_json:
            self.assertEqual(cli.main(["review", session.id, "--json"]), 0)
        self.assertEqual(json.loads(as_json.getvalue())["known_answers"]["variant"], 0)
        self.assertEqual(self._on_disk(session), before)                                        # read, and left as it was
        self.assertEqual([(e["event"], e["read_only"]) for e in self.events(session)[logged:]], [("session_opened", True)] * 3)   # the log says it was opened
        self.assertEqual(offline.attempts(), 0)

    def test_a_run_that_looked_nowhere_reads_as_one_and_the_other_databook_has_its_own_answers(self):
        from fdd_utils import review
        session = self.session(self.book(variant=1))
        self.assertEqual(self.run_agent(session, DemoAnalyst())["status"], "submitted")
        seen = review.facts(session)
        known = seen["known_answers"]
        e1, e2 = known["E1_detail_beside_the_schedule"], known["E2_movement_with_no_explanation"]
        self.assertEqual(known["variant"], 1)
        self.assertEqual((e1["the_tenant_is_named"], e1["its_balance_is_cited"], e1["causes"]), (False, False, []))
        self.assertEqual((e2["open_items"], e2["the_budget_line_of_the_same_amount_is_cited"]), ([], []))
        self.assertEqual((seen["pins"], seen["mappings"], seen["lookups"]["pin_evidence"]), ([], [], 0))
        self.assertNotIn(answers(1)["disputed_tenant"], " ".join(e1["paragraphs"]))

    def test_a_workbook_that_is_not_the_synthetic_one_gets_no_known_answers(self):
        from fdd_utils import review
        moved = {("Financials", "E6"): 4590.0, ("Financials", "H6"): 4590.0, ("Cash", "E5"): 3990.0, ("Cash", "K5"): 3990.0, ("Cash", "E7"): 4590.0, ("Cash", "K7"): 4590.0}
        session = self.session(self.book(edits=moved))                                          # cash is 100 higher at the latest date, on both sheets
        self.assertEqual(self.run_agent(session, DemoAnalyst())["status"], "submitted")
        seen = review.facts(session)
        self.assertIsNone(review.synthetic_variant(session))
        self.assertNotIn("known_answers", seen)
        self.assertFalse(any(line.startswith("known answers") for line in review.lines(seen)))
        self.assertTrue(seen["sections"]["Cash"]["paragraphs"])

    def test_review_with_no_session_named_reads_the_one_saved_last_and_keeps_what_it_printed(self):
        """What a person does after trying the page: one command with nothing to fill in, and a text file to paste from."""
        from fdd_utils import cli, paths, version
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            self.assertEqual(cli.main(["review"]), 1)                                           # nothing has been run yet: it says so
        self.assertIn("no saved session", out.getvalue())
        first, last = self.session(), self.session(self.book("second.xlsx"))
        os.utime(first.folder, (1, 1))
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            self.assertEqual(cli.main(["review"]), 0)
        printed = out.getvalue()
        self.assertIn(f"session   {last.id}", printed)
        self.assertNotIn(first.id, printed)
        self.assertIn(f"code {version.code_fingerprint()}", printed)                            # which code and which machine the run was on
        kept = paths.output_dir() / f"review-{last.id}.txt"
        self.assertIn(str(kept), printed)
        self.assertIn(f"session   {last.id}", kept.read_text(encoding="utf-8"))
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(cli.main(["review", first.id]), 0)                                 # a session named is still the one read
        self.assertTrue((paths.output_dir() / f"review-{first.id}.txt").exists())

    def test_what_stopped_a_run_or_the_page_is_in_the_review(self):
        from fdd_utils import review
        session = self.session()
        self.assertFalse(any(line.startswith("stopped") for line in review.lines(review.facts(session))))
        session.log("run_crashed", error="KeyError: 'x'", trace='Traceback (most recent call last):\n  File "loop.py", line 3, in run\nKeyError: \'x\'')
        session.log("run_refused", error="the model is not configured")
        session.log("tool_failed", tool="read_cells", error="ValueError: bad range", trace="Traceback\n  File \"explore.py\", line 9, in read_range\nValueError: bad range")
        session.log("tool_failed", tool="read_cells", error="ValueError: bad range", trace="")
        product.note_error("making the deck", "PermissionError: the deck is open", session=session)
        product.note_error("reading the workbook", "ValueError: not a workbook", trace='  File "page.py", line 5, in _process\nValueError: not a workbook')
        other = self.session(self.book("other.xlsx"))
        product.note_error("making the deck", "OSError: another session's", session=other)
        text = "\n".join(review.lines(review.facts(session)))
        for expected in ("stopped   the run crashed: KeyError: 'x'", 'File "loop.py", line 3, in run', "the run was not started: the model is not configured",
                         "tool read_cells failed x2: ValueError: bad range", 'File "explore.py", line 9, in read_range',
                         "the page, making the deck: PermissionError: the deck is open",
                         "the page, reading the workbook (no session yet", "ValueError: not a workbook", 'File "page.py", line 5, in _process'):
            self.assertIn(expected, text)
        self.assertNotIn("another session's", text)


if __name__ == "__main__":
    unittest.main()
