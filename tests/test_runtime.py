"""The runtime in small: how a reply is read, how a call is checked, what the model is shown of a long session, what a figure prints as,
and what stops a provider from being reached offline. Each of these is one part; the behaviour tests run them together."""
from __future__ import annotations

import contextlib
import io
import json
import os
import threading
import time
import types
import unittest
from pathlib import Path
from unittest import mock

from tests import analysts as A
from tests.support import OfflineCase, Script, call, hide, say

from fdd_utils import offline, paths, product
from fdd_utils.demo.databook import ENTITY
from fdd_utils.report import handles as H
from fdd_utils.runtime import budget as budgets
from fdd_utils.runtime import context as C
from fdd_utils.runtime.budget import Budget, pause
from fdd_utils.runtime import loop
from fdd_utils.runtime import provider as P
from fdd_utils.runtime.provider import parse_json_reply
from fdd_utils.runtime.registry import obj, validate
from fdd_utils.runtime.scripted import DemoAnalyst
from fdd_utils.tools import build_registry


class ReadingAReply(unittest.TestCase):
    def test_a_json_action_object_is_found_inside_what_a_model_wraps_it_in(self):
        text = 'Sure:\n```json\n{"say": "a {brace} in text", "calls": [{"tool": "read_cells", "args": {"sheet": "AR", "cells": "A1:B2"}}]}\n```\nthanks'
        self.assertEqual(parse_json_reply(text), ("a {brace} in text", [{"tool": "read_cells", "args": {"sheet": "AR", "cells": "A1:B2"}}], ""))
        self.assertEqual(parse_json_reply('{"say": "nothing to call"}'), ("nothing to call", [], ""))

    def test_what_is_not_an_action_object_is_said_to_be_unreadable(self):
        for text in ("I will now read the report.", "[1, 2]", '{"say": "cut", "calls": [{"tool": "write_section", "args": {"section": "Cash"'):
            _say, calls, error = parse_json_reply(text)
            self.assertEqual(calls, [])
            self.assertIn("no JSON object", error)
        self.assertEqual(parse_json_reply('{"say": "x", "calls": "read_report"}')[2], "`calls` is not a list")
        _say, calls, error = parse_json_reply('{"say": "x", "calls": [{"tool": "read_cells", "args": "A1"}]}')
        self.assertEqual((error, calls[0]["tool"], calls[0]["raw"]), ("", "read_cells", "A1"))
        self.assertIn("not JSON", calls[0]["error"])


class CheckingACall(unittest.TestCase):
    schema = obj({"sheet": {"type": "string"}, "row": {"type": "integer"}, "total": {"type": "boolean"}, "refs": {"type": "array", "items": {"type": "string"}},
                  "kind": {"type": "string", "enum": ["sum", "share"]}}, ["sheet"])

    def test_a_value_of_the_wrong_json_type_is_read_as_what_was_meant(self):
        self.assertEqual(validate(self.schema, {"sheet": "AR", "row": "7", "total": "true", "refs": "F1"}),
                         ({"sheet": "AR", "row": 7, "total": True, "refs": ["F1"]}, ""))
        self.assertEqual(validate(self.schema, {"sheet": "AR", "row": 7.0})[0]["row"], 7)

    def test_what_cannot_be_read_is_refused_with_what_the_tool_takes(self):
        self.assertEqual(validate(self.schema, {"row": 3})[1], "missing argument(s): sheet")
        self.assertEqual(validate(self.schema, {"sheet": "AR", "colour": "red"})[1], "unknown argument(s) colour; this takes: sheet, row, total, refs, kind")
        self.assertEqual(validate(self.schema, {"sheet": "AR", "row": "seven"})[1], "row must be a whole number")
        self.assertEqual(validate(self.schema, {"sheet": "AR", "row": 7.5})[1], "row must be a whole number")
        self.assertEqual(validate(self.schema, {"sheet": "AR", "kind": "mean"})[1], "kind must be one of sum, share")

    def test_every_tool_has_a_description_and_a_closed_schema(self):
        registry = build_registry()
        self.assertEqual(len(registry.names()), 17)
        for schema in registry.schemas(None):
            function = schema["function"]
            self.assertGreater(len(function["description"]), 40, function["name"])
            self.assertEqual(function["parameters"]["type"], "object", function["name"])
            self.assertIs(function["parameters"].get("additionalProperties"), False, function["name"])


class WhatAFigurePrints(unittest.TestCase):
    def test_house_amounts_in_english_and_chinese(self):
        table = [(1_520_000_000, "CNY1.52 billion", "15.20亿元"), (157_000_000, "CNY157.0 million", "1.57亿元"), (26_240_000, "CNY26.24 million", "2,624.0万元"),
                 (4_490_000, "CNY4.49 million", "449.0万元"), (999_500, "CNY1.00 million", "100.0万元"), (598_000, "CNY598k", "59.8万元"), (950, "CNY950", "950元")]
        for yuan, english, chinese in table:
            self.assertEqual((H.english_amount(yuan), H.chinese_amount(yuan)), (english, chinese), yuan)
        self.assertEqual((H.money(-1_260_000, False), H.money(-1_260_000, True)), ("negative CNY1.26 million", "负126.0万元"))
        self.assertEqual(H.money(-1_260_000, False, signed=False), "CNY1.26 million")

    def test_a_period_is_worded_by_what_the_figure_is(self):
        self.assertEqual(H.period_label("2024-09-30", flow=False, chinese=False), "30 September 2024")
        self.assertEqual(H.period_label("2024-09-30", flow=True, chinese=False, months=9), "the 9 months ended 30 September 2024")
        self.assertEqual(H.period_label("2023-12-31", flow=True, chinese=False, months=12), "FY2023")
        self.assertEqual(H.period_label("2024-09-30", flow=True, chinese=True, months=9), "2024年1-9月")
        self.assertEqual(H.period_label("2023-12-31", flow=True, chinese=True, months=12), "2023年度")

    def test_a_handle_is_a_ref_with_forms_and_anything_else_is_named(self):
        found = H.parse("A {{F3}}, {{ AR:F11 | abs }}, {{D2|up,pct}}, {{D2|up|pct}}, {{bad ref}} and {{F3|loud}}.")
        self.assertEqual([(h.account, h.ref, h.forms) for h in found[:4]], [("", "F3", []), ("AR", "F11", ["abs"]), ("", "D2", ["up", "pct"]), ("", "D2", ["up", "pct"])])
        self.assertIn("is not a ref", found[4].problem)
        self.assertIn("unknown form 'loud'", found[5].problem)

    def test_a_movement_prints_its_own_direction_and_refuses_the_other(self):
        rise = {"cite": "Cash:D1", "kind": "movement", "dkind": "movement", "value": 90_000.0, "pct": 0.0267, "measure": "money", "formula": "3,460 - 3,370", "raw": "{{D1}}"}
        self.assertEqual(H.render_one(rise, [], False), "an increase of CNY90k")
        self.assertEqual(H.render_one(rise, ["up"], False), "CNY90k")
        self.assertEqual(H.render_one(rise, ["pct"], True), "增长2.7%")
        with self.assertRaises(H.RenderError) as refused:
            H.render_one(rise, ["down"], False)
        self.assertEqual(refused.exception.code, "WRONG_DIRECTION")
        with self.assertRaises(H.RenderError) as refused:
            H.render_one({**rise, "pct": 14.2}, ["pct"], False)
        self.assertEqual(refused.exception.code, "NO_PERCENT")                 # over 1,000% on a small base says nothing: the two amounts do


class WhatTheReportMaySpend(unittest.TestCase):
    def test_a_budget_stops_on_calls_tokens_or_time_and_warns_once(self):
        budget = Budget(model_calls=10, tokens=1000, minutes=60)
        self.assertEqual(budget.exhausted(), "")
        for _ in range(8):
            budget.spend({"prompt_tokens": 10, "completion_tokens": 5})
        self.assertIn("about 2 model calls", budget.nearly_out())
        self.assertEqual(budget.nearly_out(), "")                              # said once
        budget.spend({"prompt_tokens": 900, "completion_tokens": 0})
        self.assertIn("1,000 tokens are used", budget.exhausted())
        self.assertEqual({k: budget.to_dict()[k] for k in ("calls", "prompt_tokens", "completion_tokens", "max_calls")},
                         {"calls": 9, "prompt_tokens": 980, "completion_tokens": 40, "max_calls": 10})
        self.assertIn("10 model calls are used", Budget(model_calls=10, spent={"calls": 10}).exhausted())
        self.assertIn("minutes are used", Budget(minutes=1, spent={"seconds": 61}).exhausted())

    def test_the_defaults_are_room_for_a_whole_report_and_config_sets_its_own(self):
        self.assertEqual((Budget().max_calls, Budget().max_tokens, Budget().max_seconds), (200, 12_000_000, 3600.0))
        own = Budget.from_config({"agent": {"budget": {"model_calls": 40, "minutes": 15}}})
        self.assertEqual((own.max_calls, own.max_tokens, own.max_seconds), (40, 12_000_000, 900.0))


class ALongSession(OfflineCase):
    def test_old_results_leave_the_models_view_and_what_they_showed_stays_citable(self):
        s = self.session()
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        whole = C.size(s.conversation)
        results = [e for e in s.conversation if e.get("role") == "tool"]
        self.assertGreater(len(results), 20)
        dropped = C.compact(s.conversation, s, limit=int(whole * 0.5))
        self.assertGreater(dropped, 0)
        self.assertLess(C.size(s.conversation), whole)
        kept = [e for e in s.conversation if e.get("role") == "tool" and not e.get("compacted")]
        self.assertGreaterEqual(len(kept), C.KEEP_RECENT)
        gone = next(e for e in s.conversation if e.get("compacted"))
        self.assertIn("Call it again if you need what it said", gone["result"]["dropped_from_view"])
        digest = s.conversation[-1]
        self.assertTrue(digest.get("digest"))
        self.assertIn("SESSION STATE", digest["text"])
        self.assertIn("Accounts whose evidence you have read", digest["text"])
        self.assertEqual(s.conversation[0]["role"], "system")                  # the brief and the task are never dropped
        self.assertTrue(s.conversation[1]["text"].startswith("REPORT TASK"))
        # a ref shown before the compaction is still a ref the report may cite: the ledger remembers, not the conversation
        cash = self.tool(s, "write_section", section="Cash", paragraphs=[{"text": "The balance stood at {{F11}}."}])
        self.assertTrue(cash["ok"], cash)
        # and every result is still on disk in full
        self.assertEqual(len(self.events(s, "tool")), len(s.trace))

    def test_a_run_that_outgrows_its_room_goes_on_and_ends_the_same(self):
        small = self.session()
        config = self.tmp / "config.yml"
        config.write_text("agent:\n  context_tokens: 6000\n", encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        self.assertEqual(self.run_agent(small, DemoAnalyst())["status"], "submitted")
        self.assertTrue(self.events(small, "context_compacted"))
        self.assertTrue(all(sec.dealt_with() for sec in small.report.sections.values()))
        self.assertEqual(product.export_report(small, str(self.tmp / "small.pptx"))["status"], "review_required")

    def test_the_room_is_held_to_what_the_provider_counts(self):
        """2026-12-23: the limit was 60,000, the provider counted 68,684 in one request, and nothing had been taken out: figures and cell addresses are more
        tokens than the estimate says, and the tools' schemas were in no count of ours."""
        config = self.tmp / "config.yml"
        config.write_text("agent:\n  context_tokens: 16000\n", encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        s, counted = self.session(), []
        provider = self.provider(DemoAnalyst())
        send = provider.backend.send

        def counts_more(messages, tools):
            reply = send(messages, tools)
            reply["prompt_tokens"] = int(reply["prompt_tokens"] * 1.3) + 3500
            counted.append(reply["prompt_tokens"])
            return reply
        provider.backend.send = counts_more
        self.assertEqual(product.run_report(s, provider=provider)["status"], "submitted")
        self.assertTrue(self.events(s, "context_compacted"))
        self.assertGreater(max(counted), 12_000)                               # the run did fill its room
        self.assertLess(max(counted), 16_000 * 1.05)                           # what the last turn brought in is an estimate until it is counted


    def room(self, tokens):
        config = self.tmp / "config.yml"
        config.write_text(f"agent:\n  context_tokens: {tokens}\n", encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)

    def sizes(self, session, policy, calls=30, protocol="native"):
        """What each request of a run was by the provider's count, with this policy in the model's place, and how the run ended."""
        outcome = self.run_agent(session, policy, protocol=protocol, budget=Budget(model_calls=calls))
        return [e["usage"]["prompt_tokens"] for e in self.events(session, "model")], outcome

    def test_long_replies_that_call_nothing_do_not_fill_the_room(self):
        """The review of 416a7f4: only old tool results were ever taken out, so five such replies went to 21,558 tokens of 12,000."""
        self.room(12000)
        s = self.session()
        seen, _outcome = self.sizes(s, lambda view, tools: say("Review the workbook and underlying evidence. " * 400), calls=5)
        self.assertEqual(len(seen), 5)
        self.assertLessEqual(max(seen), 12000 * 1.05)                          # what the last turn brought in is an estimate until it is counted
        self.assertIn("Review the workbook", s.conversation[2]["text"])        # its beginning stays
        self.assertTrue(self.events(s, "context_compacted"))

    def test_the_answers_of_one_turn_that_do_not_fit_together_are_asked_for_again(self):
        self.room(7700)                                                        # the tools are 3,700 of it: the stand-in counts them in the json protocol, as a provider does
        s = self.session()
        asked = [call("get_account_evidence", account=a) for a in ("Cash", "AR", "IP", "OP", "AP", "Cost", "Sales", "Loans") if a in s.report.sections]
        turns = []

        def policy(view, tools):
            turns.append(view)
            return say("All at once.", *asked) if len(turns) == 1 else say("Alone.", asked[0]) if len(turns) == 2 else say("Stop.", call("submit_report", leave_open=True))
        seen, outcome = self.sizes(s, policy, protocol="json")
        self.assertEqual(outcome["status"], "submitted")
        self.assertLessEqual(max(seen), 7700 * 1.05)
        told = [e["result"].get("dropped_from_view", "") for e in turns[1] if e.get("role") == "tool"]
        self.assertTrue(any("did not fit in one request with the other answers of this turn" in line for line in told), told)
        self.assertIn("totals", [e for e in turns[2] if e.get("role") == "tool"][-1]["result"])               # by itself it is there in full

    def test_a_session_whose_own_calls_fill_the_room_begins_again_and_is_finished(self):
        self.room(7000)
        s, inner, long = self.session(), DemoAnalyst(), "Nothing in the databook explains the change in the deposit. " * 40
        played = []

        def policy(view, tools):
            played.append(1)
            return say("", call("write_section", section="AR", open_items=[f"{len(played)} {long}"[:390]] * 12)) if len(played) <= 12 else inner(view, tools)
        seen, outcome = self.sizes(s, policy, calls=120)
        self.assertEqual(outcome["status"], "submitted")
        self.assertLessEqual(max(seen), 7000 * 1.05)
        self.assertTrue([e for e in self.events(s, "conversation_closed") if "fits" in e["why"]])
        self.assertTrue(all(section.dealt_with() for section in s.report.sections.values()))

    def test_a_room_smaller_than_the_task_is_said_and_nothing_is_sent(self):
        self.room(500)
        s = self.session()
        seen, outcome = self.sizes(s, DemoAnalyst())
        self.assertEqual((seen, outcome["status"]), ([], "budget"))
        self.assertIn("agent.context_tokens in config.yml", outcome["why"])
        self.room(120000)
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")

    def test_the_tools_are_counted_from_the_first_request_on(self):
        """The review of 02033ff: what the provider counted beyond our estimate was known from the second request on, so the first went out at 4,693 of 2,000."""
        tools = C.tokens_of(build_registry().schemas(None))
        for protocol in ("native", "json"):
            with self.subTest(protocol):
                s, wires = self.session(), []
                provider = self.provider(lambda view, names: say("", call("submit_report", leave_open=True)), protocol=protocol)
                send = provider.backend.send

                def measured(messages, schemas):
                    wires.append(sum(C.tokens_of(str(m.get("content") or "")) for m in messages) + (C.tokens_of(schemas) if schemas else 0))
                    return send(messages, schemas)
                provider.backend.send = measured
                self.room(tools + 500)
                self.assertEqual(product.run_report(s, provider=provider)["status"], "budget")
                self.assertEqual(wires, [])
                self.room(tools + 2500)
                self.assertEqual(product.run_report(s, provider=provider)["status"], "submitted")
                self.assertGreater(wires[0], tools)
                self.assertLessEqual(wires[0], tools + 2500)


class AnotherReading(OfflineCase):
    """The review of e862eaa, 2026-12-22: a run that was continued sent the model once more what the run before had read, a row a person had hidden since
    among it. A conversation belongs to one reading of the workbook, and so does what the agent wrote that nothing vouches for. Everything the model
    is sent goes through ScriptedBackend here, so what is looked at is the whole of it."""

    entity = ENTITY

    def setUp(self) -> None:
        super().setUp()
        self.path = self.book(bridges=False, other_entity=True, edits={("Group deposits", "D4"): "LATERHIDDEN held in escrow until the spring", ("Group deposits", "D5"): "STILLSHOWN"})
        self.s = self.session(self.path, include_bridges=False)

    def sent(self, session, play, then=None, **more) -> list:
        """What the model was sent before each turn of a run in which it plays this script. After it a person stops the run, which leaves the conversation as it is."""
        def stopped(_view, _tools):
            product.cancel(session)
            return say("Nothing more to do.")
        views, script = [], Script(play, then or stopped)

        def policy(view, tools):
            views.append(json.dumps(view, ensure_ascii=False))
            return script(view, tools)
        self.run_agent(session, policy, **more)
        return views

    def reads(self, *more):
        """A script that reads the sheet a row of is hidden later, then makes the calls given."""
        def play(_view):
            yield say("I look at the deposits.", call("read_cells", sheet="Group deposits", cells="B2:D5"))
            for calls in more:
                yield say("On.", *calls)
        return play

    @staticmethod
    def nothing(_view):
        return
        yield

    def test_a_continued_run_is_not_sent_what_the_sheet_hides_since(self):
        self.assertIn("LATERHIDDEN", self.sent(self.s, self.reads())[-1])
        again = product.open_report(self.s.folder)                             # the file is the same: the conversation goes on
        self.assertIn("LATERHIDDEN", self.sent(again, self.nothing)[0])
        hide(self.path, "Group deposits", rows=[4])
        later = product.open_report(self.s.folder)
        views = self.sent(later, self.reads())
        self.assertEqual([i for i, view in enumerate(views) if "LATERHIDDEN" in view], [])
        self.assertIn("this conversation begins again", views[0])
        self.assertIn("STILLSHOWN", views[-1])                                 # what the sheet shows is read as before
        self.assertEqual(len(self.events(later, "conversation_closed")), 1)
        self.assertIn("LATERHIDDEN", (Path(later.folder) / "events.jsonl").read_text(encoding="utf-8"))                # the log keeps the whole, for a person

    def written(self) -> None:
        """What the agent leaves in a report that is not held by a figure: a paragraph on the row, an open item, a reason to leave a section, a pin's label."""
        def play(_view):
            results = yield say("Read.", call("get_account_evidence", account="OP"), call("get_account_evidence", account="Cash"))
            op, cash = results
            deposits = "OP:" + A.line_at(op, "Tenant deposits")["ref"]
            pins = yield say("Pin.", call("pin_evidence", sheet="Group deposits", cells="C4", ties_to=deposits, account="OP", label="LABELONE deposits"),
                             call("pin_evidence", sheet="AR", cells="O14", label="LABELTWO as the row says"))
            yield say("Write.",
                      call("write_section", section="OP", paragraphs=[{"text": "HELDWORD deposits stood at {{%s}} at {{%s|period}}." % ((pins[0]["ref"],) * 2)}], open_items=["OPENONE why it is held"]),
                      call("write_section", section="Cash", paragraphs=[{"text": A.balance_sentence(cash)}], open_items=["OPENTWO the escrow account"]),
                      call("leave_section", section="AR", why="LEFTWORD the escrow note says all"))
        self.assertEqual(self.run_agent(self.s, Script(play))["status"], "idle")
        self.assertEqual([bool(self.s.report.sections[k].dealt_with()) for k in ("OP", "Cash", "AR")], [True] * 3)

    WORDS = ("HELDWORD", "OPENONE", "OPENTWO", "LEFTWORD", "LABELONE", "LABELTWO")

    def looks(self, _view):
        yield say("The report as it stands.", call("read_report"), *(call("read_report", section=k) for k in ("OP", "Cash", "AR")), call("check_report"), call("preview_report"), call("list_accounts"))

    def test_what_the_agent_wrote_on_another_reading_and_nothing_vouches_for_is_not_shown_to_it_again(self):
        self.written()
        views = self.sent(product.open_report(self.s.folder), self.looks)      # the same file: it is shown all of it
        self.assertEqual([w for w in self.WORDS if w not in views[-1]], [])
        hide(self.path, "Group deposits", rows=[4])
        for then in (None, lambda view, tools: say("Nothing more to do.")):    # and once more, in a run that goes on in a new conversation: what was put back after the first is taken out again for the second
            s = product.open_report(self.s.folder)
            views = self.sent(s, self.looks, then)
            self.assertEqual("went_on" in s.runs[-1], then is not None)
            self.assertEqual({w for w in self.WORDS for view in views if w in view}, set())
            self.assertIn("set aside, written before the workbook was read as it is now: 1 paragraph(s), 1 open item(s)", views[-1])
            self.assertTrue(any("The balance stood at" in view for view in views))         # the paragraph on cash cites what still holds, and stays
            # the run is over: the report holds what it held, and the check says what no longer stands
            self.assertIn("HELDWORD", self.text(s, "OP"))
            self.assertEqual((s.report.sections["OP"].open_items, s.report.sections["Cash"].open_items, s.report.sections["AR"].skipped),
                             (["OPENONE why it is held"], ["OPENTWO the escrow account"], "LEFTWORD the escrow note says all"))
            self.assertIn(("SOURCE_CHANGED", "OP"), [(f["code"], f.get("section")) for f in self.tool(s, "check_report")["findings"]])

    def test_what_the_agent_writes_again_takes_the_place_of_what_was_set_aside(self):
        self.written()
        hide(self.path, "Group deposits", rows=[4])
        s = product.open_report(self.s.folder)

        def play(_view):
            op, = yield say("Read.", call("get_account_evidence", account="OP"))
            yield say("Write.", call("write_section", section="OP", paragraphs=[{"text": A.balance_sentence(op)}]))
        self.sent(s, play)
        self.assertNotIn("HELDWORD", self.text(s, "OP"))
        self.assertEqual((s.report.sections["OP"].open_items, len(s.report.sections["OP"].paragraphs)), ([], 1))
        self.assertEqual(s.report.sections["AR"].skipped, "LEFTWORD the escrow note says all")          # and where it wrote nothing, what stood there stands

    def test_a_file_that_changes_under_a_run_begins_the_conversation_again(self):
        """A tool can read the workbook again while a run goes on (a mapping tried). What the model has in view is then of the file as it was."""
        def play(_view):
            yield say("I look at the deposits.", call("read_cells", sheet="Group deposits", cells="B2:D5"))
            hide(self.path, "Group deposits", rows=[4])
            yield say("A mapping.", call("propose_mapping", sheet="Loans", financials_line="Paid-in capital"))
            yield say("On.", call("read_cells", sheet="Group deposits", cells="B2:D5"))
        views = self.sent(self.s, play)
        self.assertEqual([i for i, view in enumerate(views) if "LATERHIDDEN" in view], [1])
        self.assertIn("The workbook file changed while this run went on.", views[2])
        self.assertIn("STILLSHOWN", views[3])
        self.assertTrue(self.s.workbook_changed)

    def test_a_paragraph_that_cites_nothing_is_not_shown_again_on_another_reading(self):
        """The review of 37e0e75: words with no figure in them passed as still standing, whatever row they had been taken from."""
        def play(_view):
            yield say("Write.", call("write_section", section="AR", paragraphs=[{"text": "The arrangement is COPIEDWORD, as the escrow note says."}]))
        self.run_agent(self.s, Script(play))
        self.assertEqual([p.cites for p in self.s.report.sections["AR"].paragraphs], [[]])
        self.assertIn("COPIEDWORD", self.sent(product.open_report(self.s.folder), self.looks)[-1])        # the same file: it is shown
        hide(self.path, "Group deposits", rows=[4])
        s = product.open_report(self.s.folder)
        views = self.sent(s, self.looks)
        self.assertEqual([i for i, view in enumerate(views) if "COPIEDWORD" in view], [])
        self.assertIn("set aside, written before the workbook was read as it is now: 1 paragraph(s)", views[-1])
        self.assertIn("COPIEDWORD", self.text(s, "AR"))                        # and a person finds it where it was

    def test_a_file_saved_under_a_run_is_followed_before_the_model_is_asked_again(self):
        """The review of 37e0e75: with nothing that reads the workbook again (above, a mapping), read_cells answered from the file as it is and
        search_workbook from the reading of before, and the model was sent both."""
        def play(_view):
            yield say("I look at the deposits.", call("read_cells", sheet="Group deposits", cells="B2:D5"))
            hide(self.path, "Group deposits", rows=[4])
            yield say("Both ways.", call("read_cells", sheet="Group deposits", cells="D4"), call("search_workbook", query="LATERHIDDEN"))
            yield say("On.", call("search_workbook", query="LATERHIDDEN"), call("read_cells", sheet="Group deposits", cells="B2:D5"))
        views = self.sent(self.s, play)
        self.assertEqual([i for i, view in enumerate(views) if "LATERHIDDEN held" in view], [1])
        self.assertIn("The workbook file changed while this run went on.", views[2])
        self.assertIn("STILLSHOWN", views[3])
        self.assertEqual((self.s.source.stale_reason(), bool(self.s.workbook_changed)), (None, True))

    def test_a_file_that_cannot_be_read_again_stops_the_run_and_says_so(self):
        whole = Path(self.path).read_bytes()

        def play(_view):
            yield say("I look at the deposits.", call("read_cells", sheet="Group deposits", cells="B2:D5"))
            Path(self.path).write_bytes(whole[:2000])                          # the program that saves it is not done
            yield say("On.", call("list_accounts"))
        views = self.sent(self.s, play)
        self.assertEqual((len(views), self.s.outcome["status"]), (2, "workbook"))
        self.assertIn("could not be read again", self.s.outcome["why"])
        Path(self.path).write_bytes(whole)
        self.assertEqual(self.run_agent(product.open_report(self.s.folder), DemoAnalyst())["status"], "submitted")

    def test_another_answer_to_whose_the_tables_are_is_another_reading_and_a_changed_rollup_is_a_changed_workbook(self):
        said = self.session(self.path, entity="Project Alder", own=[ENTITY], include_bridges=False)
        self.assertNotEqual(said.reading(), self.s.reading())
        rollup = self.book("rollup.xlsx", bridges=False)
        s = self.session(self.path, financials_from=rollup, financials_sheet="Financials", include_bridges=False)
        self.sent(s, self.reads())
        self.assertFalse(product.open_report(s.folder).workbook_changed)
        self.book("rollup.xlsx", bridges=False, edits={("Financials", "J5"): "a note beside the statements"})
        again = product.open_report(s.folder)
        self.assertTrue(again.workbook_changed)
        self.assertIn("this conversation begins again", self.sent(again, self.nothing)[0])


    def test_a_file_saved_while_a_request_waits_is_followed_before_it_is_sent(self):
        """The review of 416a7f4: the file was looked at before a request, and a request refused for a limit can wait ten minutes and is then sent as it was."""
        for kind in ("limited", "paced"):
            with self.subTest(kind):
                path = self.book(f"{kind}.xlsx", bridges=False, other_entity=True, edits={("Group deposits", "D4"): "LATERHIDDEN held in escrow until the spring", ("Group deposits", "D5"): "STILLSHOWN"})
                s, views = self.session(path, include_bridges=False), []

                def policy(view, tools):
                    views.append(json.dumps(view, ensure_ascii=False))
                    if len(views) == 1:
                        return say("I look at the deposits.", call("read_cells", sheet="Group deposits", cells="B2:D5"))
                    if len(views) == 2 and kind == "limited":
                        raise Refused(429, retry_after="0.05")
                    return say("On.", call("read_cells", sheet="Group deposits", cells="B2:D5")) if "STILLSHOWN" not in views[-1] else say("", call("submit_report", leave_open=True))
                provider = self.provider(policy)
                waits = iter([(0.0, [None, 1]), (0.05, None), (0.0, [None, 1])] + [(0.0, [None, 1])] * 9)
                provider.backend.scripted = kind == "limited"
                with mock.patch.object(loop, "reserve", lambda *_: next(waits)), mock.patch.object(P, "LIMIT_PAUSES", (0.05,)):
                    outcome = product.run_report(s, provider=provider, on_event=lambda e: hide(path, "Group deposits", rows=[4]) if e["type"] == "wait" else None)
                self.assertEqual(outcome["status"], "submitted")
                self.assertEqual([e["kind"] for e in self.events(s, "provider_wait")], [kind])
                self.assertEqual([i for i, view in enumerate(views) if "LATERHIDDEN" in view], [1] if kind == "limited" else [])          # once, before it was hidden
                self.assertIn("The workbook file changed while this run went on.", views[-1])
                self.assertIn("STILLSHOWN", views[-1])

    def refused_tools(self, meanwhile):
        """What each request of a continued run held when its gateway refuses the tools at the first, after `meanwhile` has happened, and how the run ended."""
        self.sent(self.s, self.reads(), budget=Budget(model_calls=1))
        views = []

        def policy(view, tools):
            views.append(json.dumps(view, ensure_ascii=False))
            if len(views) == 1:
                meanwhile()
                raise Refused(400, "This gateway does not support tools")
            return say("", call("submit_report", leave_open=True))
        provider = P.Provider(P.ScriptedBackend(policy, native_tools=None), protocol="auto")
        outcome = product.run_report(self.s, provider=provider)
        self.assertEqual(provider.protocol, "json")
        return views, outcome["status"]

    def test_a_request_sent_again_in_the_other_protocol_is_looked_at_as_the_first_was(self):
        """The review of 02033ff: the file was looked at after a wait, and a request that is sent again without one went out with a row hidden meanwhile."""
        views, ended = self.refused_tools(lambda: hide(self.path, "Group deposits", rows=[4]))
        self.assertEqual((["LATERHIDDEN" in view for view in views], ended), ([True, False], "submitted"))
        self.assertIn("this conversation begins again", views[1])

    def test_a_run_stopped_while_a_request_is_refused_sends_it_no_more(self):
        views, ended = self.refused_tools(lambda: product.cancel(self.s))
        self.assertEqual((len(views), ended), (1, "cancelled"))

    def test_a_request_sent_again_from_the_same_file_goes_on_with_what_was_read(self):
        views, ended = self.refused_tools(lambda: None)
        self.assertEqual((["LATERHIDDEN" in view for view in views], ended), ([True, True], "submitted"))


class Refused(Exception):
    """An answer of a provider, as its SDK raises it."""

    def __init__(self, status, said="", **headers):
        super().__init__(said or f"Error code: {status}")
        self.status_code = status
        self.response = types.SimpleNamespace(headers={k.replace("_", "-"): v for k, v in headers.items()}, text=said)


class ARateLimit(OfflineCase):
    """2026-12-22, a real databook on the company's gateway: `RateLimitError: Error code: 429` and the report ended at 0 of 22 sections, six seconds
    after the first refusal. The key, the address and the model were right."""

    def refusing(self, *errors):
        """The demo analyst behind a gateway that answers its first requests with these."""
        left, inner = list(errors), DemoAnalyst()

        def policy(view, tools):
            if left:
                raise left.pop(0)
            return inner(view, tools)
        return self.provider(policy)

    def waits(self, *errors, patience=None):
        """(the pauses before each further request, how it ended) of one request to a provider that answers with these errors."""
        paused = []

        def hold(seconds, event):
            paused.append((event["event"], seconds))
            return True
        with mock.patch.object(P, "LIMIT_PATIENCE", patience or P.LIMIT_PATIENCE):
            try:
                self.refusing(*errors).complete([{"role": "user", "text": "Go on."}], build_registry().schemas(None), hold)
                return paused, ""
            except P.ProviderError as exc:
                return paused, str(exc)

    def test_a_run_waits_the_limit_out_and_says_so_as_it_waits(self):
        s, events = self.session(), []
        limit = Refused(429, retry_after="0.2", x_ratelimit_remaining_tokens="0", server="gateway")
        budget = Budget()
        with mock.patch.object(P, "LIMIT_PAUSES", (0.1,)):
            outcome = product.run_report(s, provider=self.refusing(limit, limit, limit), on_event=events.append, budget=budget)
        self.assertEqual(outcome["status"], "submitted")
        self.assertEqual([round(e["seconds"], 1) for e in self.events(s, "provider_wait")], [0.2] * 3)
        self.assertEqual(sum(1 for e in events if e["type"] == "wait"), 3)
        kept = [e for e in s.runs[-1]["provider_events"] if e["event"] == "limited"]
        self.assertEqual(kept[0]["said"], {"retry-after": "0.2", "x-ratelimit-remaining-tokens": "0"})         # which limit it was, for whoever has to find out
        self.assertGreater(kept[0]["requests_of"][0], 1000)
        self.assertLess(budget.elapsed(), time.time() - budget._started + 0.01)                                # the wait is not the report's time
        from fdd_utils import review
        said = "\n".join(review.lines(review.facts(s)))
        self.assertIn("rate limit: refused 3 time(s), at most 3 in a row", said)
        self.assertIn("the service said: retry-after=0.2, x-ratelimit-remaining-tokens=0", said)

    def test_a_service_that_asks_for_no_wait_is_not_asked_without_end(self):
        """The review of e49c431, D3: `Retry-After: 0.01` with each refusal, and one request was sent some 60,000 times in its ten minutes, each refusal kept in the
        report's file."""
        limit = Refused(429, retry_after="0.01")
        waited, why = self.waits(*[limit] * 1000)
        self.assertEqual([seconds for _kind, seconds in waited], [5, 10, 20, 40] + [60] * 8)
        self.assertIn("refused the request 13 times over 9 minutes", why)
        self.assertEqual(self.waits(Refused(429, retry_after="90"))[0], [("limited", 90.0)])                  # longer than ours is the service's to ask
        s = self.session()
        with mock.patch.object(P, "LIMIT_PAUSES", (0.01,)), mock.patch.object(P, "LIMIT_PATIENCE", 0.405):
            self.assertEqual(product.run_report(s, provider=self.refusing(*[limit] * 1000))["status"], "provider_error")
        kept = s.runs[-1]["provider_events"]
        self.assertEqual([(e["event"], e["times"], e["in_a_row"]) for e in kept], [("limited", 41, 41)])      # the last one is the one that was not waited for
        self.assertEqual(len(self.events(s, "provider_wait")), 40)                                            # each of them is in the log

    def test_a_run_that_is_refused_at_every_request_ends(self):
        """The same review: ten minutes for each request, none of them the run's own, so 200 requests could wait for more than a day."""
        now = [1000.0]
        clock = types.SimpleNamespace(monotonic=lambda: now[0], time=lambda: now[0], strftime=time.strftime, sleep=lambda seconds: now.__setitem__(0, now[0] + seconds))
        turns = []

        def policy(view, tools):
            turns.append(now[0])
            if len(turns) % 2:
                raise Refused(429, retry_after="300")
            return say("I look at it.", call("read_cells", sheet="Cost", cells=f"B{len(turns)}:C{len(turns) + 1}"))
        s = self.session()
        with mock.patch.object(loop, "time", clock), mock.patch.object(budgets, "time", clock):
            outcome = product.run_report(s, provider=self.provider(policy), budget=Budget(minutes=30))
        self.assertEqual(outcome["status"], "budget")
        self.assertEqual(round((now[0] - 1000) / 60), 60)                      # its 30 minutes, and as much again of waiting that was not counted
        self.assertIn("this run's 30 minutes are used, and 60 minutes went by waiting for room at the model's service", outcome["why"])

    def test_the_review_reads_a_run_that_kept_every_refusal(self):
        from fdd_utils import review
        s = self.session()
        s.runs.append({"model": "m", "provider_events": [{"event": "limited", "attempt": n, "seconds": 5.0 * n, "why": "429", "said": {}, "request_tokens": 1000 * n} for n in (1, 2, 1)]
                       + [{"event": "protocol", "to": "json", "why": "the provider refused native tool calling"}]})
        said = "\n".join(review.lines(review.facts(s)))
        self.assertIn("rate limit: refused 3 time(s), at most 2 in a row, 20 s waited; requests of about 1,000 to 2,000 tokens: 429", said)
        self.assertIn("provider: protocol: the provider refused native tool calling", said)

    def test_the_review_says_how_much_was_asked_of_the_service_in_a_minute(self):
        """2026-12-23: the owner asked why the gateway refuses at all. A limit counts requests or tokens in a minute, and nothing printed either; the log of a
        run already made has both, also of one made before this."""
        from fdd_utils import review
        s = self.session()
        self.assertNotIn("in one minute", "\n".join(review.lines(review.facts(s))))                      # nothing asked yet
        for at, prompt, seconds in (("10:00:05", 20_000, 5), ("10:00:20", 30_000, 5), ("10:00:59", 41_000, 9), ("10:01:10", 43_000, 5), ("10:03:00", 1_000, 1)):
            with open(s.folder / "events.jsonl", "a", encoding="utf-8") as log:
                log.write(json.dumps({"t": f"2026-12-22T{at}", "event": "model", "turn": 1, "calls": [], "usage": {"prompt_tokens": prompt, "completion_tokens": 100, "duration": seconds}}) + "\n")
        pace = review.facts(s)["provider"]["pace"]
        self.assertEqual(pace, {"most_requests_in_a_minute": 3, "most_tokens_in_a_minute": 114_300, "last_minute": {"requests": 1, "tokens": 1_100},
                                "last_requests": [20_000, 30_000, 41_000, 43_000, 1_000]})
        self.assertIn("in one minute at most 3 requests, and at most 114,300 tokens; in the last minute 1 requests, 1,100 tokens", "\n".join(review.lines(review.facts(s))))

    def test_a_run_asks_for_no_more_in_a_minute_than_its_share(self):
        """2026-12-23: the log of the refused run had 31 requests and 1,162,637 tokens in its first minute; the next request was about 70,000 and the provider
        allows 1,200,000. So a run counts what it asks for and waits before it goes over, and the refusal does not come."""
        config = self.tmp / "config.yml"
        config.write_text("agent:\n  tokens_per_minute: 60000\n", encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        now, answered, seen = [1000.0], [], []
        clock = types.SimpleNamespace(monotonic=lambda: now[0], strftime=time.strftime, sleep=lambda seconds: now.__setitem__(0, now[0] + seconds))
        s, provider, budget = self.session(), self.provider(DemoAnalyst()), Budget()
        provider.backend.scripted = False                                      # a service with a limit, which the stand-in has not
        send = provider.backend.send

        def limited(messages, tools):
            reply = send(messages, tools)
            now[0] += 1.4
            if sum(tokens for at, tokens in answered if now[0] - at < 60) + reply["total_tokens"] > 66_000:
                raise Refused(429)
            answered.append((now[0], reply["total_tokens"]))
            return reply
        provider.backend.send = limited
        with mock.patch.object(loop, "time", clock), mock.patch.dict(budgets._ASKED, clear=True):
            self.assertEqual(product.run_report(s, provider=provider, budget=budget, on_event=seen.append)["status"], "submitted")
            other = self.session()                                             # started at once, as Continue does: the minute before is the account's, not the run's
            self.assertEqual(product.run_report(other, provider=provider)["status"], "submitted")
        self.assertEqual({e["kind"] for e in self.events(other, "provider_wait")}, {"paced"})
        held = self.events(s, "provider_wait")
        self.assertGreater(sum(tokens for _, tokens in answered), 120_000)     # more than two minutes' worth
        self.assertEqual({e["kind"] for e in held}, {"paced"})                 # held back, and never refused
        self.assertEqual([e for e in provider.events if e["event"] == "limited"], [])
        self.assertEqual(sum(1 for e in seen if e["type"] == "wait"), len(held))
        self.assertLess(budget.elapsed(), 0)                                   # by the real clock no time went by, and the pretend wait was given back
        from fdd_utils import review
        self.assertIn(f"held back by this product {len(held)} time(s)", "\n".join(review.lines(review.facts(s))))

    def test_the_check_says_which_numbers_are_in_force_and_whose_they_are(self):
        """A config.yml made from an older example keeps the numbers of that day, and a run stops on them with nothing to say why (2026-12-23)."""
        from fdd_utils import cli
        config = self.tmp / "config.yml"
        config.write_text("agent:\n  budget:\n    tokens: 4000000\n  context_tokens: 60000\n", encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        with contextlib.redirect_stdout(io.StringIO()) as said:
            cli.main(["check"])
        self.assertIn("one run may use 200 model calls, 4,000,000 tokens, 60 minutes; one request up to 60,000 tokens, 800,000 in any minute  "
                      "(config.yml sets budget.tokens, context_tokens)", said.getvalue())

    def test_how_long_a_request_is_held_back(self):
        asked = [(0.0, 300), (10.0, 300), (20.0, 300)]
        self.assertEqual(pause([], 5.0, 5000, 1000), 0.0)                      # larger than a minute allows, and nothing before it: sent, for the service to say
        self.assertEqual(pause(asked, 25.0, 100, 1000), 0.0)
        self.assertEqual(pause(asked, 25.0, 400, 1000), 35.0)                  # when the first of them is a minute old
        self.assertEqual(pause(asked, 25.0, 700, 1000), 45.0)
        self.assertEqual(pause(asked, 25.0, 5000, 1000), 55.0)                 # when all of them are
        self.assertEqual(pause(asked, 75.0, 700, 1000), 0.0)

    def test_how_long_is_the_providers_to_say_and_grows_when_it_does_not(self):
        self.assertEqual(self.waits(Refused(429, retry_after="17"))[0], [("limited", 17.0)])
        self.assertEqual(self.waits(*[Refused(429)] * 7)[0], [("limited", s) for s in (5, 10, 20, 40, 60, 60, 60)])
        wrapped = Refused(500, "Error code: 500 - {'flag': False, 'code': 400, 'msg': 'HTTP 429 - {\"code\":\"Throttling.RateQuota\"}'}")          # another service's limit, handed on
        self.assertEqual(self.waits(wrapped)[0], [("limited", 5)])
        self.assertEqual(self.waits(Refused(503), Refused(502), TimeoutError("timed out"))[0], [("retry", 2.0), ("retry", 4.0), ("retry", 8.0)])

    def test_what_waiting_does_not_mend_is_not_waited_for(self):
        for error in (Refused(401, "Error code: 401 - invalid key, request 429-500"), Refused(400, "Error code: 400 - Range of input length should be [1, 429500]"), ValueError("no such model")):
            waited, why = self.waits(error)
            self.assertEqual(waited, [], error)
            self.assertIn(str(error)[:40], why)
        waited, why = self.waits(*[Refused(429)] * 9, patience=100)
        self.assertEqual(len(waited), 4)
        self.assertIn("refused the request 5 times over 1 minutes", why)
        self.assertIn("The settings are not what is wrong.", why)
        waited, why = self.waits(Refused(429, retry_after="3600"))                                            # a limit of the day: said at once
        self.assertEqual(waited, [])
        self.assertIn("It asks to wait 60 minutes.", why)

    def test_a_bill_is_not_waited_for_and_a_quota_is_given_the_time_of_a_minutes_limit(self):
        """The review of 416a7f4: a quota that is used up was waited for ten minutes. It cannot be told by its code: Alibaba Cloud answers a limit of tokens a
        minute with the "insufficient_quota" and the words that OpenAI has for credit that is gone (its list of error codes, read 2026-12-23)."""
        for code in ("PrepaidBillOverdue", "PostpaidBillOverdue", "CommodityNotPurchased", "BudgetLimitExceeded", "billing_hard_limit_reached"):
            waited, why = self.waits(Refused(429, f"Error code: 429 - {{'error': {{'code': '{code}'}}}}"))
            self.assertEqual(waited, [], code)
            self.assertIn("the account's bill, budget or plan", why)
            self.assertIn(code, why)
        for words in ("insufficient_quota: account billing disabled", "Account balance is insufficient or the account has been disabled", "您的账户已欠费，请充值后重试",
                      "{'code': 'credit_balance_exhausted', 'type': 'insufficient_quota'}", "{'code': 'project_spend_limit_exceeded', 'type': 'insufficient_quota'}"):
            for answered in (0, 1):                                            # the review of 02033ff: said in so many words, and waited for nine minutes. An answer
                with self.subTest(words, answered=answered):                   # that came before says nothing about the credit there is now
                    provider, paused = self.refusing(*[Refused(429, words)] * 20), []
                    provider.calls = answered
                    with self.assertRaisesRegex(P.ProviderError, "the account's bill, budget or plan"):
                        provider.complete([{"role": "user", "text": "Go on."}], build_registry().schemas(None), lambda seconds, event: paused.append(seconds) or True)
                    self.assertEqual(paused, [])
        for words in ("Rate limit reached for the model on tokens per min (TPM): Limit 30000, Used 29000. Please try again in 4s. You can increase it by adding a payment method to your account",
                      "您的账户已达到速率限制，请您控制请求频率", "Your account is temporarily suspended because of too many requests", "Your plan allows 60 requests a minute"):
            self.assertEqual(self.waits(Refused(429, words)), ([("limited", 5)], ""), words)                  # a limit that names the account passes, as any does
        quota = Refused(429, "Error code: 429 - {'error': {'code': 'insufficient_quota', 'message': 'You exceeded your current quota, please check your plan and billing details.'}}")
        waited, why = self.waits(*[quota] * 20)
        self.assertEqual([seconds for _kind, seconds in waited], [5, 10, 20, 40, 60])
        self.assertIn("look at the credit and the plan of the account", why)
        self.assertEqual(self.waits(quota, quota)[1], "")                      # a limit of the minute has passed by then, and the request goes through
        provider = self.refusing(*[quota] * 9)
        provider.calls = 1                                                     # a service that has answered in this run has credit: waited for like any limit
        paused = []
        self.assertTrue(provider.complete([{"role": "user", "text": "Go on."}], build_registry().schemas(None), lambda seconds, event: paused.append(seconds) or True))
        self.assertEqual(len(paused), 9)

    def test_requests_of_the_same_moment_share_the_minute(self):
        """The review of 416a7f4: a request was counted when it was answered, so reports that asked at the same moment each saw a minute with nothing in it."""
        asked, gate, got = [], threading.Barrier(8), []

        def one():
            gate.wait()
            got.append(budgets.reserve(asked, 100.0, 300, 1000))
        threads = [threading.Thread(target=one) for _ in range(8)]
        for thread in threads:
            thread.start()
        for thread in threads:
            thread.join(5)
        sent = [entry for wait, entry in got if entry is not None]
        self.assertEqual((len(got), len(sent)), (8, 3))                        # three of 300 fit in 1,000
        self.assertEqual({wait for wait, entry in got if entry is None}, {60.0})
        budgets.settle(asked, sent[0])                                         # never answered: its room is free at once
        self.assertEqual(budgets.reserve(asked, 101.0, 300, 1000)[0], 0.0)
        budgets.settle(asked, sent[1], 110.0, 500)                             # answered, and larger than was thought: it counts as what it was, for a minute
        self.assertEqual(budgets.reserve(asked, 120.0, 300, 1000)[0], 50.0)
        budgets.settle(asked, sent[2], 111.0, 300)
        self.assertEqual(budgets.reserve(asked, 171.5, 300, 1000)[0], 0.0)

    def test_a_second_report_waits_while_the_request_of_the_first_is_out(self):
        config = self.tmp / "config.yml"
        config.write_text("agent:\n  tokens_per_minute: 2500\n", encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        first, second, out, answered = self.session(), self.session(), threading.Event(), threading.Event()

        def slow(view, tools):
            out.set()
            answered.wait(20)
            return say("", call("submit_report", leave_open=True))
        providers = [self.provider(slow), self.provider(lambda view, tools: say("", call("submit_report", leave_open=True)))]
        for provider in providers:
            provider.backend.scripted = False
        with mock.patch.dict(budgets._ASKED, clear=True):
            runs = [threading.Thread(target=lambda s=s, p=p: product.run_report(s, provider=p)) for s, p in zip((first, second), providers)]
            runs[0].start()
            self.assertTrue(out.wait(20))
            runs[1].start()
            until = time.time() + 20
            while not self.events(second, "provider_wait") and time.time() < until:
                time.sleep(0.02)
            self.assertEqual([e["kind"] for e in self.events(second, "provider_wait")], ["paced"])
            product.cancel(second)                                             # and Stop ends that wait at once
            runs[1].join(5)
            self.assertEqual((runs[1].is_alive(), second.outcome["status"], providers[1].backend.sent), (False, "cancelled", 0))
            answered.set()
            runs[0].join(20)
            self.assertEqual(first.outcome["status"], "submitted")
            self.assertEqual([e for e in budgets.asked_of(providers[0].name) if e[0] is None], [])

    def test_a_report_that_waits_for_another_goes_when_the_room_is_free_and_not_before(self):
        """The review of 02033ff: the request of the first report was refused, its room was free, and the second went on waiting for the rest of its minute."""
        config = self.tmp / "config.yml"
        config.write_text("agent:\n  tokens_per_minute: 6000\n", encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        for answered in (False, True):
            with self.subTest(answered=answered), mock.patch.dict(budgets._ASKED, clear=True):
                first, second, out, go = self.session(), self.session(), threading.Event(), threading.Event()

                def slow(view, tools):
                    out.set()
                    go.wait(20)
                    if not answered:
                        raise Refused(400, "no such model")
                    return say("", call("submit_report", leave_open=True))
                providers = [self.provider(slow), self.provider(lambda view, tools: say("", call("submit_report", leave_open=True)))]
                for provider in providers:
                    provider.backend.scripted = False
                send = providers[0].backend.send
                providers[0].backend.send = lambda messages, tools: dict(send(messages, tools), prompt_tokens=5000)
                runs = [threading.Thread(target=lambda s=s, p=p: product.run_report(s, provider=p)) for s, p in zip((first, second), providers)]
                runs[0].start()
                self.assertTrue(out.wait(20))
                runs[1].start()
                until = time.time() + 20
                while not self.events(second, "provider_wait") and time.time() < until:
                    time.sleep(0.02)
                self.assertGreater(self.events(second, "provider_wait")[0]["seconds"], 50)
                go.set()
                runs[0].join(20)
                runs[1].join(1.5 if answered else 20)
                self.assertEqual((runs[1].is_alive(), providers[1].backend.sent), (answered, 0 if answered else 1))
                if answered:                                                   # what was answered counts for its minute, and Stop ends the wait
                    product.cancel(second)
                    runs[1].join(5)
                self.assertEqual(second.outcome["status"], "cancelled" if answered else "submitted")
                from fdd_utils import review
                self.assertEqual(len(self.events(second, "wait_over")), 0 if answered else 1)
                if not answered:                                               # the review counts what was waited, not what was said when the wait began
                    self.assertLess(sum(review.facts(second)["provider"]["held_back"]), 20)

    def test_a_person_stops_a_run_that_waits_and_goes_on_with_it_later(self):
        s = self.session()
        run = threading.Thread(target=lambda: product.run_report(s, provider=self.refusing(Refused(429, retry_after="60"))))
        run.start()
        until = time.time() + 20
        while not self.events(s, "provider_wait") and time.time() < until:
            time.sleep(0.02)
        product.cancel(s)
        run.join(5)
        self.assertFalse(run.is_alive())
        self.assertEqual(s.outcome["status"], "cancelled")
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")

    def test_the_sdk_sends_nothing_again_by_itself(self):
        config = self.tmp / "config.yml"
        config.write_text('dashscope:\n  api_base: "http://127.0.0.1:9/v1"\n  api_key: "none"\n  chat_model: "test-model"\n  available_models:\n    - {id: test-model, kind: chat, label: Test, listed: true}\n', encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        try:
            provider = product.make_provider("dashscope::test-model")
        except product.ProductError as exc:
            if "is not installed" not in str(exc):
                raise
            self.skipTest(str(exc)[:120])
        self.assertEqual(provider.backend.client.client.max_retries, 0)


class WhoAnswers(OfflineCase):
    """The review of e49c431, S2: no certificate was checked, so whoever stood between this machine and the gateway could read the databook and the key."""

    def block(self, name: str = "dashscope", **keys) -> str:
        """A config.yml with this one provider; its path."""
        path = self.tmp / "config.yml"
        held = {"api_base": "https://localhost:9/v1", "api_key": "none", "api_version": "1", "api_version_completion": "1", "chat_model": "test-model", **keys}
        path.write_text(f"{name}:\n" + "".join(f"  {k}: {json.dumps(v)}\n" for k, v in held.items()) + "  available_models:\n    - {id: test-model, kind: chat, label: Test, listed: true}\n",
                        encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(path)
        return str(path)

    def made(self, **keys):
        self.block(**keys)
        try:
            return product.make_provider("dashscope::test-model")
        except product.ProductError as exc:
            if "is not installed" in str(exc):
                self.skipTest(str(exc)[:120])
            raise

    def test_every_provider_checks_the_certificate_unless_its_block_says_not_to(self):
        import ssl
        self.made()                                                          # skips where the SDK is not installed
        import httpx
        from fdd_utils.ai import AIClient
        real, asked = httpx.Client.__init__, []

        def made(client, *args, **how):
            asked.append(how.get("verify"))
            real(client, *args, **how)
        for name in ("openai", "workbench", "local", "deepseek", "dashscope"):
            for keys, checked in (({}, True), ({"verify_tls": False}, False), ({"verify_tls": "no"}, False), ({"verify_tls": True}, True)):
                with mock.patch.object(httpx.Client, "__init__", made):
                    AIClient(model_type=name, config_path=self.block(name, **keys))
                verify = asked[-1]
                self.assertEqual(isinstance(verify, ssl.SSLContext) and (verify.verify_mode, verify.check_hostname) == (ssl.CERT_REQUIRED, True), checked, (name, keys))
        with self.assertRaisesRegex(product.ProductError, "ca_file of config.yml names .*missing.pem"):
            self.made(ca_file="missing.pem")

    def test_a_service_whose_certificate_nobody_vouches_for_is_sent_nothing_and_the_person_is_told_what_to_do(self):
        import http.server
        import shutil
        import ssl
        import subprocess
        openssl = shutil.which("openssl")
        if not openssl:
            self.skipTest("no openssl here to make a certificate with")
        key, cert = self.tmp / "key.pem", self.tmp / "company-root.pem"
        subprocess.run([openssl, "req", "-x509", "-newkey", "rsa:2048", "-nodes", "-keyout", str(key), "-out", str(cert), "-days", "2", "-subj", "/CN=localhost",
                        "-addext", "subjectAltName=DNS:localhost"], check=True, capture_output=True)
        came = []

        class Gateway(http.server.BaseHTTPRequestHandler):
            def do_GET(self):
                came.append(self.headers.get("Authorization"))
                body = b'{"object": "list", "data": []}'
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def log_message(self, *_args):
                pass
        with contextlib.redirect_stderr(io.StringIO()):                      # the server says that a handshake was broken off
            server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Gateway)
            ours = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
            ours.load_cert_chain(str(cert), str(key))
            server.socket = ours.wrap_socket(server.socket, server_side=True)
            threading.Thread(target=server.serve_forever, daemon=True).start()
            try:
                address = f"https://localhost:{server.server_address[1]}/v1"
                provider = self.made(api_base=address)
                with self.assertRaises(Exception) as failed:
                    provider.backend.client.client.models.list()
                self.assertEqual(came, [])                                   # not the key either
                paused = []
                stopped = self.provider(mock.Mock(side_effect=failed.exception, spec=[]))
                stopped.backend.provider = "dashscope"
                with self.assertRaises(P.ProviderError) as told:
                    stopped.complete([{"role": "user", "text": "Go on."}], [], lambda seconds, event: paused.append(event) or True)
                self.assertEqual(paused, [])                                 # it used to be a "Connection error.", tried four times more
                for words in ("could not be verified", "under dashscope:", "ca_file:", "verify_tls: false"):
                    self.assertIn(words, str(told.exception))
                for keys in ({"ca_file": cert.name}, {"ca_file": str(cert)}, {"verify_tls": False}):
                    self.made(api_base=address, **keys).backend.client.client.models.list()
                der = self.tmp / "company-root.cer"                          # as Windows exports it
                der.write_bytes(ssl.PEM_cert_to_DER_cert(cert.read_text(encoding="ascii")))
                self.made(api_base=address, ca_file=der.name).backend.client.client.models.list()
                self.assertEqual(len(came), 4)
            finally:
                server.shutdown()
                server.server_close()


class ACutReply(OfflineCase):
    def test_the_model_is_told_when_its_reply_stopped_at_the_output_limit(self):
        state = {"turn": 0}

        def policy(view, tools):
            state["turn"] += 1
            if state["turn"] == 1:
                return {"say": "Writing three sections at once.", "cut": True,
                        "calls": [{"tool": "write_section", "raw": '{"section": "Cash", "paragraphs": [{"text": "The balance sto'}]}
            state["told"] = [e["text"] for e in view if e["role"] == "user"][-1]
            return say("Handing over.", call("submit_report", leave_open=True, note="stopped by the test"))

        s = self.session()
        self.assertEqual(self.run_agent(s, policy)["status"], "submitted")
        self.assertIn("cut off at the output limit", state["told"])
        self.assertEqual(self.calls(s)[0]["code"], "BAD_CALL")
        self.assertEqual(s.runs[-1]["cut_replies"], 1)


class ARunawayReply(OfflineCase):
    """2026-12-23, a real run: unsure which of two refs was which, the model wrote the same lines to the end of its reply and called nothing. It was sent the
    whole of it back, read itself, did the same twice more, and the run ended at 5 of 22 sections. Continue got it out at once."""

    LOOP = "Wait, let me check the evidence again. F13 is the one. But the page says F14. " * 60

    def test_it_is_not_sent_back_and_the_run_goes_on(self):
        inner, sent = DemoAnalyst(), []

        def policy(view, tools):
            if len(sent) == 6 or sent[-1] > 10:                                # it falls into it once, and again whenever it reads itself doing it
                return {"say": self.LOOP, "calls": [], "cut": True}
            return inner(view, tools)
        s, provider = self.session(), self.provider(policy)
        send = provider.backend.send

        def looked_at(messages, tools):                                        # the wire itself: the stand-in's own view of a reply is cut short
            sent.append(sum(str(m.get("content")).count("F13 is the one") for m in messages if m["role"] == "assistant"))
            return send(messages, tools)
        provider.backend.send = looked_at
        self.assertEqual(product.run_report(s, provider=provider)["status"], "submitted")
        self.assertEqual(s.runs[-1]["cut_replies"], 1)
        self.assertLess(max(sent), 5)
        told = next(e["text"] for e in s.conversation if e["role"] == "user" and "ran to the output limit" in e["text"])
        self.assertIn("ask again (get_account_evidence, read_cells) instead of recalling it", told)
        self.assertGreater(len(self.events(s, "model")[5]["say"]), 1000)       # the log has what it wrote
        from fdd_utils.ui.record import Record
        step = next(x for x in Record(s.folder).follow().steps if x.what == "wrote to the output limit and called no tool")
        self.assertLess(len(step.text), 320)

    def test_what_it_asks_after_it_is_answered_in_full_and_a_model_that_only_talks_is_stopped(self):
        answers = []

        def play(_view):
            answers.append((yield say("On.", call("get_account_evidence", account="AR")))[0])
            answers.append((yield say("Again.", call("get_account_evidence", account="AR")))[0])
            yield {"say": self.LOOP, "calls": [], "cut": True}
            answers.append((yield say("Again.", call("get_account_evidence", account="AR")))[0])
            while True:
                yield say("I am thinking about it.")
        s = self.session()
        self.assertEqual(self.run_agent(s, Script(play))["status"], "idle")
        shown = [("same_as_before" in a, "totals" in a) for a in answers]
        self.assertEqual(shown, [(False, True), (True, False), (False, True)])
        talk = [e["text"] for e in s.conversation if e["role"] == "user"][-5:]
        self.assertEqual(["SESSION STATE" in text for text in talk], [False, False, True, False, False])                # told where the report stands, once


class NoProviderOffline(OfflineCase):
    def test_a_real_model_is_counted_and_refused_before_anything_is_sent(self):
        config = self.tmp / "config.yml"
        config.write_text('default:\n  ai_provider: "local"\nlocal:\n  api_base: "http://127.0.0.1:9/v1"\n  api_key: "not-needed"\n  chat_model: "test-model"\n',
                          encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        self.assertEqual(product.default_model(), "local::default")
        s = self.session()
        try:
            outcome = product.run_report(s, model="local::default")
        except product.ProductError as exc:                                  # the provider's SDK is only needed for a real model
            if "is not installed" not in str(exc):
                raise
            self.skipTest(str(exc)[:120])
        self.assertEqual(outcome["status"], "offline")
        self.assertIn("nothing was sent", outcome["why"])
        self.assertEqual(offline.attempts(), 1)                               # the attempt is counted at the one place a provider is called
        self.assertEqual(s.trace, [])
        delivery = product.export_report(s, str(self.tmp / "offline.pptx"))
        self.assertEqual(delivery["status"], "blocked")                       # nothing was written, and the delivery says the run did not finish
        self.assertIn("RUN_INCOMPLETE", self.codes(delivery["delivery"]["findings"]))
        offline.reset()                                                       # this test's own attempt, made on purpose

    def test_the_first_trial_is_the_demo_command_with_a_model_and_offline_it_sends_nothing(self):
        """`demo --model KEY` is the paid trial on the synthetic databook (docs/ACCEPTANCE.md, E). With the offline switch on the same command
        gets as far as the one place a provider is called, is refused there, and says what to read the run with."""
        from fdd_utils import cli
        config = self.tmp / "config.yml"
        config.write_text('default:\n  ai_provider: "local"\nlocal:\n  api_base: "http://127.0.0.1:9/v1"\n  api_key: "not-needed"\n  chat_model: "test-model"\n',
                          encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        out, before = io.StringIO(), offline.totals()                         # the totals are the process's, whatever ran before this test
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(io.StringIO()):
            code = cli.main(["demo", "--model", "local::default", "--max-calls", "5", "--variant", "1", "--out", str(self.tmp / "out"), "--quiet"])
        printed = out.getvalue()
        if "is not installed" in printed:                                     # the provider's SDK is only needed for a real model
            self.skipTest(printed.strip()[:120])
        self.assertEqual(code, 2, printed)
        for expected in ("model: local::default  (a paid run on a real model)", "run ended      offline", "delivery       blocked",
                         f"provider requests this process: {before['attempted'] + 1} attempted, {before['sent']} sent", "python -m fdd_utils review "):
            self.assertIn(expected, printed)
        self.assertEqual((offline.attempts(), offline.totals()["sent"]), (1, before["sent"]))
        self.assertTrue((self.tmp / "out" / "demo-databook-v1.xlsx").exists())                  # the other synthetic databook, as asked
        self.assertEqual([p.name.split("_", 1)[1] for p in (self.tmp / "out").glob("trial-*.pptx")], ["DRAFT-BLOCKED.pptx"])
        offline.reset()                                                       # this test's own attempt, made on purpose

    def test_a_machine_without_the_providers_sdk_still_works_offline_and_says_what_to_install(self):
        """The first product could not start on a machine that lacked httpx. Here only a run on a real model needs the SDK."""
        import importlib.abc
        import sys

        class Absent(importlib.abc.MetaPathFinder):
            def find_spec(self, fullname, path=None, target=None):
                if fullname.split(".")[0] in ("openai", "httpx"):
                    raise ModuleNotFoundError(f"No module named {fullname.split('.')[0]!r}", name=fullname.split(".")[0])
                return None

        held = {name: sys.modules.pop(name) for name in list(sys.modules) if name.split(".")[0] in ("openai", "httpx")}
        finder = Absent()
        sys.meta_path.insert(0, finder)
        self.addCleanup(lambda: (sys.meta_path.remove(finder), sys.modules.update(held)))
        config = self.tmp / "config.yml"
        config.write_text('default:\n  ai_provider: "local"\nlocal:\n  api_base: "http://127.0.0.1:9/v1"\n  api_key: "not-needed"\n  chat_model: "test-model"\n',
                          encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        s = self.session()
        with self.assertRaises(product.ProductError) as refused:
            product.run_report(s, model="local::default")
        self.assertIn("is not installed", str(refused.exception))
        self.assertIn("pip install -r fdd_utils/requirements.txt", str(refused.exception))
        self.assertEqual((offline.attempts(), s.runs), (0, []))               # nothing was attempted and nothing was written
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")              # the same session, written offline

    def test_a_provider_the_page_does_not_list_is_reached_by_name_from_the_command_line(self):
        """The page offers what the first product's page offers: workbench, dashscope and local. A machine whose only key is a deepseek (or
        openai) block can still run a report from the command line, by naming it; the page's list is unchanged and nothing is chosen for it."""
        config = self.tmp / "config.yml"
        config.write_text('default:\n  ai_provider: "deepseek"\ndeepseek:\n  api_base: "http://127.0.0.1:9/v1"\n  api_key: "placeholder"\n  chat_model: "some-chat-model"\n',
                          encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        self.assertNotIn("deepseek", [c["model_type"] for c in product.model_choices()])       # the page's list
        by_name = {c["key"]: c for c in product.model_choices(command_line=True)}
        self.assertEqual((by_name["deepseek::some-chat-model"]["ready"], by_name["deepseek::some-chat-model"]["listed"]), (True, False))
        self.assertNotIn("openai", [c["model_type"] for c in by_name.values()])                # a block that is not filled in is not offered
        self.assertEqual(product.default_model(), product.OFFLINE_DEMO)                        # and is never picked without being named
        s = self.session()
        try:
            outcome = product.run_report(s, model="deepseek")                 # a bare provider name: its chat_model
        except product.ProductError as exc:
            if "is not installed" not in str(exc):
                raise
            self.skipTest(str(exc)[:120])
        self.assertEqual((outcome["status"], offline.attempts()), ("offline", 1))
        self.assertEqual(s.runs[-1]["model"], "deepseek:some-chat-model")
        offline.reset()                                                       # this test's own attempt, made on purpose

    def test_a_model_that_is_not_configured_is_refused_and_never_replaced_by_another(self):
        s = self.session()
        with self.assertRaises(product.ProductError) as refused:
            product.run_report(s, model="local::default")                     # no config.yml here: the block has no api_base
        self.assertIn("not configured", str(refused.exception))
        self.assertIn("not sent to another model", str(refused.exception))
        with self.assertRaises(product.ProductError):
            product.run_report(s, model="some-other-provider::x")
        self.assertEqual(s.runs, [])

    def test_the_page_lists_the_offline_analyst_only_where_no_model_can_be_called(self):
        """On a machine with a model the page offers models. The scripted analyst is what a machine with no key, or with the offline switch
        on, still has; and nothing a person reads calls it a thing for testing."""
        self.assertIn(product.OFFLINE_DEMO, [c["key"] for c in product.page_model_choices()])                  # no config at all
        config = self.tmp / "config.yml"
        config.write_text('default:\n  ai_provider: "local"\nlocal:\n  api_base: "http://127.0.0.1:9/v1"\n  api_key: "not-needed"\n  chat_model: "some-model"\n',
                          encoding="utf-8")
        os.environ["FDD_AGENTIC_CONFIG"] = str(config)
        self.assertIn(product.OFFLINE_DEMO, [c["key"] for c in product.page_model_choices()])                  # the offline switch is on in a test
        os.environ["FDD_AGENTIC_OFFLINE"] = "0"
        try:
            self.assertEqual([c["key"] for c in product.page_model_choices()], ["local::default"])
        finally:
            os.environ["FDD_AGENTIC_OFFLINE"] = "1"
        self.assertIn(product.OFFLINE_DEMO, [c["key"] for c in product.model_choices(command_line=True)])       # by name, from the command line, as before
        self.assertNotIn("test", product.OFFLINE_DEMO_LABEL.lower())


class SavingASession(OfflineCase):
    """2026-12-22, the first run on the company's machine: the run ended on `PermissionError: [WinError 5] Access is denied` renaming
    session.json.tmp onto session.json. On Windows a file that anything else has open (the page listing the saved reports, a virus scanner
    looking at the file just written) cannot be replaced at that moment. The save waits and tries again."""

    def test_a_save_that_finds_the_file_busy_tries_again(self):
        from fdd_utils.report import session as RS
        s = self.session()
        real, calls, waits = os.replace, [], []
        def busy_twice(src, dst):
            calls.append(1)
            if len(calls) <= 2:
                raise PermissionError(13, "Access is denied")
            return real(src, dst)
        s.instructions = "written on the third try"
        with mock.patch.object(RS.os, "replace", busy_twice), mock.patch.object(RS.time, "sleep", waits.append):
            path = s.save()
        self.assertEqual((len(calls), len(waits)), (3, 2))
        self.assertIn("written on the third try", path.read_text(encoding="utf-8"))
        self.assertEqual([p.name for p in Path(s.folder).iterdir() if ".tmp" in p.name], [])                    # nothing is left beside it

    def test_a_file_that_stays_busy_is_said_and_the_last_good_save_is_still_there(self):
        from fdd_utils.report import session as RS
        s = self.session()
        before = (Path(s.folder) / "session.json").read_text(encoding="utf-8")
        s.instructions = "never written"
        def always(src, dst):
            raise PermissionError(13, "Access is denied")
        with mock.patch.object(RS.os, "replace", always), mock.patch.object(RS.time, "sleep", lambda seconds: None):
            with self.assertRaises(PermissionError):
                s.save()
        self.assertEqual((Path(s.folder) / "session.json").read_text(encoding="utf-8"), before)
        self.assertEqual([p.name for p in Path(s.folder).iterdir() if ".tmp" in p.name], [])

    def test_two_threads_saving_while_a_third_lists_the_sessions(self):
        """The run saves after every turn while the page lists the saved reports and may save a remark."""
        import threading
        s = self.session()
        errors = []
        def save():
            for _ in range(40):
                try:
                    s.save()
                except Exception as exc:                                     # noqa: BLE001
                    errors.append(f"{type(exc).__name__}: {exc}")
        def read():
            for _ in range(40):
                try:
                    product.list_sessions(5)
                except Exception as exc:                                     # noqa: BLE001
                    errors.append(f"{type(exc).__name__}: {exc}")
        threads = [threading.Thread(target=save), threading.Thread(target=save), threading.Thread(target=read)]
        for t in threads:
            t.start()
        for t in threads:
            t.join()
        self.assertEqual(errors, [])
        self.assertEqual(product.open_report(s.id, read_only=True).id, s.id)

    # The review of e49c431, D1: every copy of a report holds the whole of it and saved the whole of it.

    def test_a_remark_from_a_window_opened_before_a_run_does_not_undo_the_run(self):
        s = self.session()
        window = product.open_report(s.folder)
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        text = lambda report: {key: [p.rendered for p in section.paragraphs] for key, section in report.report.sections.items()}
        product.add_remark(window, "AR", "Ask for the ageing.", by="reviewer")
        again = product.open_report(s.folder)
        self.assertEqual(text(again), text(s))
        self.assertEqual([r["text"] for r in again.report.sections["AR"].remarks], ["Ask for the ageing."])
        self.assertEqual((again.outcome["status"], len(again.conversation)), ("submitted", len(s.conversation)))
        self.assertTrue(product.catch_up(s))                                 # and the first window has the remark when it next looks
        self.assertEqual([r["text"] for r in s.report.sections["AR"].remarks], ["Ask for the ageing."])
        self.assertFalse(product.catch_up(s))

    def test_while_a_run_goes_on_no_other_copy_changes_the_report(self):
        s = self.session()
        window, tried = product.open_report(s.folder), []

        def meanwhile(event):
            if event.get("type") != "tool" or tried or "Cash" not in s.report.sections or not s.report.sections["Cash"].paragraphs:
                return
            for change in (lambda: product.add_remark(window, "AR", "Too early."), lambda: product.type_paragraph(window, "AR", "My own words."),
                           lambda: self.run_agent(window, DemoAnalyst())):
                with self.assertRaises(product.ProductError) as stopped:
                    change()
                tried.append(str(stopped.exception))
            tried.append(product.export_report(window, str(self.tmp / "meanwhile.pptx"))["deck"])                            # the deck of what is saved so far, and the run is none the worse
        out = product.run_report(s, provider=self.provider(DemoAnalyst()), on_event=meanwhile)
        self.assertEqual(out["status"], "submitted")
        self.assertEqual([("worked on in another window" in t) for t in tried], [True, True, True, False])
        self.assertTrue(os.path.exists(tried[3]))
        again = product.open_report(s.folder)
        self.assertEqual(self.snapshot(again), self.snapshot(s))
        self.assertEqual(again.report.sections["AR"].remarks, [])
        product.add_remark(window, "AR", "Now it is.")                       # the run is over
        self.assertEqual([r["text"] for r in product.open_report(s.folder).report.sections["AR"].remarks], ["Now it is."])

    def test_a_save_over_what_another_copy_saved_is_refused(self):
        from fdd_utils.report.session import SavedElsewhere
        s = self.session()
        window = product.open_report(s.folder)
        product.add_remark(s, "AR", "Kept.")
        saved = (Path(s.folder) / "session.json").read_text(encoding="utf-8")
        with self.assertRaises(SavedElsewhere):
            window.save()
        self.assertEqual((Path(s.folder) / "session.json").read_text(encoding="utf-8"), saved)

    def test_a_person_does_not_accept_or_replace_a_text_they_have_not_seen(self):
        s = self.session()
        pin = self.tool(s, "pin_evidence", sheet="Capex plan", cells="C5")["ref"]
        self.assertTrue(self.tool(s, "write_section", section="Cost", paragraphs=[{"text": "The budget has {{%s}} for it." % pin}])["ok"])
        s.save()
        window = product.open_report(s.folder)
        self.assertTrue(self.tool(s, "write_section", section="Cost", paragraphs=[{"text": "It cost {{%s}}." % pin}])["ok"])
        s.save()
        with self.assertRaises(product.ProductError) as stopped:
            product.accept_mark(window, "Cost", window.report.sections["Cost"].paragraphs[0].id, "FIGURE_AS_READ")
        self.assertIn("changed in another window", str(stopped.exception))
        self.assertEqual(product.open_report(s.folder).report.sections["Cost"].accepted, [])
        product.accept_mark(window, "Cost", window.report.sections["Cost"].paragraphs[0].id, "FIGURE_AS_READ")                # it is shown as it reads now, and they read it
        self.assertEqual([a["text"] for a in product.open_report(s.folder).report.sections["Cost"].accepted], [window.report.sections["Cost"].paragraphs[0].rendered])

    def test_the_lock_holds_between_programs_and_ends_with_the_one_that_has_it(self):
        import subprocess
        import sys
        from fdd_utils.report import session as RS
        lock = self.tmp / "in_use.lock"
        code = "import sys, time; from pathlib import Path; from fdd_utils.report.session import _lock; held = _lock(Path(sys.argv[1])); print('held', flush=True); time.sleep(60)"
        other = subprocess.Popen([sys.executable, "-c", code, str(lock)], stdout=subprocess.PIPE, text=True, cwd=str(Path(__file__).resolve().parents[1]))
        try:
            self.assertEqual(other.stdout.readline().strip(), "held")
            with self.assertRaises(RS.SavedElsewhere):
                RS._lock(lock)
        finally:
            other.kill()                                                     # as a program that crashed: it lets go of nothing itself
            other.wait()
            other.stdout.close()
        RS._unlock(RS._lock(lock))

    def test_a_report_is_opened_again_after_the_data_folder_was_moved(self):
        """2026-12-23: the product took another folder, and its data moved there. A saved report names its workbook by the whole path."""
        s = self.session(product.keep_upload("Project Alder (final).xlsx", Path(self.book()).read_bytes()))
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        written = self.snapshot(s)
        moved = self.tmp / "elsewhere" / "data"
        moved.parent.mkdir()
        paths.data_dir().rename(moved)
        os.environ["FDD_AGENTIC_DATA"] = str(moved)
        again = product.open_report(s.id)
        self.assertEqual((self.snapshot(again), again.workbook_changed), (written, ""))
        self.assertTrue(Path(again.source.workbook_path).is_relative_to(moved), again.source.workbook_path)
        self.assertEqual(product.export_report(again, str(self.tmp / "again.pptx"))["status"], "review_required")
        row = json.loads((moved / "sessions" / s.id / "session.json").read_text(encoding="utf-8"))
        row["load"]["workbook"] = "C:\\Users\\someone\\old\\data\\uploads\\" + Path(again.source.workbook_path).name       # written on Windows, opened anywhere
        (moved / "sessions" / s.id / "session.json").write_text(json.dumps(row), encoding="utf-8")
        self.assertEqual(self.snapshot(product.open_report(s.id)), written)
        Path(again.source.workbook_path).rename(paths.output_dir() / Path(again.source.workbook_path).name)      # where `demo` leaves its own
        self.assertEqual(self.snapshot(product.open_report(s.id)), written)
        next(paths.output_dir().glob("Project Alder*")).unlink()
        with self.assertRaises(product.ProductError):                        # and one that is nowhere is said to be missing
            product.open_report(s.id)


if __name__ == "__main__":
    unittest.main()
