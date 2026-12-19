"""The connected workflow pieces added for the company acceptance -- offline, scripted models, no provider.

    python ad-hoc/workbench/test_agent_workflow.py

Accounting (reasoning inside completion, the reported model id, retries, output allowance), the three configurations on the same
request (Flash-only, Pro-only, Flash->Pro), task kinds that start on the escalation model, the dry-run request preview, the new
reading tools (component pages, mapping explanation, value provenance), manual mapping overrides (user-only, persisted, rebinding
drafts), the deck state and partial updates, the first-generation path, and claims that try to pass by relabelling themselves.
"""
from __future__ import annotations

import copy
import json
import os
import re
import stat
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

from fdd_utils.agent import controller as C
from fdd_utils.agent import harness as H  # noqa: E402
from fdd_utils.agent import routing as R  # noqa: E402
from fdd_utils.agent import tools as T  # noqa: E402
from fdd_utils.agent import workspace as W
from fdd_utils.agent import inquiry as IQ  # noqa: E402
from fdd_utils.agent.session import capture_context, context_changes  # noqa: E402
from fdd_utils.ai import claims as cl  # noqa: E402
from test_agent_controller import Policy, evidence_of, returned, tool, total_ref  # noqa: E402
from test_workspace import ACCOUNT, OTHER, P1, P2, PLAIN_AGENT, answer_policy, build, session_on, write_book  # noqa: E402


def reply(content="{}", **usage):
    def call(system, user, max_tokens):
        call.max_tokens = max_tokens
        return {"content": content, **usage}
    return call


def spec(role, call, model="m", **kw):
    return R.RoleSpec(role, call, provider="scripted", model=model, **kw)


# -- the books ----------------------------------------------------------------------------------------------------------------------

class Books(unittest.TestCase):
    def test_reasoning_inside_completion_is_shown_and_not_added(self):
        router = R.RoutedModel(spec("primary", reply("x", prompt_tokens=100, completion_tokens=50, reasoning_tokens=30)))
        router("s", "u", 200)
        record = router.budget.records[0]
        self.assertEqual((record.charged, record.reasoning, record.reasoning_separate), (150, 30, False))
        self.assertIn("shown, not added", router.budget.summary()["reasoning_basis"])

    def test_a_provider_that_counts_reasoning_outside_completion_has_it_added_once(self):
        router = R.RoutedModel(spec("primary", reply("x", prompt_tokens=100, completion_tokens=10, reasoning_tokens=40)))
        router("s", "u", 200)
        record = router.budget.records[0]
        self.assertTrue(record.reasoning_separate)
        self.assertEqual(record.charged, 150)

    def test_the_model_the_provider_says_answered_is_recorded_beside_the_configured_one(self):
        router = R.RoutedModel(spec("primary", reply("x", prompt_tokens=1, completion_tokens=1, model_reported="gw-model-2026-08-13"), model="gw-model"))
        router("s", "u", 10)
        record = router.budget.records[0]
        self.assertEqual((record.model, record.model_reported), ("gw-model", "gw-model-2026-08-13"))
        self.assertEqual(router.budget.summary()["by_role"]["primary"]["models_reported"], ["gw-model-2026-08-13"])

    def test_retries_are_counted_by_why_they_happened(self):
        calls = {"n": 0}

        def flaky(system, user, max_tokens):
            calls["n"] += 1
            if calls["n"] == 1:
                raise RuntimeError("gateway timeout at https://gw.example/v1")
            return {"content": "x"}
        router = R.RoutedModel(spec("primary", flaky))
        router.begin_turn(1)
        with self.assertRaises(RuntimeError):
            router("s", "u", 10)
        router("s", "u", 10)                                           # after a failed call
        router.mark_last_reply_unused()
        router("s", "u", 10)                                           # after a discarded reply
        router.note_rejection()
        router("s", "u", 10)                                           # after the gate sent the answer back
        afters = [r.after for r in router.budget.records]
        self.assertEqual(afters, ["", "failed", "discarded", "rejected"])
        self.assertEqual(router.budget.summary()["retries"], {"after_failed_call": 1, "after_discarded_reply": 1, "after_rejection": 1})
        self.assertNotIn("gw.example", json.dumps(router.budget.to_dict()))

    def test_a_purpose_given_a_wider_output_passes_the_role_cap_and_its_reply_says_the_ceiling(self):
        # 2026-12-06: with agent.explore the survey's and the findings' replies were cut at a role max_output of 1500 whatever the step asked
        call = reply("x")
        router = R.RoutedModel(spec("primary", call, max_output=1500))
        router.purpose_output = {"findings": 6000}
        out = router.call_as("primary", "s", "u", 6000, "findings")
        self.assertEqual((call.max_tokens, out["ceiling"]), (6000, 6000))
        out = router.call_as("primary", "s", "u", 6000, "writer")
        self.assertEqual(call.max_tokens, 1500, "every other purpose keeps the role's cap")
        self.assertNotIn("ceiling", out)
        router.call_as("primary", "s", "u", 3000, "findings")
        self.assertEqual(call.max_tokens, 3000, "the step's own ask still holds under the wider cap")

    def test_the_widened_ceiling_reaches_the_provider_request_through_the_sessions_own_client(self):
        # 2026-12-06, the third real run: the router widened findings to 6000 and the client clamped it back to the role's 1500. The test above
        # stopped at the role's call; this one goes through WorkSession._spec and AIClientModel to what get_response is asked for.
        sent = []

        class Client:
            def __init__(self, model_type="", agent_name="", language="", model_name=None):
                self.model_type, self.config_details = model_type, {"chat_model": "m"}

            def get_response(self, user, system, temperature=0.1, max_tokens=None, **kw):
                sent.append(max_tokens)
                return {"content": "x"}

        from fdd_utils.agent.workspace import WorkSession
        work = WorkSession.__new__(WorkSession)
        work._clients, work.source, work.config = {}, SimpleNamespace(language="Chi"), {"agent": {"explore": True}}
        with mock.patch("fdd_utils.ai.client.AIClient", Client):
            role = work._spec("primary", {"provider": "dashscope", "model": "m", "max_output": 1500})
        router = R.RoutedModel(role)
        router.purpose_output = {"findings": 6000, "survey": 6000}
        router.call_as("primary", "s", "u", 6000, "findings")
        router.call_as("primary", "s", "u", 3000, "survey")
        router.call_as("primary", "s", "u", 6000, "writer")
        self.assertEqual(sent, [6000, 3000, 1500], "the provider is asked for the widened ceiling; the writer keeps the role's cap")

    def test_the_session_router_widens_the_survey_and_findings_only_with_explore(self):
        from fdd_utils.agent.workspace import WorkSession
        work = WorkSession.__new__(WorkSession)
        work.model, work.escalation, work.model_type, work.model_name = reply("x"), None, "", "m"
        work.policy, work.shared = R.Policy(), R.SharedBudget()
        work.config = {"agent": {"explore": True, "explore_max_output": 5000}}
        self.assertEqual(work._router().purpose_output, {"survey": 5000, "findings": 5000})
        work.config = {"agent": {"harness": False}}
        self.assertEqual(work._router().purpose_output, {})

    def test_a_role_output_allowance_caps_the_call_and_is_what_the_cap_reserves(self):
        call = reply("x")
        router = R.RoutedModel(spec("primary", call, max_output=300), budget=R.SharedBudget(R.Limits(max_tokens=400)))
        router("s", "u", 1500)
        self.assertEqual((call.max_tokens, router.budget.records[0].max_output), (300, 300))
        with self.assertRaises(R.BudgetExhausted):                     # 300 reserved again on top of what was charged
            R.RoutedModel(spec("primary", reply("x"), max_output=600), budget=R.SharedBudget(R.Limits(max_tokens=400)))("s", "u", 1500)
        self.assertIn("not a hard limit", router.budget.summary()["reservation"])


# -- routing: configured task kinds, and the three configurations on the same request -----------------------------------------------

class Configurations(unittest.TestCase):
    def test_a_configured_task_kind_starts_on_the_escalation_model_within_the_caps(self):
        router = R.RoutedModel(spec("primary", reply()), spec("escalation", reply()), policy=R.Policy(mode="escalate", escalate_tasks=["adjustment_bridge"]))
        started = router.begin_turn(1, R.task_kinds("请解释应收账款的调整差异"))
        self.assertEqual((router.role, started["reason"]), ("escalation", "configured_task"))
        self.assertIsNone(router.begin_turn(2, R.task_kinds("应收账款余额是多少？")))
        self.assertEqual(router.role, "primary")
        capped = R.RoutedModel(spec("primary", reply()), spec("escalation", reply()), policy=R.Policy(mode="escalate", escalate_tasks=["adjustment_bridge"]),
                               budget=R.SharedBudget(R.Limits(max_escalations=0)))
        self.assertIsNone(capped.begin_turn(1, ["adjustment_bridge"]))
        single = R.RoutedModel(spec("primary", reply()), policy=R.Policy(mode="single", escalate_tasks=["adjustment_bridge"]))
        self.assertIsNone(single.begin_turn(1, ["adjustment_bridge"]))

    def _work(self, model, escalation=None, mode="single", prepare=False):
        tmp = tempfile.mkdtemp(prefix="cfg_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        # the tool loop's rules are what these tests hold: the prepared write is tested on its own (PreparedWrite)
        return W.WorkSession(source, model=model, escalation=escalation, model_name="m", policy=R.Policy(mode=mode), budget=C.Budget(max_steps=8),
                             prepare=prepare)

    def test_flash_only_pro_only_and_flash_then_pro_run_the_same_request_on_one_set_of_books(self):
        from test_routing import handoff_reader_policy, wrong_amount_policy
        request = "应收账款期末余额是多少？"
        flash = self._work(answer_policy())
        pro = self._work(answer_policy())
        routed = self._work(wrong_amount_policy(), escalation=handoff_reader_policy([]), mode="escalate")
        turns = {name: work.ask(request) for name, work in (("flash_only", flash), ("pro_only", pro), ("routing", routed))}
        for name, turn in turns.items():
            self.assertTrue(turn.ok, (name, turn.report))
        self.assertEqual(set(flash.shared.summary()["by_role"]), {"primary"})
        self.assertEqual(set(routed.shared.summary()["by_role"]), {"primary", "escalation"})
        books = routed.shared.summary()
        self.assertEqual(books["escalations"], 1)
        self.assertEqual(books["calls"], sum(v["calls"] for v in books["by_role"].values()))
        self.assertEqual(turns["routing"].report["routing"]["escalations"][0]["reason"], "capability")


    def test_in_edit_mode_failed_validations_are_not_progress_and_repeated_ones_escalate(self):
        attempts = {"n": 0}

        def wrong_each_time(user, results):
            view = evidence_of(results)
            if view is None and "TOOL get_account_evidence(" not in user:
                return tool("get_account_evidence", account=ACCOUNT)
            view = view or cl.evidence_view(self._source.contracts[ACCOUNT])
            attempts["n"] += 1
            amount = 150.0 + attempts["n"]                                   # a different wrong figure each time: a new digest, still wrong
            return tool("validate_candidate", account=ACCOUNT, claims=[{"account": ACCOUNT, "kind": "amount", "periods": [P2],
                        "cites": [total_ref(view, P2)], "text": f"2025年12月31日应收账款余额{amount:.1f}万元"}])

        def fixes_it(user, results):
            names = [n for n, _ in results]
            view = cl.evidence_view(self._source.contracts[ACCOUNT])
            if "validate_candidate" in names and any(r.get("ok") for n, r in results if n == "validate_candidate"):
                return {"done": {"account": ACCOUNT, "export": False, "summary": "fixed"}}
            return tool("validate_candidate", account=ACCOUNT, claims=[{"account": ACCOUNT, "kind": "amount", "periods": [P2],
                        "cites": [total_ref(view, P2)], "text": "2025年12月31日应收账款余额130.0万元"}])
        work = self._work(Policy(wrong_each_time), escalation=Policy(fixes_it), mode="escalate")
        self._source = work.source
        turn = work.edit("重写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        routing = turn.report["routing"]
        self.assertEqual([e["reason"] for e in routing["escalations"]], ["capability"])
        self.assertEqual(attempts["n"], 2)                                   # two rejected drafts, then the second model


# -- the dry-run request preview and the thinking body ---------------------------------------------------------------------------

class Preview(unittest.TestCase):
    def _client(self, model_type="dashscope", details=None):
        from fdd_utils.ai.client import AIClient
        client = AIClient.__new__(AIClient)
        client.model_type, client.use_heuristic = model_type, False
        client.config_details = dict(details or {"chat_model": "gw-flash"})
        client.model = client.config_details["chat_model"]
        client.temperature, client.max_tokens, client.top_p = 0.1, 1000, None
        client.frequency_penalty = client.presence_penalty = None
        client.logger = __import__("logging").getLogger("test.preview")
        client.client = SimpleNamespace(base_url="https://gateway.internal.example.com/v1")
        return client

    def test_the_declared_thinking_body_is_sent_only_when_declared_and_asked_for(self):
        declared = self._client(details={"chat_model": "m", "thinking_extra_body": {"on": {"enable_thinking": True}, "off": {"enable_thinking": False}}})
        self.assertEqual(declared._thinking_extra_body(True, None), {"enable_thinking": True})
        self.assertEqual(declared._thinking_extra_body(False, None), {"enable_thinking": False})
        self.assertIsNone(declared._thinking_extra_body(None, None))
        self.assertIsNone(self._client()._thinking_extra_body(True, None))

    def test_the_preview_runs_the_clients_own_request_code_and_sends_nothing(self):
        from fdd_utils.agent import probe
        client = self._client(details={"chat_model": "gw-flash", "thinking_extra_body": {"on": {"enable_thinking": True}}})
        role = SimpleNamespace(client=client, provider="dashscope", requested_provider="dashscope", provider_fallback=False, chat_model="gw-flash",
                               thinking="on", reasoning_effort="", thinking_applied=True, thinking_unverified=True, max_output=700,
                               params={"allow_thinking": True})
        out = probe.preview(role)
        self.assertEqual((out["model"], out["max_output"], out["extra_body"]), ("gw-flash", 700, {"enable_thinking": True}))
        self.assertTrue(out["thinking_unverified"])
        self.assertFalse(out["sent"])
        self.assertEqual(out["endpoint_host"], "*.example.com")         # the address itself is not shown
        self.assertNotIn("internal", json.dumps(out))
        self.assertEqual(client.client.base_url, "https://gateway.internal.example.com/v1")     # the real client is put back

    def test_a_role_that_falls_back_to_another_provider_is_refused_in_the_working_session(self):
        tmp = tempfile.mkdtemp(prefix="fb_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        work = W.WorkSession(session_on(book), model_type="dashscope", config={"agent": {}})
        fake = SimpleNamespace(provider="deepseek", provider_fallback=True, chat_model="deepseek-chat", thinking_applied=False, thinking_unverified=False)
        with mock.patch.object(C, "AIClientModel", lambda **kw: fake):
            with self.assertRaisesRegex(ValueError, "fall back"):
                work._router()
            work.config = {"agent": {"allow_provider_fallback": True}}
            work._clients.clear()
            self.assertEqual(work._router().roles["primary"].provider_requested, "dashscope")


# -- the reading tools -----------------------------------------------------------------------------------------------------------

class ReadingTools(unittest.TestCase):
    def test_components_come_in_pages_with_refs_that_become_citable(self):
        rows = [(f"公司{i:02d}", "detail", {P1: 1000 * (i + 1), P2: 2000 * (i + 1)}) for i in range(14)]
        rows.append(("Total", "total", {P1: sum(1000 * (i + 1) for i in range(14)), P2: sum(2000 * (i + 1) for i in range(14))}))
        source = session_on(os.path.join(tempfile.mkdtemp(), "wb.xlsx"), rows=rows)
        view = T.call_tool(source, "get_account_evidence", {"account": ACCOUNT}).data
        self.assertGreater(view["components_not_shown"], 0)
        first = T.call_tool(source, "get_account_components", {"account": ACCOUNT, "period": P2, "limit": 10})
        self.assertTrue(first.ok, first.error)
        self.assertEqual((first.data["total_components"], first.data["returned"], first.data["next_offset"]), (14, 10, 10))
        second = T.call_tool(source, "get_account_components", {"account": ACCOUNT, "period": P2, "offset": 10, "limit": 10})
        self.assertEqual((second.data["returned"], second.data["next_offset"]), (4, None))
        refs = {c["ref"] for c in first.data["components"]} | {c["ref"] for c in second.data["components"]}
        self.assertEqual(len(refs), 14)
        self.assertTrue(set(second.basis) <= refs | set(second.basis))
        self.assertTrue(set(c["ref"] for c in second.data["components"]) <= set(second.basis))     # the controller learns these refs
        past = T.call_tool(source, "get_account_components", {"account": ACCOUNT, "offset": 99})
        self.assertEqual(past.error["code"], "NOT_FOUND")
        bad = T.call_tool(source, "get_account_components", {"account": ACCOUNT, "period": "2019-12-31"})
        self.assertEqual(bad.error["code"], "NOT_FOUND")
        self.assertEqual(first.data["source"]["source_version"], source.source_version)
        self.assertTrue(first.data["limits"]["values"])

    def test_the_mapping_explanation_names_candidates_ambiguity_and_overrides_and_changes_nothing(self):
        source = session_on(os.path.join(tempfile.mkdtemp(), "wb.xlsx"))
        source.resolution = {"resolved": {ACCOUNT: {"sheet_name": "AR", "resolution_method": "alias", "score": 96.0, "matched_alias": "应收账款"}},
                             "ambiguities": {ACCOUNT: [{"sheet_name": "AR", "score": 96.0}, {"sheet_name": "AR (2)", "score": 95.5}]},
                             "candidate_map": {}, "override_issues": [{"mapping_key": ACCOUNT, "issue_type": "invalid_override"}],
                             "unresolved_sheets": [{"sheet_name": "Misc"}]}
        source.load_params = {"mapping_overrides": {ACCOUNT: "AR"}}
        before = source.source_version
        out = T.call_tool(source, "explain_mapping", {"account": ACCOUNT})
        self.assertTrue(out.ok, out.error)
        d = out.data
        self.assertEqual((d["sheet"], d["method"], d["ambiguous"], d["runner_up_gap"]), ("AR", "alias", True, 0.5))
        self.assertEqual(d["override"], {"applied": True, "sheet": "AR"})
        self.assertEqual([c["sheet_name"] for c in d["candidates"]], ["AR", "AR (2)"])
        self.assertEqual(len(d["override_issues"]), 1)
        self.assertIn("only the user", d["limits"]["decides"])
        self.assertEqual(source.source_version, before)
        self.assertFalse([n for n in T.TOOLS if "override" in n], "no tool can change a mapping")

    def test_a_figure_found_twice_on_its_row_is_ambiguous_and_none_is_chosen(self):
        from openpyxl import Workbook
        tmp = tempfile.mkdtemp()
        path = os.path.join(tmp, "wb.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "AR"
        ws["A1"], ws["A2"] = "应收账款", "人民币千元"
        for r, (name, a, b) in enumerate([("甲公司", 700, 700), ("乙公司", 400, 300), ("合计", 1100, 1000)], 4):
            ws.cell(r, 1, name), ws.cell(r, 2, a), ws.cell(r, 3, b)
        wb.save(path)
        rows = [("甲公司", "detail", {P1: 700000, P2: 700000}), ("乙公司", "detail", {P1: 400000, P2: 300000}),
                ("Total", "total", {P1: 1100000, P2: 1000000})]
        source = session_on(path, rows=rows)
        ref = next(f["ref"] for f in source.contracts[ACCOUNT].facts if f["line"] == "甲公司" and f["period"] == P2)
        out = T.call_tool(source, "read_source_block", {"account": ACCOUNT, "ref": ref})
        self.assertTrue(out.ok, out.error)
        prov = out.data["figure_provenance"]
        self.assertEqual((prov["exact"], prov["status"], len(prov["candidates"])), (False, "ambiguous", 2))
        ref_b = next(f["ref"] for f in source.contracts[ACCOUNT].facts if f["line"] == "乙公司" and f["period"] == P2)
        one = T.call_tool(source, "read_source_block", {"account": ACCOUNT, "ref": ref_b}).data["figure_provenance"]
        self.assertEqual((one["exact"], one["status"]), (False, "one_candidate"))


# -- manual mapping overrides: the user's, persisted, rebinding drafts ------------------------------------------------------------

class MappingOverrides(unittest.TestCase):
    def test_an_override_is_the_users_changes_the_source_version_rebinds_drafts_and_survives_a_reopen(self):
        tmp = tempfile.mkdtemp(prefix="ovr_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        seen = []

        def load(cls_or_none=None, **kw):
            seen.append(dict(kw.get("mapping_overrides") or {}))
            fresh = session_on(book)
            overrides = kw.get("mapping_overrides") or {}
            fresh.binding.mapping = "ovr-" + "-".join(f"{k}={v}" for k, v in sorted(overrides.items())) if overrides else ""
            for contract in fresh.contracts.values():
                contract.binding = fresh.binding.to_dict()
            fresh.load_params = {"workbook": book, "mapping_overrides": dict(overrides)}
            return fresh
        path = os.path.join(W.DEFAULT_DIR, f"test-override-{os.getpid()}.agent-session.json")
        with mock.patch.object(W.SourceSession, "load", side_effect=lambda **kw: load(**kw)):
            work = W.WorkSession.open(book, session_path=path, model=answer_policy(), budget=C.Budget(max_steps=6))
            work.ask("应收账款期末余额是多少？")
            work.report("把这段放入报告")
            before = work.source.source_version
            self.assertTrue(work.source.candidates[ACCOUNT].accepted)
            result = work.set_mapping_override(ACCOUNT, "AR")
            self.assertTrue(result.get("ok"), result)
            self.assertNotEqual(work.source.source_version, before)
            effect = next(e for e in result["candidate_effects"] if e["account"] == ACCOUNT)
            self.assertIn(effect["status"], ("carried_changed", "invalidated"))
            self.assertFalse(work.source.candidates[ACCOUNT].accepted)          # what the person accepted was read another way
            self.assertTrue(any("mapping override" in r for r in effect["reasons"]), effect["reasons"])
            self.assertEqual(work.events[-1]["type"], "mapping_override")
            self.assertEqual(work.events[-1]["by"], "user")
            reopened = W.WorkSession.open(session_path=path, model=answer_policy())
            self.assertEqual(reopened.mapping_overrides, {ACCOUNT: "AR"})
            self.assertEqual(seen[-1], {ACCOUNT: "AR"})
            cleared = reopened.clear_mapping_override(ACCOUNT)
            self.assertTrue(cleared.get("ok"))
            self.assertEqual(reopened.mapping_overrides, {})
        os.remove(path)

    def test_the_source_version_is_unchanged_when_there_is_no_override(self):
        from fdd_utils.ai import evidence_contract as ec
        plain = ec.SourceBinding(workbook_sha256="abc", sheet="Financials")
        self.assertEqual(plain.source_version, ec.SourceBinding(workbook_sha256="abc", sheet="Financials", mapping="").source_version)
        self.assertNotEqual(plain.source_version, ec.SourceBinding(workbook_sha256="abc", sheet="Financials", mapping="x").source_version)


# -- what a draft rests on: the tab, the unit, the mapping ---------------------------------------------------------------------------

class SourceProfile(unittest.TestCase):
    def test_a_change_of_tab_unit_or_override_is_named_even_when_every_figure_is_the_same(self):
        contract = build()
        cl.standard_derived(contract)
        claims = [{"account": ACCOUNT, "kind": "amount", "periods": [P2], "cites": [total_ref(cl.evidence_view(contract), P2)],
                   "text": "2025年12月31日应收账款余额130.0万元"}]
        context = capture_context(contract, claims, {}, {"sheet": "AR", "multiplier": 1000, "mapping_method": "alias", "override": None})
        self.assertEqual(context_changes(contract, context, profile_now={"sheet": "AR", "multiplier": 1000, "mapping_method": "alias", "override": None}), [])
        moved = context_changes(contract, context, profile_now={"sheet": "AR (2)", "multiplier": 1, "mapping_method": "override", "override": "AR (2)"})
        text = " | ".join(moved)
        self.assertIn("now read from tab 'AR (2)'", text)
        self.assertIn("unit its tab is printed in changed", text)
        self.assertIn("manual mapping override changed", text)


# -- the deck, partial updates and the first deck ------------------------------------------------------------------------------------

class Decks(unittest.TestCase):
    def _work(self, **kw):
        tmp = tempfile.mkdtemp(prefix="deck_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book, "entity": "甲实体"}
        return W.WorkSession(source, model=answer_policy(), budget=C.Budget(max_steps=6), **kw), tmp

    def test_without_a_base_run_the_export_says_how_to_write_the_whole_entity_first(self):
        work, _ = self._work()
        work.ask("应收账款期末余额是多少？")
        work.report("把这段放入报告")
        out = work.export()
        self.assertFalse(out["ok"])
        self.assertEqual(out["error"]["code"], "NO_BASE_COMMENTARY")
        plan = out["error"]["first_generation"]
        self.assertIn("fdd_agent.py book", plan["steps"][0]["command"])
        self.assertIn("--entity", plan["steps"][0]["command"])
        self.assertIn("--session", plan["steps"][0]["command"])
        self.assertIn("fdd_agent.py export", plan["steps"][1]["command"])
        self.assertIn("not_offered", plan)

    def test_a_session_that_wrote_the_whole_book_exports_its_drafts_without_a_base_run(self):
        work, _ = self._work()
        work.ask("应收账款期末余额是多少？")
        work.report("把这段放入报告")
        work.deck["whole_book"] = {"at": "2026-11-19T00:00:00", "accounts": 1}
        with mock.patch.object(T, "call_tool") as call:
            call.return_value = T.ToolResult(tool="export_first_generation", ok=True, data={"path": "x.pptx", "delivery": {"status": "ready"}})
            out = work.export()
        self.assertEqual(call.call_args.args[1], "export_first_generation")
        self.assertTrue(out["ok"], out)

    def test_a_base_run_that_does_not_describe_the_workbook_is_refused_at_export(self):
        work, _ = self._work()
        work.source.base_results = {ACCOUNT: {"final": "旧"}}
        work.source.base_run_check = {"status": "mismatch", "reasons": ["identity differs -- entity"]}
        work.ask("应收账款期末余额是多少？")
        work.report("把这段放入报告")
        self.assertEqual(work.export()["error"]["code"], "BASE_RUN_MISMATCH")

    def test_the_deck_state_is_kept_in_the_session_file_and_comes_back(self):
        work, tmp = self._work()
        work.read_deck(os.path.join(tmp, "no-such.pptx"))
        self.assertEqual(work.deck["read"]["error"], "NO_SUCH_FILE")
        work.deck["last_update"] = {"complete": False, "unfinished": [{"action": "conflict"}]}
        path = work.save(os.path.join(W.DEFAULT_DIR, f"test-deck-{os.getpid()}.agent-session.json"))
        data = json.load(open(path, encoding="utf-8"))
        self.assertEqual(data["deck"]["last_update"]["complete"], False)
        blob = json.dumps(data)
        self.assertNotIn("api_key", blob)
        self.assertNotIn('"config"', blob)
        if os.name != "nt":
            self.assertEqual(stat.S_IMODE(os.stat(path).st_mode), 0o600)
        restored = W.WorkSession(work.source, model=answer_policy())
        restored._restore(data)
        self.assertEqual(restored.deck["last_update"]["unfinished"], [{"action": "conflict"}])
        os.remove(path)

    def test_an_update_that_left_anything_is_partial_and_says_what_and_what_next(self):
        from fdd_utils.agent import updates as U
        from fdd_utils.pptx import lineage as L
        work, tmp = self._work()
        deck = os.path.join(tmp, "returned.pptx")
        Path(deck).write_bytes(b"pptx")
        report = {"summary": {"conflict": 1, "auto_update": 1}, "mode": "full",
                  "actions": [{"element": "e1", "action": "conflict", "reason": "the user edited the paragraph and a figure moved"},
                              {"element": "e2", "action": "auto_update", "reason": "a figure moved"}]}
        manifest = {"elements": [{"id": "e1", "account": ACCOUNT}, {"id": "e2", "account": "现金"}]}
        applied = {"applied": [], "skipped": [{"element": "e1", "action": "conflict", "reason": "the user edited the paragraph and a figure moved"}],
                   "out_path": os.path.join(tmp, "out.pptx"), "touched_slides": []}
        with mock.patch.object(U, "analyze_returned", return_value=report), mock.patch.object(L, "read_manifest", return_value=manifest), \
                mock.patch.object(U, "apply_updates", return_value=applied), mock.patch.object(L, "restamp", return_value=None), \
                mock.patch("fdd_utils.agent.export.layout_problems", return_value={"problems": []}):
            out = work.update_deck(deck, os.path.join(tmp, "out.pptx"))
        self.assertTrue(out["ok"], out)
        data = out["data"]
        self.assertFalse(data["complete"])
        self.assertEqual({u["action"] for u in data["unfinished"]}, {"conflict", "needs_candidate"})
        self.assertTrue(any("conflicts" in s for s in data["next_steps"]))
        self.assertEqual(data["original_kept"], deck)
        self.assertFalse(work.deck["last_update"]["complete"])
        self.assertEqual(Path(deck).read_bytes(), b"pptx")                    # the returned deck itself is never written


# -- the app panel opens the session with what the app holds ----------------------------------------------------------------------------

class PanelOpen(unittest.TestCase):
    def test_the_panel_passes_the_apps_overrides_and_lets_configured_agent_models_decide(self):
        from fdd_utils.ui import agent_panel as P
        state = {"temp_path": "wb.xlsx", "entity_name": "E", "selected_sheet": "Financials", "last_run_folder": "run_1",
                 "mapping_overrides": {"应收账款": "AR"}, "model_type": "local", "model_name": "qwen"}
        seen = {}
        with mock.patch.object(W.WorkSession, "open", side_effect=lambda *a, **k: seen.update(k) or "work"), \
                mock.patch("fdd_utils.agent.flag.role_config", return_value={"provider": "dashscope", "model": "flash"}):
            P._open_work(state)
        self.assertEqual(seen["mapping_overrides"], {"应收账款": "AR"})
        self.assertEqual((seen["model_type"], seen["model_name"]), ("", None))       # agent.models.primary decides
        with mock.patch.object(W.WorkSession, "open", side_effect=lambda *a, **k: seen.update(k) or "work"), \
                mock.patch("fdd_utils.agent.flag.role_config", return_value={"provider": "", "model": ""}):
            P._open_work(state)
        self.assertEqual((seen["model_type"], seen["model_name"]), ("local", "qwen"))  # nothing configured: the sidebar's model


# -- a wrong figure cannot pass by relabelling itself ------------------------------------------------------------------------------------

class Relabelling(unittest.TestCase):
    def test_the_same_wrong_sentence_fails_whatever_kind_inference_or_cross_account_it_declares(self):
        contract = build()
        cl.standard_derived(contract)
        ref = total_ref(cl.evidence_view(contract), P2)
        base = {"account": ACCOUNT, "periods": [P2], "cites": [ref], "text": "2025年12月31日应收账款余额150.0万元"}
        for variant in ({}, {"kind": "descriptive"}, {"kind": "cause"}, {"inference": True}, {"inference": "true"}, {"cross_account": True},
                        {"kind": "annualized", "inference": True}, {"periods": [P1, P2]}, {"cites": [ref, "D1"]}):
            claim = dict(base, **variant)
            outcome = cl.verify_candidate([claim], {ACCOUNT: contract}, default_account=ACCOUNT)
            self.assertFalse(outcome["ok"], variant)
            self.assertEqual(outcome["failed"] + outcome["unverified"], 1, variant)


# -- the prepared write: the controller reads, the model writes once, the verifier checks, a repair touches only what failed -------------

def writer_view(user):
    """The evidence JSON the prepared write puts in the prompt (one compact line after 'EVIDENCE for ...')."""
    return json.loads(user.split("EVIDENCE for", 1)[1].split("\n", 1)[1].split("\n\n", 1)[0])


class Writer:
    """A scripted writer: fn(system, user, n) -> the reply object; records what it was sent."""

    def __init__(self, fn):
        self.fn, self.systems, self.users = fn, [], []

    def __call__(self, system, user, max_tokens):
        self.systems.append(system)
        self.users.append(user)
        return {"content": json.dumps(self.fn(system, user, len(self.users)), ensure_ascii=False), "prompt_tokens": 100, "completion_tokens": 20}


def amount_claim(view, period, text):
    return {"kind": "amount", "periods": [period], "cites": [total_ref(view, period)], "text": text}


GOOD = "2025年12月31日应收账款余额130.0万元"


class DispatchAndOverview(unittest.TestCase):
    """The stronger model names the accounts it should write (one call); the summary band is written from the finished
    paragraphs and each sentence is verified against its own account."""

    def _work(self, primary, escalation):
        tmp = tempfile.mkdtemp(prefix="disp_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        return W.WorkSession(source, model=primary, escalation=escalation, model_name="m", policy=R.Policy(mode="escalate"),
                             budget=C.Budget(max_steps=8), prepare=True, config={"agent": {}})

    def test_an_account_given_to_the_stronger_model_starts_there_and_the_rest_on_the_cheaper(self):
        cheap = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})
        strong = Writer(lambda system, user, n: ({"pro": [ACCOUNT], "why": {ACCOUNT: "conflict"}} if "assign each account" in system
                                                 else {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}}))
        work = self._work(cheap, strong)
        plan = work.dispatch([ACCOUNT])
        self.assertEqual((plan["by"], plan["pro"]), ("model", [ACCOUNT]))
        self.assertIn('"must_address"', strong.users[0])
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual((len(cheap.users), len(strong.users)), (0, 2), "written by the stronger model from the first call")
        self.assertEqual(work.shared.records[0].purpose, "dispatch")
        # dispatched there, never the cheaper model's draft: no 'escalated' flag saying it was rejected (2026-11-09 review form)
        self.assertNotIn("escalated", [f["kind"] for f in work.source.candidates[ACCOUNT].flags or []])
        self.assertRegex(strong.users[1], r"LENGTH: about \d+ Chinese characters, as finished reports write this account")

    def test_an_unreadable_dispatch_reply_falls_back_to_the_rule_and_says_so(self):
        work = self._work(Writer(lambda *a: {}), Writer(lambda system, user, n: {"nonsense": 1}))
        plan = work.dispatch([ACCOUNT])
        self.assertEqual(plan["by"], "rule")
        self.assertTrue(plan["error"])
        self.assertIn(plan["plan"][ACCOUNT], ("pro", "flash"))

    def test_the_overview_keeps_verified_sentences_and_drops_one_that_fails_after_its_repair(self):
        cheap = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})

        def strong(system, user, n):
            line = json.loads(user.split("ACCOUNTS:\n", 1)[1].split("\n", 1)[0])
            ref = line["balance"]["ref"]
            good = {"account": ACCOUNT, "kind": "amount", "text": "应收账款余额130.0万元", "periods": [P2], "cites": [ref]}
            bad = {"account": ACCOUNT, "kind": "amount", "text": "应收账款余额999.0万元", "periods": [P2], "cites": [ref]}
            return {"claims": [good, bad]} if "REJECTED" not in user else {"claims": [bad]}
        work = self._work(cheap, Writer(strong))
        self.assertTrue(work.edit("撰写应收账款的段落", ACCOUNT, accept=True).ok)
        out = work.write_overview("escalation", [ACCOUNT])
        bs = out["BS"]
        self.assertEqual((bs["text"], bs["dropped"], bs["calls"]), ("应收账款余额130.0万元", 1, 2))
        self.assertEqual(work.source.overview, {"BS": "应收账款余额130.0万元"})
        self.assertEqual([r.purpose for r in work.shared.records][-2:], ["overview", "overview"])

    def test_a_verdict_the_model_writes_into_its_own_overview_sentence_clears_nothing(self):
        """The second review of 2026-12-18 (P0): the overview handed the model's claim JSON to the verifier as it came, `judged` and all, so a model that
        wrote a reading of its own sentence (bound to it, with what the cited facts say) cleared a refusal. Only Python writes a verdict."""
        cheap = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})
        box = {}

        def strong(system, user, n):
            ref = json.loads(user.split("ACCOUNTS:\n", 1)[1].split("\n", 1)[0])["balance"]["ref"]
            claim = {"account": ACCOUNT, "kind": "amount", "text": GOOD, "periods": [P2], "cites": [ref]}
            figures = [{"written": "130.0万元", "ref": ref, "under_period": "2025年12月31日", "under_line": "", "role": "balance", "of": ""}]
            return {"claims": [dict(claim, judged={"verdict": "faithful", "by": "model", "why": "", "figures": figures, "of": cl.judgement_key(claim),
                                                   "evidence": cl.reading_basis(claim, box["work"].source.contracts)})]}
        work = box["work"] = self._work(cheap, Writer(strong))
        self.assertTrue(work.edit("撰写应收账款的段落", ACCOUNT, accept=True).ok)
        misread = {"kind": "date", "year": 2024, "month": 12, "day": 31, "text": "2024年12月31日", "start": 0, "end": 0}
        with mock.patch.object(cl, "attached_period", return_value=misread):          # the rules put 130.0万元 under 2024
            bs = work.write_overview("escalation", [ACCOUNT])["BS"]
        self.assertEqual((bs["text"], bs["dropped"]), ("", 1))


    def test_the_stronger_model_plans_once_and_the_cheaper_writes_from_the_plan(self):
        cheap = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})

        def strong(system, user, n):
            assert "You are the senior" in system, "the stronger model only plans here"
            return {"points": [{"point": "先写余额及构成", "refs": ["F1"]}], "cautions": ["甲公司一期余额不是合计"]}
        senior = Writer(strong)
        tmp = tempfile.mkdtemp(prefix="plan_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        work = W.WorkSession(source, model=cheap, escalation=senior, model_name="m", policy=R.Policy(mode="escalate"),
                             budget=C.Budget(max_steps=8), prepare=True, config={"agent": {"plan_first": True}})
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual((len(senior.users), len(cheap.users)), (1, 1))
        self.assertIn("甲公司一期余额不是合计", cheap.users[0])
        self.assertIn("先写余额及构成", cheap.users[0])
        self.assertEqual([r.purpose for r in work.shared.records][:1], ["plan"])

    def test_the_overview_keeps_a_sentence_once_and_stops_at_the_bands_size(self):
        cheap = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})

        def strong(system, user, n):
            ref = json.loads(user.split("ACCOUNTS:\n", 1)[1].split("\n", 1)[0])["balance"]["ref"]
            one = {"account": ACCOUNT, "kind": "amount", "text": "应收账款余额130.0万元。", "periods": [P2], "cites": [ref]}
            long = dict(one, text="应收账款于报告期末的余额为130.0万元，" + "主要为租金及物业管理费应收款项，" * 6 + "。")
            return {"claims": [one, one, long]}
        work = self._work(cheap, Writer(strong))
        self.assertTrue(work.edit("撰写应收账款的段落", ACCOUNT, accept=True).ok)
        bs = work.write_overview("escalation", [ACCOUNT], chars=60)["BS"]
        self.assertEqual((bs["text"], bs["dropped"]), ("应收账款余额130.0万元。", 2))

    def test_the_overview_sentence_must_name_the_account_it_cites_and_one_that_does_not_is_repaired_or_left_out(self):
        cheap = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})

        def strong(system, user, n):
            ref = json.loads(user.split("ACCOUNTS:\n", 1)[1].split("\n", 1)[0])["balance"]["ref"]
            nameless = {"account": ACCOUNT, "kind": "amount", "text": "期末余额130.0万元", "periods": [P2], "cites": [ref]}
            named = dict(nameless, text="应收账款期末余额130.0万元")
            return {"claims": [named if "REJECTED" in user else nameless]}
        work = self._work(cheap, Writer(strong))
        self.assertTrue(work.edit("撰写应收账款的段落", ACCOUNT, accept=True).ok)
        bs = work.write_overview("escalation", [ACCOUNT])["BS"]
        self.assertEqual((bs["text"], bs["dropped"], bs["calls"]), ("应收账款期末余额130.0万元", 0, 2), "told once which name was missing, then right")
        always_nameless = Writer(lambda system, user, n: {"claims": [{"account": ACCOUNT, "kind": "amount", "text": "期末余额130.0万元",
                                                                   "periods": [P2], "cites": [json.loads(user.split("ACCOUNTS:\n", 1)[1].split("\n", 1)[0])["balance"]["ref"]]}]})
        work = self._work(cheap, always_nameless)
        self.assertTrue(work.edit("撰写应收账款的段落", ACCOUNT, accept=True).ok)
        bs = work.write_overview("escalation", [ACCOUNT])["BS"]
        self.assertEqual((bs["text"], bs["dropped"]), ("", 1), "a sentence that never names its account is left out, not kept under a stranger's name")
        self.assertIn("must say so", always_nameless.users[1], "the repair was told what was missing")

    def test_a_short_latin_name_is_a_word_of_its_own(self):
        from fdd_utils.agent import overview as O
        self.assertTrue(O.names_account("OP余额增加", ["op"]))
        self.assertTrue(O.names_account("the OP balance rose", ["op"]))
        self.assertFalse(O.names_account("operating income rose", ["op"]), "'operating' is not OP")
        self.assertTrue(O.names_account("Accounts receivable rose", ["accountsreceivable"]), "spaces and case do not matter")
        self.assertTrue(O.names_account("固定资产净值增加", ["固定资产"]))
        self.assertFalse(O.names_account("在建工程增加", ["固定资产"]))


class PreparedWrite(unittest.TestCase):
    def _work(self, model, escalation=None, mode="single", extra_account=False, config=None):
        tmp = tempfile.mkdtemp(prefix="prep_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        if extra_account:
            from test_claims import build as build_contract
            other = build_contract(account=OTHER)
            other.binding = source.binding.to_dict()
            source.contracts[OTHER] = other
        return W.WorkSession(source, model=model, escalation=escalation, model_name="m", policy=R.Policy(mode=mode),
                             budget=C.Budget(max_steps=8), prepare=True, config=config or {"agent": dict(PLAIN_AGENT)})

    SEEDED = {"agent": {"seed_facts": True, "repair_inference": False}}          # these tests script the writer's replies one by one
    REVIEWED = {"agent": {"seed_facts": True, "review_meaning": True, "repair_inference": False}}
    BALANCE, MOVE = "截至2025年12月31日，余额为130.0万元。", "较2024年12月31日增加30.0万元。"
    CAUSE = {"kind": "cause", "periods": [P2], "cites": [], "inference": True, "text": "增加主要系回款节奏变化所致"}

    def test_a_draft_the_gate_refuses_goes_into_the_first_generation_with_its_rejected_sentence_red(self):
        # the client file, 2026-11-09: 5 to 11 accounts per arm were left out of the deck for one to three rejected sentences
        from fdd_utils.agent import tools as T
        from fdd_utils.agent.export import merged_results, session_delivery

        def fn(system, user, n):
            view = writer_view(user)
            bad = amount_claim(view, P2, "2025年12月31日应收账款余额999.0万元")
            if "REJECTED" in user:
                return {"fix": [{"index": 1, "claim": bad}]}
            return {"draft": {"claims": [amount_claim(view, P2, GOOD), bad], "unresolved": []}}
        work = self._work(Writer(fn))
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertFalse(turn.ok)
        self.assertEqual(T.drafts_to_mark(work.source), [ACCOUNT])
        results = merged_results(work.source, [ACCOUNT], first_generation=True)
        reviews = results[ACCOUNT]["agent_4_validation"]["clause_reviews"]
        self.assertEqual([r["category"] for r in reviews], ["data-backed", "hallucination"])
        delivery = session_delivery(work.source, results, edited=[ACCOUNT], first_generation=True)
        self.assertIn(("ACCOUNT_NOT_ACCEPTED", "blocked", ACCOUNT), [(f.code, f.severity, f.account) for f in delivery.findings])
        self.assertNotIn(ACCOUNT, [f.account for f in delivery.findings if f.code == "ACCOUNT_NOT_DRAFTED"])
        self.assertEqual(T.call_tool(work.source, "export_candidate", {"accounts": [ACCOUNT]}).error["code"], "NOT_VALIDATED")

    def test_the_same_draft_failing_twice_ends_the_write_without_the_tool_loop(self):
        # the hand-over cost 0.3 to 0.9 yuan an account on the stronger model and finished one of four (2026-11-09)
        def fn(system, user, n):
            view = writer_view(user)
            bad = amount_claim(view, P2, "2025年12月31日应收账款余额999.0万元")
            if "REJECTED" in user:
                return {"fix": [{"index": 1, "claim": bad}]}
            return {"draft": {"claims": [amount_claim(view, P2, GOOD), bad], "unresolved": []}}
        work = self._work(Writer(fn))
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertFalse(turn.ok)
        self.assertIsNone(turn.report.get("prepared_fallback"), turn.report)
        on = self._work(Writer(fn), config={"agent": {"tool_loop_on_repeat": True}})
        self.assertEqual(on.edit("撰写应收账款的段落", ACCOUNT).report.get("prepared_fallback"), "the same draft failed the same way twice")

    def test_python_writes_the_balance_and_movement_and_the_model_only_adds(self):
        writer = Writer(lambda system, user, n: {"add": [], "unresolved": []})
        work = self._work(writer, config=self.SEEDED)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertIn("KEPT (Python wrote these", writer.users[0])
        self.assertIn(self.BALANCE, writer.users[0])
        self.assertEqual([c["text"] for c in work.source.candidates[ACCOUNT].claims], [self.BALANCE, self.MOVE])
        self.assertEqual((work.shared.calls, turn.report["prepared"]["seeded"]), (1, 2))

    def _inferred(self, after, config):
        """A seeded write that adds a reason no note supports (verified only as an inference); `after(view)` is the reply to the one
        request to repair it."""
        def fn(system, user, n):
            if "CAUSE_NOT_SUPPORTED" in user:
                return after(writer_view(user))
            return {"add": [dict(self.CAUSE)]}
        writer = Writer(fn)
        work = self._work(writer, config=config)
        return work, writer, work.edit("撰写应收账款的段落", ACCOUNT)

    def test_a_reason_no_note_supports_goes_back_once_before_the_deck_colours_it(self):
        work, writer, turn = self._inferred(lambda view: {"fix": [{"index": 2, "drop": "原因未在底稿中说明"}]},
                                            {"agent": {"seed_facts": True}})
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual([c["text"] for c in work.source.candidates[ACCOUNT].claims], [self.BALANCE, self.MOVE])
        self.assertEqual(turn.report["inference_repair"], {"asked": 1})
        self.assertEqual(work.shared.calls, 2, "the paragraph, then the one request about the reason")
        self.assertIn("no note in EVIDENCE states", writer.users[1])
        self.assertIn("原因未在底稿中说明", turn.unresolved)
        trace = turn.report["repairs"][0]
        self.assertEqual(trace["inference_repair"], [2])

    def test_a_reason_the_writer_keeps_after_the_request_is_taken_as_it_is_and_asked_about_no_more(self):
        work, _writer, turn = self._inferred(lambda view: {"fix": [{"index": 2, "claim": dict(self.CAUSE)}]},
                                             {"agent": {"seed_facts": True}})
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(len(work.source.candidates[ACCOUNT].claims), 3)
        self.assertEqual(work.shared.calls, 2, "asked once, not again")

    def test_with_the_switch_off_the_reason_goes_to_the_deck_without_the_extra_call(self):
        work, _writer, turn = self._inferred(lambda view: {"fix": [{"index": 2, "drop": "x"}]}, self.SEEDED)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual((work.shared.calls, len(work.source.candidates[ACCOUNT].claims)), (1, 3))
        self.assertNotIn("inference_repair", turn.report)

    def test_a_failed_draft_leaves_a_trace_of_what_was_refused_and_what_the_rewrite_did(self):
        def fn(system, user, n):
            view = writer_view(user)
            if n == 1:
                return {"add": [amount_claim(view, P1, "2024年12月31日应收账款余额150.0万元")]}
            return {"fix": [{"index": 2, "drop": "数字不符"}]}
        work = self._work(Writer(fn), config=self.SEEDED)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        trace = turn.report["repairs"][0]
        self.assertEqual([(r["n"], "AMOUNT" in " ".join(r["codes"]) or bool(r["codes"])) for r in trace["refused"]], [(2, True)])
        self.assertIn("150.0万元", trace["refused"][0]["text"])
        self.assertIn("150.0万元", turn.report["rewrites"][0]["dropped"][0], "the sentence the rewrite removed, from the step that removed it")

    def test_an_addition_that_fails_is_repaired_and_the_python_sentences_stay(self):
        def fn(system, user, n):
            view = writer_view(user)
            if n == 1:
                return {"add": [amount_claim(view, P1, "2024年12月31日应收账款余额150.0万元")]}
            return {"fix": [{"index": 0, "claim": amount_claim(view, P2, "改写")}, {"index": 2, "drop": "数字不符"}]}
        writer = Writer(fn)
        work = self._work(writer, config=self.SEEDED)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertIn("[2]", writer.users[1].split("REJECTED", 1)[1])
        self.assertEqual([c["text"] for c in work.source.candidates[ACCOUNT].claims], [self.BALANCE, self.MOVE])
        self.assertIn("数字不符", turn.unresolved)

    def _reviewed(self, after_review, review=None):
        """A seeded write that adds a cause, a reviewer that objects to it (claim 2), and a writer whose post-review reply is
        after_review(view). `review(n)` replaces the reviewer's n-th reply."""
        def fn(system, user, n):
            if "REVIEW:" in user:
                return after_review(writer_view(user))
            return {"add": [dict(self.CAUSE)]}
        writer = Writer(fn)
        objection = {"objections": [{"index": 2, "why": "附注未说明回款节奏"}], "missing": []}
        reviewer = Writer(lambda system, user, n: review(n) if review else objection)
        work = self._work(writer, escalation=reviewer, mode="escalate", config=self.REVIEWED)
        return work, work.edit("撰写应收账款的段落", ACCOUNT, accept=True), writer, reviewer

    # -- review comments 2026-11-08 (Codex): an objection is settled by a change the reviewer accepts, never by a repeat ------------

    def test_an_empty_fix_does_not_settle_an_objection(self):
        work, turn, writer, reviewer = self._reviewed(lambda view: {"fix": []})
        self.assertFalse(turn.ok, "the objected sentence is still there")
        self.assertEqual(turn.stop_reason, "semantic_blocked")
        candidate = work.source.candidates[ACCOUNT]
        self.assertEqual(candidate.review["status"], "objected")
        self.assertFalse(candidate.accepted, "a draft with an open objection is not accepted")
        self.assertIn(self.CAUSE["text"], [c["text"] for c in candidate.claims])
        self.assertTrue(any(u.startswith("REVIEW:") for u in turn.unresolved))
        self.assertEqual(len(reviewer.users), 1, "nothing changed, so nothing is sent for a second review")

    def test_dropping_the_objected_sentence_settles_it_without_a_second_review(self):
        work, turn, writer, reviewer = self._reviewed(lambda view: {"fix": [{"index": 2, "drop": "原因未能从附注核实"}]})
        self.assertTrue(turn.ok, turn.report)
        self.assertIn("Judge meaning only", reviewer.systems[0])
        self.assertEqual(work.source.candidates[ACCOUNT].review["status"], "passed_after_repair")
        self.assertEqual([c["text"] for c in work.source.candidates[ACCOUNT].claims], [self.BALANCE, self.MOVE])
        books = work.shared.summary()
        self.assertEqual((books["by_purpose"]["review"]["calls"], books["escalations"]), (1, 0), "a review is not an escalation")
        self.assertTrue(work.source.candidates[ACCOUNT].accepted)

    def test_a_rewritten_sentence_is_read_again_and_stays_blocked_if_the_reviewer_still_objects(self):
        rewrite = lambda view: {"fix": [{"index": 2, "claim": dict(self.CAUSE, text="增加主要系回款周期变化所致")}]}
        work, turn, writer, reviewer = self._reviewed(rewrite)
        self.assertEqual(len(reviewer.users), 2, "a changed sentence is reviewed again")
        self.assertEqual((turn.ok, turn.stop_reason, work.source.candidates[ACCOUNT].review["status"]), (False, "semantic_blocked", "objected"))
        passes = lambda n: {"objections": [{"index": 2, "why": "附注未说明回款节奏"}], "missing": []} if n == 1 else {"objections": [], "missing": []}
        work, turn, writer, reviewer = self._reviewed(rewrite, review=passes)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(work.source.candidates[ACCOUNT].review["status"], "passed_after_repair")

    def test_a_repair_that_does_not_verify_keeps_the_verified_text_but_the_objection_follows_it_to_the_deck(self):
        work, turn, writer, reviewer = self._reviewed(lambda view: {"fix": [{"index": 2, "claim": amount_claim(view, P2, "余额为999.0万元")}]})
        self.assertFalse(turn.ok)
        self.assertEqual(turn.stop_reason, "semantic_blocked")
        candidate = work.source.candidates[ACCOUNT]
        self.assertEqual([c["text"] for c in candidate.claims], [self.BALANCE, self.MOVE, self.CAUSE["text"]])
        self.assertTrue(candidate.validated, "mechanically the text still verifies")
        self.assertEqual(candidate.review["status"], "objected")
        candidate.accepted = True                                        # even if a person accepts it, the deck says why it is not ready
        from fdd_utils.agent.export import merged_results, session_delivery
        delivery = session_delivery(work.source, merged_results(work.source, [ACCOUNT], first_generation=True), edited=[ACCOUNT],
                                    first_generation=True)
        found = [(f.code, f.severity, f.account) for f in delivery.findings if f.code == "SEMANTIC_OBJECTION"]
        self.assertEqual(found, [("SEMANTIC_OBJECTION", "blocked", ACCOUNT)])

    def test_a_review_that_did_not_happen_is_not_a_passed_review(self):
        for reply in ({}, {"objections": []}, "not json"):
            work, turn, writer, reviewer = self._reviewed(lambda view: {"fix": []}, review=lambda n, r=reply: r)
            self.assertFalse(turn.ok, reply)
            self.assertEqual((turn.stop_reason, work.source.candidates[ACCOUNT].review["status"]), ("review_pending", "unavailable"), reply)

        def broken(system, user, max_tokens):
            raise RuntimeError("gateway down")
        writer = Writer(lambda system, user, n: {"add": [dict(self.CAUSE)]})
        work = self._work(writer, escalation=broken, mode="escalate", config=self.REVIEWED)
        turn = work.edit("撰写应收账款的段落", ACCOUNT, accept=True)
        self.assertEqual((turn.ok, turn.stop_reason, work.source.candidates[ACCOUNT].review["status"]), (False, "review_pending", "unavailable"))
        self.assertFalse(work.source.candidates[ACCOUNT].accepted)

    def test_a_passed_review_is_recorded_on_the_candidate(self):
        work, turn, writer, reviewer = self._reviewed(lambda view: {"fix": []}, review=lambda n: {"objections": [], "missing": []})
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(work.source.candidates[ACCOUNT].review["status"], "passed")

    def test_a_citation_of_the_balance_is_not_a_statement_of_it(self):
        def fn(system, user, n):
            view = writer_view(user)
            if n == 1:
                return {"draft": {"claims": [{"kind": "descriptive", "periods": [P2], "cites": [total_ref(view, P2)], "text": "应收账款需要持续关注。"}],
                                  "unresolved": []}}
            return {"fix": [], "add": [amount_claim(view, P2, GOOD)]}
        writer = Writer(fn)
        work = self._work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertIn("REQUIRED_NOT_STATED", writer.users[1], "citing the balance without writing it does not count")
        self.assertTrue(turn.ok, turn.report)
        self.assertIn(GOOD, [c["text"] for c in work.source.candidates[ACCOUNT].claims])

    def test_a_required_figure_written_and_verified_under_its_twin_counts_as_stated(self):
        def fn(system, user, n):
            view = writer_view(user)
            twin = next(t["ref"] for t in view["totals"] if t["period"] == P2 and t["ref"] != total_ref(view, P2))
            return {"draft": {"claims": [{"kind": "amount", "periods": [P2], "cites": [twin], "text": GOOD}], "unresolved": []}}
        writer = Writer(fn)
        work = self._work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual(len(writer.users), 1, "the balance was written, verified, and cited under another fact of the same figure")
        self.assertTrue(turn.ok, turn.report)

    def test_the_last_repair_says_that_a_sentence_still_refused_goes_into_the_deck_in_red(self):
        def fn(system, user, n):
            view = writer_view(user)
            bad = amount_claim(view, P1, "2024年12月31日应收账款余额150.0万元")
            if n == 1:
                return {"draft": {"claims": [amount_claim(view, P2, GOOD), bad], "unresolved": []}}
            return {"fix": [{"index": 1, "claim": bad}]}
        writer = Writer(fn)
        work = self._work(writer)
        work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertGreaterEqual(len(writer.users), 3)
        self.assertNotIn("LAST REPAIR", writer.users[1])
        self.assertIn("LAST REPAIR", writer.users[2])

    # -- 2026-11-17: the agent reads what the verifier's rules misread; Python holds the reading to the evidence ------------------------

    def _judged_work(self, writer, judge=True):
        tmp = tempfile.mkdtemp(prefix="judge_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        return W.WorkSession(source, model=writer, model_name="m", policy=R.Policy(mode="single"), budget=C.Budget(max_steps=8, max_rejections=1),
                             prepare=True, config={"agent": {"repair_inference": False, "judge_binding": judge}})

    @staticmethod
    def _reading(user, text_amount, period_words, faithful=True, why="", role="balance"):
        import re as _re
        ref = _re.search(r"\n\s+(F\d+): 2025-12-31", user).group(1)
        return {"readings": [{"index": 0, "faithful": faithful, "why": why, "figures": [
            {"written": text_amount, "ref": ref, "under_period": period_words, "under_line": "", "role": role, "of": ""}]}]}

    MISREAD = {"kind": "date", "year": 2024, "month": 12, "day": 31, "text": "2024年12月31日", "start": 0, "end": 0}

    def test_a_sentence_the_rules_misread_is_cleared_when_the_agent_reads_it_right_and_the_reading_holds(self):
        def fn(system, user, n):
            if "rule-based checker" in system:
                return self._reading(user, "130.0万元", "2025年12月31日")
            return {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}}
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):      # the rules put the figure under 2024
            work = self._judged_work(Writer(fn))
            turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(turn.report["judged"]["cleared"], 1)
        claim = work.source.candidates[ACCOUNT].claims[0]
        self.assertEqual(claim["judged"]["verdict"], "faithful")
        self.assertIn("BINDING_JUDGED", {f["code"] for f in work.source.candidates[ACCOUNT].outcome["verdicts"][0]["findings"]})

    def _held_then_reopened(self):
        """A reading held in one sitting, the session saved and opened again on the same workbook (docs/agentic-fdd/review/AUDIT.md P0)."""
        def fn(system, user, n):
            if "rule-based checker" in system:
                return self._reading(user, "130.0万元", "2025年12月31日")
            return {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}}
        work = self._judged_work(Writer(fn))
        self.assertTrue(work.edit("撰写应收账款的段落", ACCOUNT).ok)
        book = work.source.load_params["workbook"]
        path = work.save(os.path.join(os.path.dirname(book), "held.agent-session.json"))

        def load(**_kw):
            from fdd_utils.workbook import load_mappings
            fresh = session_on(book)
            fresh.load_params = {"workbook": book}
            fresh.mappings = load_mappings()                   # 应收账款 is the mapping AR: the account has its page in the deck
            return fresh
        with mock.patch.object(W.SourceSession, "load", side_effect=load):
            return work, W.WorkSession.open(book, session_path=path, model=Writer(fn), model_name="m")

    def test_a_held_reading_is_kept_with_what_its_facts_said_and_clears_nothing_once_they_say_something_else(self):
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):      # the rules put the figure under 2024
            _work, again = self._held_then_reopened()
            candidate = again.source.candidates[ACCOUNT]
            claim = candidate.claims[0]
            self.assertEqual(claim["judged"]["evidence"], cl.reading_basis(claim, again.source.contracts), "kept with the reading, the same after reopening")
            self.assertFalse(candidate.invalid_reason, "the same workbook, the same facts: the draft verifies as it did")
            self.assertEqual(cl.verify_claim(claim, again.source.contracts)["verdict"], "verified")
            moved = {k: copy.deepcopy(v) for k, v in again.source.contracts.items()}
            next(f for f in moved[ACCOUNT].facts if f["ref"] == claim["cites"][0])["row"] = 99      # the same ref read from another row
            self.assertIn("WRONG_PERIOD", {f["code"] for f in cl.verify_claim(claim, moved)["findings"] if f["severity"] == "failed"})

    @unittest.skipUnless((HERE.parents[1] / "fdd_utils" / "template.pptx").exists(), "the deck needs the machine's fdd_utils/template.pptx")
    def test_a_held_reading_reopened_puts_the_same_sentence_in_the_deck_twice_with_no_call(self):
        from pptx import Presentation
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):
            work, again = self._held_then_reopened()
            calls = len(again.model.users) if hasattr(again.model, "users") else None
            out = os.path.dirname(work.source.load_params["workbook"])
            decks = [again.export(out_path=os.path.join(out, f"held{n}.pptx"), first_generation=True)["data"]["path"] for n in (1, 2)]
        words = ["\n".join(shape.text_frame.text for slide in Presentation(d).slides for shape in slide.shapes if shape.has_text_frame) for d in decks]
        self.assertIn(GOOD.rstrip("。"), words[0])
        self.assertEqual(words[0], words[1])
        if calls is not None:
            self.assertEqual(len(again.model.users), calls, "exporting asks nobody")

    def test_a_reading_that_does_not_hold_against_the_evidence_clears_nothing_and_the_writer_hears_why(self):
        def fn(system, user, n):
            if "rule-based checker" in system:
                return self._reading(user, "130.0万元", "2024年12月31日")           # the agent puts it under the year the fact is not
            view = writer_view(user)
            if "READING" in user:
                return {"fix": [{"index": 0, "claim": amount_claim(view, P2, GOOD)}]}
            return {"draft": {"claims": [amount_claim(view, P2, "2024年12月31日应收账款余额130.0万元")], "unresolved": []}}
        writer = Writer(fn)
        work = self._judged_work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual(turn.report["judged"]["cleared"], 0)
        reply = next(u for u in writer.users if "READING" in u)
        self.assertIn("does not hold against the evidence", reply)
        self.assertTrue(turn.ok, "the writer was given one more reply and fixed it")

    def test_a_sentence_the_agent_finds_wrong_is_red_and_goes_back_to_the_writer_once_with_what_it_found(self):
        wrong = "2024年12月31日应收账款余额130.0万元"
        stays = [True]

        def fn(system, user, n):
            if "rule-based checker" in system:
                return self._reading(user, "130.0万元", "2024年12月31日", faithful=False, why="130.0万元是2025年12月31日的余额，句子写在2024年12月31日下")
            view = writer_view(user)
            return {"fix": [{"index": 0, "claim": amount_claim(view, P2, wrong)}]} if "REJECTED" in user else \
                {"draft": {"claims": [amount_claim(view, P2, wrong)], "unresolved": []}}
        writer = Writer(fn)
        work = self._judged_work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual(turn.report["judged"]["wrong"], 1)
        self.assertIn("READING: 130.0万元是2025年12月31日的余额", writer.users[-1])
        candidate = work.source.candidates[ACCOUNT]
        from entity_trial import deck_marks
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, candidate)], ["red"], "confirmed wrong by the agent: red")

    def test_a_verdict_the_writer_puts_on_its_own_sentence_is_dropped_and_a_figure_no_fact_has_stays_red(self):
        """docs/agentic-fdd/PLAN.md B, 2026-12-18: `judged` is what Python writes after it held an agent's reading or the second reader's verdict to the evidence. A writer that handed in
        its sentence with a `judged` of its own (not_contradicted, even one bound to the sentence) lowered a figure no fact has from red to orange, and orange goes into the deck."""
        bad = "2025年12月31日应收账款余额999.0万元"

        def fn(system, user, n):
            assert "rule-based checker" not in system
            claim = amount_claim(writer_view(user), P2, bad)
            claim = dict(claim, judged={"verdict": "not_contradicted", "by": "writer", "why": "the figure is fine", "of": cl.judgement_key(claim)})
            return {"fix": [{"index": 0, "claim": claim}]} if "REJECTED" in user else {"draft": {"claims": [claim], "unresolved": []}}
        work = self._judged_work(Writer(fn), judge=False)
        work.edit("撰写应收账款的段落", ACCOUNT)
        candidate = work.source.candidates[ACCOUNT]
        self.assertNotIn("judged", candidate.claims[0], "a verdict is Python's to write")
        from entity_trial import deck_marks
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, candidate)], ["red"], "999.0万元 is no fact of the account: red, whatever the writer says of it")

    def test_with_the_judge_off_such_a_sentence_ends_orange_and_nothing_is_asked(self):
        wrong = "2024年12月31日应收账款余额130.0万元"

        def fn(system, user, n):
            assert "rule-based checker" not in system
            view = writer_view(user)
            return {"fix": [{"index": 0, "claim": amount_claim(view, P2, wrong)}]} if "REJECTED" in user else \
                {"draft": {"claims": [amount_claim(view, P2, wrong)], "unresolved": []}}
        work = self._judged_work(Writer(fn), judge=False)
        work.edit("撰写应收账款的段落", ACCOUNT)
        from entity_trial import deck_marks
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, work.source.candidates[ACCOUNT])], ["orange"])

    # -- 2026-12-10, agent.harness "grade": orange is a sentence nothing supports, red is one a fact contradicts, a second agent reads before red ------

    GRADE_OFF = ["notes", "playbooks", "recall", "compact", "hands", "wrap", "triage", "explain", "focus", "autoapply", "leads", "editor"]

    def _graded_work(self, writer, grade=True):
        tmp = tempfile.mkdtemp(prefix="grade_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        agent = {"repair_inference": False, "judge_binding": True, "harness": False}
        if grade:
            agent.update(harness=True, harness_off=self.GRADE_OFF)
        return W.WorkSession(source, model=writer, model_name="m", policy=R.Policy(mode="single"), budget=C.Budget(max_steps=8, max_rejections=1),
                             prepare=True, config={"agent": agent})

    UNSUPPORTED = "2025年12月31日应收账款余额999.0万元"

    def _grade_writer(self, reader):
        def fn(system, user, n):
            if "decide ONE thing" in system:
                return reader(user)
            view = writer_view(user)
            bad = amount_claim(view, P2, self.UNSUPPORTED)
            return {"fix": [{"index": 0, "claim": bad}]} if "REJECTED" in user else {"draft": {"claims": [bad], "unresolved": []}}
        return Writer(fn)

    def test_a_figure_nothing_supports_is_orange_with_grade_and_red_without(self):
        from entity_trial import deck_marks
        reads = []
        work = self._graded_work(self._grade_writer(lambda user: reads.append(user) or {"verdicts": [{"index": 0, "contradicts": False, "why": "no fact says otherwise"}]}))
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual(turn.report["graded"], {"asked": 1, "contradicts": 0, "cleared": 1, "not_held": 0})
        self.assertIn("HINTS", reads[0], "Python searched the workbook for the figure before the second agent read it")
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, work.source.candidates[ACCOUNT], grade=True)], ["orange"])
        off = self._graded_work(self._grade_writer(lambda user: self.fail("nobody reads with grade off")), grade=False)
        off.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, off.source.candidates[ACCOUNT])], ["red"], "before, a figure nothing supports was red")

    def test_the_second_agent_makes_it_red_only_with_a_fact_python_can_point_at(self):
        from entity_trial import deck_marks

        def reader_with(ref):
            return lambda user: {"verdicts": [{"index": 0, "contradicts": True, "ref": ref(user), "why": "the balance is another figure"}]}
        work = self._graded_work(self._grade_writer(reader_with(lambda user: re.search(r"\n\s+(F\d+): 2025-12-31", user).group(1))))
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual(turn.report["graded"]["contradicts"], 1, turn.report["graded"])
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, work.source.candidates[ACCOUNT], grade=True)], ["red"])
        made_up = self._graded_work(self._grade_writer(reader_with(lambda user: "F9999")))
        turn = made_up.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual(turn.report["graded"]["contradicts"], 0)
        self.assertEqual(turn.report["graded"]["not_held"], 1, "a ref that is not a fact of the account holds for nothing")
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, made_up.source.candidates[ACCOUNT], grade=True)], ["orange"])

    def test_an_unavailable_second_agent_leaves_the_grade_the_codes_gave(self):
        from entity_trial import deck_marks

        def fn(system, user, n):
            if "decide ONE thing" in system:
                raise RuntimeError("gateway down")
            view = writer_view(user)
            bad = amount_claim(view, P2, self.UNSUPPORTED)
            return {"fix": [{"index": 0, "claim": bad}]} if "REJECTED" in user else {"draft": {"claims": [bad], "unresolved": []}}
        work = self._graded_work(Writer(fn))
        work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, work.source.candidates[ACCOUNT], grade=True)], ["orange"])

    # -- 2026-12-12, agent.investigate_refusals: the agent looks into a refused sentence with its hands before the writer is sent back -----------------

    ASKER = "The checker flags; you decide"

    def _inquiring_work(self, writer, **agent):
        tmp = tempfile.mkdtemp(prefix="inquiry_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        config = {"repair_inference": False, "judge_binding": True, "investigate_refusals": True}
        config.update(agent)
        return W.WorkSession(source, model=writer, model_name="m", policy=R.Policy(mode="single"), budget=C.Budget(max_steps=8, max_rejections=1),
                             prepare=True, config={"agent": config})

    def _unsupported_writer(self, asker):
        def fn(system, user, n):
            if self.ASKER in system:
                return asker(user)
            view = writer_view(user)
            bad = amount_claim(view, P2, self.UNSUPPORTED)
            return {"fix": [{"index": 0, "claim": bad}]} if "REJECTED" in user else {"draft": {"claims": [bad], "unresolved": []}}
        return Writer(fn)

    def test_the_agent_looks_in_the_workbook_before_it_answers_and_python_holds_what_it_says(self):
        from entity_trial import deck_marks
        asked = []

        def asker(user):
            asked.append(user)
            if len(asked) == 1:
                return {"actions": [{"action": "grep", "number": "9990000", "unit": "yuan"}, {"action": "map"}]}
            return {"verdicts": [{"index": 0, "contradicts": False, "why": "no cell of the workbook holds it"}]}
        work = self._inquiring_work(self._unsupported_writer(asker))
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual(len(asked), 2, "one reply to look, one to answer")
        self.assertNotIn("WHAT YOU HAVE LOOKED AT", asked[0])
        self.assertIn("WHAT YOU HAVE LOOKED AT SO FAR", asked[1])
        self.assertIn("GREP", asked[1], "the agent read what its own grep found")
        report = turn.report["inquiry"]
        self.assertEqual((report["rounds"], report["cleared"], report["contradicts"]), (2, 1, 0), report)
        self.assertIn("HINTS", asked[0])
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, work.source.candidates[ACCOUNT], grade=True)], ["orange"], "unsupported, not contradicted")

    def test_with_the_flag_off_nobody_looks_and_the_one_shot_readers_are_as_they_were(self):
        asked = []
        work = self._inquiring_work(self._unsupported_writer(lambda user: asked.append(user) or {"verdicts": []}), investigate_refusals=False)
        work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual(asked, [])

    def test_a_sentence_the_rules_misread_is_cleared_by_an_inquiry_when_its_reading_holds(self):
        def asker(user):
            return self._reading(user, "130.0万元", "2025年12月31日")
        with mock.patch.object(cl, "attached_period", return_value=self.MISREAD):
            work = self._inquiring_work(Writer(lambda system, user, n: asker(user) if self.ASKER in system else
                                               {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}}))
            turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(turn.report["inquiry"]["readings"]["cleared"], 1)
        self.assertEqual(work.source.candidates[ACCOUNT].claims[0]["judged"]["verdict"], "faithful")

    def test_an_answer_python_cannot_hold_changes_nothing_and_the_writer_hears_why(self):
        from entity_trial import deck_marks
        writer = self._unsupported_writer(lambda user: {"verdicts": [{"index": 0, "contradicts": True, "ref": "F9999", "why": "made up"}]})
        work = self._inquiring_work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        report = turn.report["inquiry"]
        self.assertEqual((report["contradicts"], report["found"], report["not_held"]), (0, 0, 1), report)
        self.assertIn("which is not a fact of this account", "\n".join(writer.users))
        self.assertEqual([m["colour"] for m in deck_marks(ACCOUNT, work.source.candidates[ACCOUNT], grade=True)], ["orange"])
        found = self._unsupported_writer(lambda user: {"found": [{"index": 0, "refs": ["F8888"], "why": "it is in a range I bound"}]})
        self._inquiring_work(found).edit("撰写应收账款的段落", ACCOUNT)
        self.assertIn("not a figure your own bind filed", "\n".join(found.users), "a support the agent never filed is no support")

    def test_a_refused_hand_is_a_result_the_agent_reads_and_a_headline_is_never_bound_here(self):
        asked = []

        def asker(user):
            asked.append(user)
            if len(asked) == 1:
                return {"actions": [{"action": "bind", "sheet": "应收账款", "range": "A1:C9", "role": "headline"}, {"action": "bind", "sheet": "应收账款", "range": "A1:C9"},
                                    {"action": "delete_everything"}]}
            return {"verdicts": [{"index": 0, "contradicts": False, "why": "nothing found"}]}
        work = self._inquiring_work(self._unsupported_writer(asker))
        work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertEqual(len(asked), 2)
        self.assertIn("a headline is not changed here", asked[1])
        self.assertIn("not one of the hands", asked[1], "an action that is no hand is named and ignored")

    def test_an_agent_that_keeps_looking_is_told_which_reply_is_its_last_and_the_inquiry_ends(self):
        asked = []

        def asker(user):
            asked.append(user)
            return {"actions": [{"action": "map"}]}
        work = self._inquiring_work(self._unsupported_writer(asker), inquiry_rounds=3)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        first = [u for u in asked if "WHAT YOU HAVE LOOKED AT" not in u]
        self.assertEqual(len(first), 1)
        self.assertIn("LAST REPLY", [u for u in asked][2])
        self.assertNotIn("LAST REPLY", asked[1])
        self.assertEqual(turn.report["inquiry"]["rounds"], 3)

    def test_a_sentence_no_reading_can_clear_is_not_looked_into(self):
        self.assertEqual(IQ.pick({"verdicts": [{"verdict": "failed", "findings": [{"code": "CURRENCY_MISMATCH", "severity": "failed"}]}]}), [])
        self.assertEqual(IQ.pick({"verdicts": [{"verdict": "failed", "findings": [{"code": "CURRENCY_MISMATCH", "severity": "failed"},
                                                                                 {"code": "AMOUNT_UNMATCHED", "severity": "failed"}]}]}), [0])
        self.assertEqual(IQ.pick({"verdicts": [{"verdict": "verified", "findings": []}]}), [])

    # -- 2026-12-10, agent.harness "leads": the book's notes about an account reach its writer, as leads and nothing more --------------------------

    def _leads_work(self, writer, on=True):
        work = self._graded_work(writer, grade=False)
        off = [p for p in self.GRADE_OFF + ["grade"] if p != "leads"] if on else self.GRADE_OFF + ["grade", "leads"]
        work.source.harness = frozenset(set(H.PARTS) - set(off))
        work.config = {"agent": {"repair_inference": False}}
        return work

    def test_a_note_of_the_book_about_the_account_is_shown_to_its_writer_as_a_lead_and_changes_no_verdict(self):
        users = []

        def fn(system, user, n):
            users.append(user)
            view = writer_view(user)
            return {"draft": {"claims": [amount_claim(view, P2, GOOD)], "unresolved": []}}
        work = self._leads_work(Writer(fn))
        notes = H.notes_of(work.source, build=True)
        self.assertTrue(notes.add("账龄在T:W列，单位千元", scope=ACCOUNT, by="survey")[0])
        self.assertTrue(notes.add("固定资产的折旧见另一页", scope="固定资产", by="survey")[0])
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        prompt = users[0]
        self.assertIn("BOOK LEADS", prompt)
        self.assertIn("账龄在T:W列，单位千元", prompt)
        self.assertNotIn("固定资产的折旧见另一页", prompt, "a note about another account is not this account's lead")
        self.assertIn("do not cite it", prompt)
        self.assertTrue(turn.ok, "a sentence of the evidence is verified as it was")

    def test_with_leads_off_the_writer_never_sees_the_notes(self):
        users = []

        def fn(system, user, n):
            users.append(user)
            return {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}}
        work = self._leads_work(Writer(fn), on=False)
        H.notes_of(work.source, build=True).add("账龄在T:W列，单位千元", scope=ACCOUNT, by="survey")
        work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertNotIn("BOOK LEADS", users[0])
        self.assertNotIn("账龄在T:W列", users[0])

    # -- 2026-12-10, agent.harness "grade" in the delivery decision, and "editor" notes as information ----------------------------------------------

    def _delivery(self, grade):
        from fdd_utils.agent import export as EX
        work = self._graded_work(self._grade_writer(lambda user: {"verdicts": [{"index": 0, "contradicts": False, "why": "nothing says otherwise"}]}), grade=grade)
        work.edit("撰写应收账款的段落", ACCOUNT)
        work.source.editorial = {ACCOUNT: [{"account": ACCOUNT, "sentence": 0, "kind": "confirm", "note": "账龄需向管理层确认", "ask": ""}]}
        results = EX.merged_results(work.source, [ACCOUNT], first_generation=True)
        return EX.session_delivery(work.source, results, edited=[ACCOUNT], first_generation=True)

    def test_a_deck_with_only_orange_sentences_is_for_review_not_blocked_and_with_grade_off_it_is_as_before(self):
        on = {f.code: f for f in self._delivery(True).findings if f.account == ACCOUNT}
        self.assertEqual(on["ACCOUNT_NOT_ACCEPTED"].severity, "review", on)
        self.assertIn("0 red", on["ACCOUNT_NOT_ACCEPTED"].message)
        self.assertEqual(on["EDITORIAL_NOTE"].severity, "info", "an editor's note informs and decides nothing")
        off = {f.code: f for f in self._delivery(False).findings if f.account == ACCOUNT}
        self.assertEqual(off["ACCOUNT_NOT_ACCEPTED"].severity, "blocked", "before, any refused sentence blocked the deck")

    def test_python_sentences_verify_in_english_and_for_an_income_statement_line(self):
        work = self._work(Writer(lambda *a: {}))
        contract = work.source.contracts[ACCOUNT]
        view = T.get_account_evidence(work.source, ACCOUNT)
        english = C.AgentController(work.source, lambda *a: {}, language="Eng", seed=True)._seed_claims(ACCOUNT, view)
        self.assertEqual([c["text"] for c in english], ["As at 31 December 2025, the balance was CNY1.3 million.",
                                                        "This was an increase of CNY0.3 million from 31 December 2024."])
        contract.statement_type = "IS"
        flow = C.AgentController(work.source, lambda *a: {}, language="Chi", seed=True)._seed_claims(ACCOUNT, view)
        self.assertEqual(flow[0]["text"], "2025年度，发生额为130.0万元。")
        self.assertEqual((C._money(-70_677_440, True), C._money(3_091, True), C._money(2.5e8, True)), ("-7,067.7万元", "0.31万元", "2.50亿元"))

    # -- 2026-11-08 ten-case review: material notes may not be dropped silently; what is left is flagged for a person ------------

    def _noted(self, writer, notes):
        tmp = tempfile.mkdtemp(prefix="prep_notes_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book, notes=notes)
        source.load_params = {"workbook": book}
        return W.WorkSession(source, model=writer, model_name="m", budget=C.Budget(max_steps=8), prepare=True, config={"agent": {}})

    NOTE = "应收甲公司的租金按直线法确认，尚未开票"

    def test_a_draft_whose_sentences_all_verify_but_never_finished_still_goes_into_the_first_generation(self):
        # 2026-11-10: two paragraphs, every sentence right, were left out because a MUST ADDRESS note was never answered
        from fdd_utils.agent import tools as T
        from fdd_utils.agent.export import merged_results, session_delivery
        writer = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}}
                        if n == 1 else {"fix": [], "unresolved": []})
        work = self._noted(writer, [self.NOTE])
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertFalse(turn.ok, turn.report)
        self.assertTrue(work.source.candidates[ACCOUNT].validated)
        self.assertEqual(T.drafts_to_mark(work.source), [ACCOUNT])
        results = merged_results(work.source, [ACCOUNT], first_generation=True)
        delivery = session_delivery(work.source, results, edited=[ACCOUNT], first_generation=True)
        self.assertIn(("ACCOUNT_NOT_ACCEPTED", ACCOUNT), [(f.code, f.account) for f in delivery.findings])
        self.assertNotIn(ACCOUNT, [f.account for f in delivery.findings if f.code == "ACCOUNT_NOT_DRAFTED"])

    def test_a_marks_only_review_colours_the_sentence_it_objects_to_and_keeps_the_paragraph(self):
        # 2026-11-10: every wrong sentence the review found was a meaning error, and every one was black in the deck
        from fdd_utils.agent.export import merged_results, review_findings
        writer = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)],
                                                           "unresolved": ["N1：直线法租金的金额未单独列示，需人工确认"]}})
        reviewer = Writer(lambda system, user, n: {"objections": [{"index": 0, "why": "该余额是调整前的明细合计，不是调整后余额"}], "missing": []}
                          if "Judge meaning only" in system else {"draft": {"claims": [], "unresolved": []}})
        tmp = tempfile.mkdtemp(prefix="prep_mark_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book, notes=[self.NOTE])
        source.load_params = {"workbook": book}
        work = W.WorkSession(source, model=writer, escalation=reviewer, model_name="m", policy=R.Policy(mode="escalate", escalate_after=99),
                             budget=C.Budget(max_steps=8), prepare=True, config={"agent": {"review_meaning": "mark"}})
        turn = work.edit("撰写应收账款的段落", ACCOUNT, accept=True)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(len(reviewer.users), 0, "mark mode never reviews inside a write")
        before = list(work.source.candidates[ACCOUNT].claims)
        self.assertEqual(work.review_pass([ACCOUNT]), {ACCOUNT: "marked"})
        self.assertEqual((len(writer.users), len(reviewer.users)), (1, 1), "read once, nothing sent back to the writer")
        candidate = work.source.candidates[ACCOUNT]
        self.assertEqual(candidate.claims, before, "the reviewed text is the text the verifier judged")
        self.assertEqual(candidate.review["status"], "marked")
        self.assertIn(("review_objection", 0), [(f["kind"], f.get("claim")) for f in candidate.flags])
        review = merged_results(work.source, [ACCOUNT], first_generation=True)[ACCOUNT]["agent_4_validation"]["clause_reviews"][0]
        self.assertEqual(review["category"], "reasoning")
        self.assertIn("调整前", review["reason"])
        codes = [f.code for f in review_findings(work.source, [ACCOUNT])]
        self.assertNotIn("SEMANTIC_OBJECTION", codes)
        self.assertIn("HUMAN_CHECK", codes)

    def test_a_whole_entity_in_mark_mode_reviews_every_draft_the_deck_carries_after_writing(self):
        # the same drafts are read: an accepted one and one the gate did not accept, each once, after all are written
        def fn(system, user, n):
            view = writer_view(user)
            if view["account"] == ACCOUNT:
                return {"draft": {"claims": [amount_claim(view, P2, GOOD)], "unresolved": []}}
            bad = amount_claim(view, P2, "2025年12月31日其他应收款余额999.0万元")
            if "REJECTED" in user:
                return {"fix": [{"index": 1, "claim": bad}]}
            return {"draft": {"claims": [amount_claim(view, P2, "2025年12月31日其他应收款余额130.0万元"), bad], "unresolved": []}}
        reviewer = Writer(lambda system, user, n: {"objections": [], "missing": []} if "Judge meaning only" in system else {})
        work = self._work(Writer(fn), escalation=reviewer, mode="escalate", extra_account=True,
                          config={"agent": {"review_meaning": "mark"}})
        work.policy = R.Policy(mode="escalate", escalate_after=99)
        seen = []
        done = work.draft_entity(on_review=lambda key, review: seen.append((key, review.get("status"))))
        self.assertEqual(done["ok"], [ACCOUNT])
        self.assertEqual(sorted(k for k, _s in seen), sorted([ACCOUNT, OTHER]), "the unaccepted draft is read too")
        self.assertEqual(done["review"], {ACCOUNT: "passed", OTHER: "passed"})

    def test_a_material_note_is_stated_or_deferred_by_ref_and_a_deferral_is_flagged_for_a_person(self):
        def defer(system, user, n):
            view = writer_view(user)
            if n == 1:
                return {"draft": {"claims": [amount_claim(view, P2, GOOD)], "unresolved": []}}
            return {"fix": [], "unresolved": ["N1：直线法租金的金额未单独列示，需人工确认"]}
        writer = Writer(defer)
        work = self._noted(writer, [self.NOTE])
        turn = work.edit("撰写应收账款的段落", ACCOUNT, accept=True)
        self.assertIn("MUST ADDRESS", writer.users[0])
        self.assertIn("N1", writer.users[0].split("MUST ADDRESS", 1)[1].split("\n\n", 1)[0])
        self.assertIn("NOTE_UNADDRESSED", writer.users[1], "dropping it silently is sent back")
        self.assertTrue(turn.ok, turn.report)
        flags = work.source.candidates[ACCOUNT].flags
        self.assertIn(("deferred_note", "N1"), [(f["kind"], f.get("ref")) for f in flags])
        from fdd_utils.agent.export import review_findings
        # SOURCE_GAP (the tab says nothing on receivables' ageing) is always on and is not what this test is about
        self.assertEqual([f.code for f in review_findings(work.source, [ACCOUNT]) if f.code != "SOURCE_GAP"], ["HUMAN_CHECK"])

    def test_a_verified_sentence_that_writes_the_figure_of_the_note_about_the_same_thing_has_stated_the_note(self):
        """2026-11-17, one of six books: the adjustment a note gives was written in a verified sentence that did not cite the note,
        and the writer was told three rounds running to cite it. Writing the figure about the same thing is stating it."""
        must = [{"ref": "N3", "why": "adjustment of 27% of the balance", "text": "示意性调整 | 2024年及2025年调减应付账款111,000元",
                 "amounts": [111000.0], "account": "应付账款"}]
        ok = {"verdicts": [{"verdict": "verified"}]}
        said = [{"text": "2024年及2025年另有示意性调整，各调减应付账款11.1万元。", "cites": ["D4"]}]
        self.assertEqual(C.AgentController._unaddressed(must, said, ok, []), [])
        other = [{"text": "2024年及2025年另有示意性调整，各调减应付账款12.5万元。", "cites": ["D4"]}]
        self.assertEqual([m["ref"] for m in C.AgentController._unaddressed(must, other, ok, [])], ["N3"], "another figure is not it")
        elsewhere = [{"text": "应付账款期末余额11.1万元，主要为供应商货款。", "cites": ["F1"]}]
        self.assertEqual([m["ref"] for m in C.AgentController._unaddressed(must, elsewhere, ok, [])], ["N3"], "the figure of something else")
        self.assertEqual([m["ref"] for m in C.AgentController._unaddressed(must, said, {"verdicts": [{"verdict": "failed"}]}, [])], ["N3"],
                         "a sentence the verifier refused states nothing")

    def test_one_adjustment_in_several_periods_is_one_point_answered_by_any_one_of_its_refs(self):
        """2026-12-09, a review of the last deck: 其他流动资产, 应交税费 and 营业成本 read the adjustments of four periods out one by one."""
        def note(ref, period, amount, text="「Audit ADJ#4」待抵扣进项税重分类至其他非流动资产"):
            return {"ref": ref, "kind": "adjustment", "period": period, "text": f"{text} {amount}万元"}
        view = {"account": "其他流动资产", "periods": ["2023-12-31", "2024-12-31", "2025-12-31"],
                "totals": [{"period": "2025-12-31", "basis": "authority_adjusted", "yuan": 1000000.0}],
                "notes": [note("N1", "2023-12-31", "+20.0"), note("N2", "2024-12-31", "+25.5"), note("N3", "2025-12-31", "+30.0"),
                          note("N4", "2025-12-31", "-12.0", "「Mgt ADJ#9」押金重分类")]}
        must = C.AgentController.__new__(C.AgentController)._must_address(view)
        self.assertEqual([m["ref"] for m in must], ["N3", "N4"], "the latest period stands for the group; another adjustment is its own point")
        self.assertEqual(must[0]["also"], ["N1", "N2"])
        self.assertIn("the same adjustment in 2 other period(s)", must[0]["why"])
        self.assertNotIn("also", must[1])
        ok = {"verdicts": [{"verdict": "verified"}]}
        self.assertEqual([m["ref"] for m in C.AgentController._unaddressed(must, [{"text": "x", "cites": ["N1"]}], ok, [])], ["N4"],
                         "citing any one note of the group answers it")
        self.assertEqual([m["ref"] for m in C.AgentController._unaddressed(must, [{"text": "x", "cites": []}], ok, ["N2：待抵扣进项税未提供凭证"])], ["N4"],
                         "so does naming one in 'unresolved'")
        self.assertEqual([m["ref"] for m in C.AgentController._unaddressed(must, [{"text": "x", "cites": []}], ok, [])], ["N3", "N4"])

    def test_the_notes_of_a_real_book_carry_the_period_in_their_name_and_are_still_one_adjustment(self):
        """A review of the company's run, 2026-12-09: its notes are 「2025」…, 「3M26」「示意性调整后」：其他流动资产 +5,893.93千元; the period in the key made every
        period a group of its own and the grouping merged nothing there. Two notes of one period are two adjustments and are not merged."""
        def note(ref, period, tag, text):
            return {"ref": ref, "kind": "adjustment", "period": period, "text": f"「{tag}」「示意性调整后」：{text}"}
        view = {"account": "其他流动资产", "periods": ["2024-12-31", "2025-12-31", "2026-03-31"],
                "totals": [{"period": "2026-03-31", "basis": "authority_adjusted", "yuan": 5894000.0}],
                "notes": [note("N1", "2024-12-31", "2024", "其他流动资产 +1,200.50千元"), note("N2", "2025-12-31", "2025", "其他流动资产 +589.39千元"),
                          note("N3", "2026-03-31", "3M26", "其他流动资产 +5,893.93千元"),
                          note("N4", "2026-03-31", "3M26", "待抵扣进项税 -300.00千元"), note("N5", "2026-03-31", "3M26", "待抵扣进项税 -310.00千元")]}
        must = C.AgentController.__new__(C.AgentController)._must_address(view)
        refs = {m["ref"]: m for m in must}
        self.assertEqual(refs["N3"]["also"], ["N1", "N2"], "one adjustment of the account across three periods")
        self.assertNotIn("N1", refs)
        self.assertIn("N4", refs)
        self.assertIn("N5", refs, "the same words twice in one period are two adjustments")
        self.assertNotIn("also", refs["N4"])

    def test_bridge_notes_have_no_period_and_say_it_in_the_text_and_are_still_one_adjustment(self):
        """2026-12-10, a review on the real file: the notes read off the bridge sheets are filed with period None and the year only in the tag of the text
        (「2023」Audit ADJ#2…). Taken as one period for all, two years of one adjustment looked like two notes of one period and were not merged."""
        def note(ref, tag, text):
            return {"ref": ref, "kind": "adjustment", "period": None, "text": f"「{tag}」{text}"}
        view = {"account": "其他应付款", "periods": ["2023-12-31", "2024-12-31"],
                "totals": [{"period": "2024-12-31", "basis": "authority_adjusted", "yuan": 5000000.0}],
                "notes": [note("N19", "2023", "Audit ADJ#2 押金重分类 +1,200.00千元"), note("N20", "2024", "Audit ADJ#2 押金重分类 +1,500.00千元")]}
        must = C.AgentController.__new__(C.AgentController)._must_address(view)
        refs = {m["ref"]: m for m in must}
        self.assertEqual(list(refs), ["N20"], "the latest year stands for both")
        self.assertEqual(refs["N20"]["also"], ["N19"])
        twice = {**view, "notes": [note("N1", "2024", "Audit ADJ#2 押金重分类 +1,200.00千元"), note("N2", "2024", "Audit ADJ#2 押金重分类 +1,500.00千元")]}
        refs = {m["ref"]: m for m in C.AgentController.__new__(C.AgentController)._must_address(twice)}
        self.assertEqual(sorted(refs), ["N1", "N2"], "the same year twice is two adjustments")

    def test_a_paragraph_that_cites_one_note_of_a_group_is_not_flagged_for_the_others(self):
        must = [{"ref": "N3", "why": "w", "text": "t", "also": ["N1", "N2"], "amounts": [], "account": "a"}]
        c = C.AgentController.__new__(C.AgentController)
        c._research_open = []
        ok = {"verdicts": [{"verdict": "verified", "findings": []}]}
        flags = c._flags("a", {}, must, [{"text": "x", "cites": ["N1"]}], ok, [], False)
        self.assertNotIn("deferred_note", [f["kind"] for f in flags])
        flags = c._flags("a", {}, must, [{"text": "x", "cites": []}], ok, [], False)
        self.assertIn("deferred_note", [f["kind"] for f in flags])

    def test_a_figure_in_thousands_written_in_ten_thousands_is_the_figure_of_the_note(self):
        must = [{"ref": "N2", "why": "adjustment of 14% of the balance", "text": "「2023」「示意性调整后」：长期应付款 +442.27千元",
                 "amounts": [442270.0], "account": "长期应付款"}]
        ok = {"verdicts": [{"verdict": "verified"}]}
        said = [{"text": "2023年审计调整将股东借款利息代扣代缴税金44.2万元从其他应付款重分类至长期应付款。", "cites": ["N7"]}]
        self.assertEqual(C.AgentController._unaddressed(must, said, ok, []), [])

    def test_a_material_note_stated_with_its_ref_is_not_deferred(self):
        def state(system, user, n):
            view = writer_view(user)
            return {"draft": {"claims": [amount_claim(view, P2, GOOD),
                                         {"kind": "descriptive", "periods": [P2], "cites": ["N1"], "text": "部分应收租金按直线法确认，尚未开票。"}],
                              "unresolved": []}}
        writer = Writer(state)
        work = self._noted(writer, [self.NOTE])
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(len(writer.users), 1)
        self.assertNotIn("deferred_note", [f["kind"] for f in work.source.candidates[ACCOUNT].flags])

    def test_a_paragraph_handed_to_the_tool_loop_is_held_to_the_same_notes_and_flagged(self):
        # 2026-11-08: a handed-over paragraph stated 2 of 8 material notes and carried no flag
        def fn(system, user, n):
            if n == 1:
                return {"need_evidence": "需要查附注"}
            view = evidence_of(returned(user))
            if "validate_candidate(" not in user:
                return tool("validate_candidate", account=ACCOUNT, claims=[amount_claim(view, P2, GOOD)])
            if "material notes not stated" not in user:
                return {"done": {"account": ACCOUNT, "export": False, "summary": "ok"}}
            return {"done": {"account": ACCOUNT, "export": False, "summary": "ok",
                             "unresolved": ["N1：直线法租金的金额未单独列示，需人工确认"]}}
        writer = Writer(fn)
        work = self._noted(writer, [self.NOTE])
        turn = work.edit("撰写应收账款的段落", ACCOUNT, accept=True)
        self.assertIn("MUST ADDRESS", writer.users[1])
        self.assertTrue(any("NOTE_UNADDRESSED" in u or "material notes not stated" in u for u in writer.users[2:]),
                        "dropping it silently is sent back in the loop too")
        self.assertTrue(turn.ok, turn.report)
        kinds = [(f["kind"], f.get("ref")) for f in work.source.candidates[ACCOUNT].flags]
        self.assertIn(("deferred_note", "N1"), kinds)
        self.assertIn("tool_loop", [k for k, _r in kinds])

    def test_periods_are_labelled_as_a_balance_or_a_flow(self):
        work = self._work(Writer(lambda *a: {}))
        ctl = C.AgentController(work.source, lambda *a: {}, language="Chi")
        view = T.get_account_evidence(work.source, ACCOUNT)
        self.assertEqual(ctl._period_labels(ACCOUNT, view), {P1: "2024年12月31日", P2: "2025年12月31日"})
        work.source.contracts[ACCOUNT].statement_type = "IS"
        self.assertEqual(ctl._period_labels(ACCOUNT, view), {P1: "2024年度", P2: "2025年度"})

    def test_a_plain_paragraph_with_nothing_to_judge_is_not_sent_for_review(self):
        reviewer = Writer(lambda system, user, n: {"objections": [], "missing": []})
        work = self._work(Writer(lambda system, user, n: {"add": []}), escalation=reviewer, mode="escalate", config=self.REVIEWED)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual((len(reviewer.users), turn.report["review"]["reasons"]), (0, []))

    def test_one_account_is_written_in_one_call_with_no_tool_menu_from_evidence_the_controller_read(self):
        writer = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})
        work = self._work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT, accept=True)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual((len(writer.users), work.shared.calls, turn.tool_path), (1, 1, []))
        self.assertNotIn("Tools:", writer.systems[0])
        self.assertNotIn("validate_candidate", writer.systems[0])
        self.assertIn("EVIDENCE for 应收账款", writer.users[0])
        self.assertLess(writer.users[0].index("EVIDENCE for"), writer.users[0].index("REQUEST:"), "the part that repeats comes first")
        self.assertTrue(work.source.candidates[ACCOUNT].accepted)

    def test_the_loop_would_have_sent_the_tool_menu_every_call(self):
        loop_system = C.system_prompt("edit", self._work(Writer(lambda *a: {})).source, "Chi")
        writer = C.writer_system_prompt("Chi")
        self.assertNotIn(T.describe_tools()[:300], writer)
        # 2x until 2026-11-09; the writer's rules then grew by the detail rows, the tab's other tables and the house style
        # (about 450 characters), which the tool menu does not carry either; 2026-11-17 by the rule that a cause with no note is
        # not written (about 250 characters, in the loop's protocol too)
        self.assertGreater(len(loop_system), 1.4 * len(writer))

    def test_a_rejected_claim_is_repaired_alone_and_the_verified_one_stays_byte_for_byte(self):
        def fn(system, user, n):
            view = writer_view(user)
            if n == 1:
                return {"draft": {"claims": [amount_claim(view, P2, GOOD), amount_claim(view, P1, "2024年12月31日应收账款余额150.0万元")],
                                  "unresolved": []}}
            return {"fix": [{"index": 0, "claim": amount_claim(view, P2, "改写已核实的句子")},
                            {"index": 1, "claim": amount_claim(view, P1, "2024年12月31日应收账款余额100.0万元")}]}
        writer = Writer(fn)
        work = self._work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        repair = writer.users[1]
        self.assertIn("KEPT", repair)
        self.assertIn("[0] " + GOOD, repair)
        self.assertIn("REJECTED", repair)
        self.assertIn("150.0万元", repair.split("REJECTED", 1)[1])
        final = work.source.candidates[ACCOUNT].claims
        self.assertEqual(final[0]["text"], GOOD, "a fix aimed at a kept claim is ignored")
        self.assertEqual(len(writer.users), 2)

    def test_the_adviser_says_the_balance_once_a_later_sentence_that_only_repeats_it_goes(self):
        # the acceptance run, 2026-12-07: three paragraphs of twelve ended with the balance again ("……余额为343.7万元。"), the answer
        # the writer had to REQUIRED_NOT_STATED as it may not change a verified sentence. With agent.buyside Python keeps it once.
        again = "截至2025年12月31日，应收账款余额为130.0万元。"

        def fn(system, user, n):
            view = writer_view(user)
            return {"draft": {"claims": [amount_claim(view, P2, GOOD), amount_claim(view, P2, again)], "unresolved": []}}
        for buyside, texts in ((True, [GOOD]), (False, [GOOD, again])):
            work = self._work(Writer(fn), config={"agent": {"buyside": buyside, "repair_inference": False}})
            turn = work.edit("撰写应收账款的段落", ACCOUNT)
            self.assertTrue(turn.ok, turn.report)
            self.assertEqual([c["text"] for c in work.source.candidates[ACCOUNT].claims], texts, buyside)
            self.assertEqual(work.source.candidates[ACCOUNT].outcome.get("failed"), 0)

    def test_a_draft_that_leaves_out_the_latest_balance_is_sent_back_until_it_states_it(self):
        def fn(system, user, n):
            view = writer_view(user)
            move = next(d["ref"] for d in view["derived"] if d["kind"] == "movement")
            if n == 1:
                return {"draft": {"claims": [{"kind": "movement", "periods": [P1, P2], "cites": [move], "text": "较2024年末增加30.0万元"}],
                                  "unresolved": []}}
            return {"fix": [], "add": [amount_claim(view, P2, GOOD)]}
        writer = Writer(fn)
        work = self._work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertIn("REQUIRED_NOT_STATED", writer.users[1])
        self.assertEqual(len(work.source.candidates[ACCOUNT].claims), 2)

    def test_a_claim_that_cites_a_movement_declares_both_of_its_periods(self):
        def fn(system, user, n):
            view = writer_view(user)
            move = next(d["ref"] for d in view["derived"] if d["kind"] == "movement")
            return {"draft": {"claims": [amount_claim(view, P2, GOOD), {"kind": "movement", "periods": [P2], "cites": [move],
                                                                        "text": "2025年12月31日较2024年12月31日增加30.0万元"}], "unresolved": []}}
        writer = Writer(fn)
        work = self._work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(len(writer.users), 1)
        self.assertEqual(work.source.candidates[ACCOUNT].claims[1]["periods"], [P1, P2])

    def test_a_draft_with_a_stray_tool_or_none_evidence_key_is_still_a_draft(self):
        for extra in ({"tool": None}, {"need_evidence": "无"}, {"need_evidence": "None; the evidence is sufficient"}, {"tool": None, "need_evidence": ""}):
            writer = Writer(lambda system, user, n, e=extra: dict({"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}}, **e))
            work = self._work(writer)
            turn = work.edit("撰写应收账款的段落", ACCOUNT)
            self.assertTrue(turn.ok, (extra, turn.report))
            self.assertEqual((len(writer.users), turn.report.get("prepared_fallback")), (1, None), extra)

    def test_the_writer_can_hand_the_turn_to_the_tool_loop_with_the_evidence_already_read(self):
        def fn(system, user, n):
            if n == 1:
                return {"need_evidence": "需要查附注"}
            if "Tools:" not in system:
                raise AssertionError("the loop sends the tool menu")
            view = evidence_of(returned(user))
            if "validate_candidate(" not in user:
                return tool("validate_candidate", account=ACCOUNT, claims=[amount_claim(view, P2, GOOD)])
            return {"done": {"account": ACCOUNT, "export": False, "summary": "ok"}}
        writer = Writer(fn)
        work = self._work(writer)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertIn("TOOL get_account_evidence(", writer.users[1], "the loop starts with the evidence the controller read")
        self.assertNotIn("get_account_evidence", turn.tool_path, "the model did not have to fetch it")
        self.assertEqual(turn.report.get("prepared_fallback"), "需要查附注")

    def test_the_first_model_writes_and_the_second_repairs_after_repeated_failures(self):
        def wrong(system, user, n):
            view = writer_view(user)
            claim = amount_claim(view, P2, f"2025年12月31日应收账款余额{150 + n:.1f}万元")
            return {"draft": {"claims": [claim], "unresolved": []}} if n == 1 else {"fix": [{"index": 0, "claim": claim}]}
        primary = Writer(wrong)
        pro = Writer(lambda system, user, n: {"fix": [{"index": 0, "claim": amount_claim(writer_view(user), P2, GOOD)}]})
        work = self._work(primary, escalation=pro, mode="escalate")
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual([e["reason"] for e in turn.report["routing"]["escalations"]], ["capability"])
        self.assertEqual((len(primary.users), len(pro.users)), (2, 1))
        self.assertIn("REJECTED", pro.users[0], "the stronger model gets the rejected claim, not the whole task again")

    def test_an_account_that_raises_is_recorded_and_the_others_are_still_written(self):
        # 2026-11-09: a KeyError in one account's evidence stopped two whole trial arms
        def fn(system, user, n):
            view = writer_view(user)
            return {"draft": {"claims": [amount_claim(view, P2, "2025年12月31日其他应收款余额130.0万元")], "unresolved": []}}
        work = self._work(Writer(fn), extra_account=True)
        real = work._run

        def run(text, mode, key, **kwargs):
            if key == ACCOUNT:
                raise KeyError("ref")                  # outside the controller, which catches a model's own failure
            return real(text, mode, key, **kwargs)
        seen = []
        with mock.patch.object(work, "_run", side_effect=run):
            done = work.draft_entity(on_account=lambda key, turn: seen.append((key, turn.stop_reason)))
        self.assertIn((ACCOUNT, "error"), seen)
        self.assertIn(OTHER, [k for k, _r in seen], "the next account is still written")
        row = next(r for r in done["rows"] if r["account"] == ACCOUNT)
        self.assertIn("KeyError", row["error"])

    def test_an_entity_is_drafted_account_by_account_with_a_fresh_memory_and_a_first_generation_deck_names_what_is_missing(self):
        def fn(system, user, n):
            view = writer_view(user)
            text = GOOD if view["account"] == ACCOUNT else "其他应收款余额999.0万元"
            claim = amount_claim(view, P2, text)
            return {"draft": {"claims": [claim], "unresolved": []}} if "REJECTED" not in user else {"fix": [{"index": 0, "claim": claim}]}
        writer = Writer(fn)
        work = self._work(writer, extra_account=True)
        done = work.draft_entity()
        self.assertEqual(done["ok"], [ACCOUNT])
        self.assertEqual(done["not_finished"], [OTHER])
        later = [u for u in writer.users if "EVIDENCE for 其他应收款" in u]
        self.assertTrue(later)
        self.assertTrue(all("EARLIER IN THIS SESSION" not in u and GOOD not in u for u in later), "no account's text rides along with the next")
        from fdd_utils.agent.export import merged_results, session_delivery
        work.source.base_results = {OTHER: {"final": "旧流程的文字"}}
        results = merged_results(work.source, [ACCOUNT], first_generation=True)
        self.assertNotIn(OTHER, results, "a first generation never borrows a base run's text")
        delivery = session_delivery(work.source, results, edited=[ACCOUNT], first_generation=True)
        missing = [f for f in delivery.findings if f.code == "ACCOUNT_NOT_DRAFTED"]
        self.assertEqual([(f.severity, f.account) for f in missing], [("blocked", OTHER)])
        self.assertEqual(delivery.status, "blocked")
        self.assertIn("its last attempt stopped on", missing[0].message, "an app run keeps no session file: the finding says what stopped the account")
        self.assertEqual(list(work.source.draft_failures), [OTHER])

    def test_a_person_can_set_aside_a_finding_that_does_not_hold_and_the_deck_says_so(self):
        """2026-12-11: ACCOUNT_NOT_DRAFTED on an account the report does not need kept the deck blocked for good. The person dismisses it with a reason;
        the next decision lists it as dismissed, the reason is saved with the session, Undo puts it back, and a finding that changed is not covered."""
        from fdd_utils.agent.export import merged_results, session_delivery

        def fn(system, user, n):
            view = writer_view(user)
            text = GOOD if view["account"] == ACCOUNT else "其他应收款余额999.0万元"
            claim = amount_claim(view, P2, text)
            return {"draft": {"claims": [claim], "unresolved": []}} if "REJECTED" not in user else {"fix": [{"index": 0, "claim": claim}]}
        work = self._work(Writer(fn), extra_account=True)
        work.draft_entity()

        def decide():
            results = merged_results(work.source, [ACCOUNT], first_generation=True)
            return session_delivery(work.source, results, edited=[ACCOUNT], first_generation=True)
        before = decide()
        finding = next(f for f in before.findings if f.code == "ACCOUNT_NOT_DRAFTED")
        self.assertEqual((before.status, finding.account), ("blocked", OTHER))
        for args, code in (((finding.code, OTHER, finding.message, ""), "NO_REASON"), (((finding.code, OTHER, finding.message, "x")), "NO_REASON"), (((finding.code, OTHER, finding.message, "..")), "NO_REASON"),
                           (("NO_RESULTS", "", "nothing", "go on"), "NOT_DISMISSABLE"), (("", OTHER, "", "because"), "NO_FINDING")):
            refused = work.dismiss_issue(*args)
            self.assertEqual((refused["ok"], refused["error"]["code"]), (False, code), args)
        self.assertEqual(work.source.dismissed_issues, {}, "nothing was kept by a refusal")
        two = work.dismiss_issue(finding.code, OTHER, finding.message, "误判")
        self.assertTrue(two["ok"], "a reason of two characters is a reason (a review of 59763de: three locked 误判 and OK out)")
        self.assertTrue(work.undo_dismiss(two["key"]))
        done = work.dismiss_issue(finding.code, OTHER, finding.message, "the report does not cover this account")
        self.assertTrue(done["ok"], done)
        after = decide()
        self.assertNotIn("ACCOUNT_NOT_DRAFTED", [f.code for f in after.findings])
        self.assertEqual([(x["code"], x["account"], x["reason"]) for x in after.dismissed], [("ACCOUNT_NOT_DRAFTED", OTHER, "the report does not cover this account")])
        self.assertNotEqual(after.status, "blocked")
        self.assertEqual(work.events[-1]["type"], "issue_dismissed")
        data = work.to_dict()
        self.assertEqual(list(data["dismissed_issues"].values())[0]["reason"], "the report does not cover this account")
        again = self._work(Writer(fn), extra_account=True)
        again._restore(data)
        self.assertEqual(again.source.dismissed_issues, work.source.dismissed_issues, "kept with the session")
        self.assertTrue(work.undo_dismiss(done["key"]))
        self.assertFalse(work.undo_dismiss(done["key"]), "a second undo finds nothing")
        self.assertEqual((decide().status, decide().dismissed), ("blocked", []))
        self.assertEqual(work.events[-1]["type"], "issue_dismissal_undone")
        work.dismiss_issue(finding.code, OTHER, finding.message + " (an older wording)", "the report does not cover this account")
        self.assertEqual(decide().status, "blocked", "a dismissal of other wording does not cover this finding")


class LeadWrite(unittest.TestCase):
    """agent.lead_write: the model leads (understands, decides who writes, checks every claim and decides); Python reads, computes
    and verifies as a tool whose report the lead reads."""

    def _work(self, writer, lead=None):
        tmp = tempfile.mkdtemp(prefix="lead_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        return W.WorkSession(source, model=writer, escalation=lead, model_name="m", policy=R.Policy(mode="escalate" if lead else "single"),
                             budget=C.Budget(max_steps=10), prepare=True, config={"agent": {"lead_write": True}})

    @staticmethod
    def lead(check, writer="cheap"):
        """A lead that reads the evidence (one point: the balance) and answers checks with check(n_claims, round)."""
        state = {"round": 0}

        def fn(system, user, n):
            if "You lead the writing" in system:
                view = writer_view(user)
                return {"points": [{"point": "最新余额", "refs": [total_ref(view, P2)], "why": "the balance"}], "cautions": [],
                        "difficulty": "simple", "writer": writer}
            if "You check ONE paragraph" in system:
                state["round"] += 1
                return check(len([l for l in user.splitlines() if l.startswith("  [")]), state["round"])
            return {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}}      # asked to write (strong)
        return Writer(fn)

    @staticmethod
    def all_ok(n, rnd):
        return {"claims": [{"index": i, "verdict": "ok", "why": "true to what it cites"} for i in range(n)], "missing": []}

    def test_the_lead_reads_decides_and_checks_and_the_cheap_model_writes(self):
        writer = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})
        lead = self.lead(self.all_ok)
        work = self._work(writer, lead)
        turn = work.edit("撰写应收账款的段落", ACCOUNT, accept=True)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual((len(lead.users), len(writer.users)), (2, 1), "the lead understands and checks; the cheap model writes")
        self.assertIn("POINTS TO MAKE", writer.users[0])
        purposes = work.shared.summary()["by_purpose"]
        self.assertEqual((purposes["understand"]["calls"], purposes["check"]["calls"]), (1, 1))
        self.assertIn("verifier: verified", lead.users[1], "the check reads the verifier's report")
        self.assertEqual(work.source.candidates[ACCOUNT].review["status"], "lead_accepted")
        self.assertTrue(work.source.candidates[ACCOUNT].accepted)
        self.assertTrue(turn.report["lead"]["understanding"]["points"], "the understanding is kept in the state")

    def test_the_lead_sends_back_one_claim_with_what_must_change_and_the_rest_stays(self):
        def write(system, user, n):
            view = writer_view(user)
            if n == 1:
                return {"draft": {"claims": [amount_claim(view, P2, GOOD),
                                             {"kind": "descriptive", "periods": [P2], "cites": [total_ref(view, P2)], "text": "应收账款需要持续关注。"}],
                                  "unresolved": []}}
            return {"fix": [{"index": 0, "claim": amount_claim(view, P2, "改写")}, {"index": 1, "drop": "空泛"}]}
        check = lambda n, rnd: ({"claims": [{"index": 0, "verdict": "ok", "why": "ok"}, {"index": 1, "verdict": "fix", "why": "空泛",
                                                                                    "fix": "删去或写出具体事实", "by": "cheap"}], "missing": []}
                                if rnd == 1 else self.all_ok(n, rnd))
        writer, lead = Writer(write), self.lead(check)
        work = self._work(writer, lead)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertIn("CHECK: 空泛", writer.users[1])
        self.assertEqual([c["text"] for c in work.source.candidates[ACCOUNT].claims], [GOOD], "the kept claim is not rewritten")

    def test_a_claim_the_lead_keeps_against_the_verifier_is_accepted_and_goes_to_a_person(self):
        writer = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD),
                                                                       amount_claim(writer_view(user), P1, "2024年12月31日余额150.0万元")],
                                                            "unresolved": []}})
        work = self._work(writer, self.lead(self.all_ok))
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        candidate = work.source.candidates[ACCOUNT]
        self.assertFalse(candidate.outcome["ok"], "the verifier's own result is kept as it was")
        self.assertTrue(candidate.validated)
        self.assertEqual([o["claim"] for o in candidate.review["overruled"]], [1])
        self.assertIn("verifier_overruled", [f["kind"] for f in candidate.flags])
        from fdd_utils.agent.export import review_findings
        self.assertIn("VERIFIER_OVERRULED", [f.code for f in review_findings(work.source, [ACCOUNT])])

    def test_a_check_without_a_verdict_for_every_claim_is_no_check(self):
        writer = Writer(lambda system, user, n: {"draft": {"claims": [amount_claim(writer_view(user), P2, GOOD)], "unresolved": []}})
        lead = self.lead(lambda n, rnd: {"claims": [], "missing": []})
        work = self._work(writer, lead)
        turn = work.edit("撰写应收账款的段落", ACCOUNT, accept=True)
        self.assertEqual((turn.ok, turn.stop_reason), (False, "review_pending"))
        self.assertEqual(len(lead.users), 3, "asked once more, then left to a person")
        self.assertFalse(work.source.candidates[ACCOUNT].accepted)

    def test_the_lead_can_give_a_hard_account_to_the_strong_model(self):
        writer = Writer(lambda system, user, n: {"draft": {"claims": [], "unresolved": []}})
        lead = self.lead(self.all_ok, writer="strong")
        work = self._work(writer, lead)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual((len(writer.users), len(lead.users)), (0, 3), "the strong model understood, wrote and checked")

    def test_with_one_model_it_leads_writes_and_checks(self):
        lead = self.lead(self.all_ok)
        work = self._work(lead)
        turn = work.edit("撰写应收账款的段落", ACCOUNT)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(len(lead.users), 3)


class WholeDatabookTrial(unittest.TestCase):
    """entity_trial.py: the arms are what they say, and the legacy row is what the ledger recorded for that run, nothing else."""

    CFG = {"agent": {"models": {"primary": {"provider": "dashscope", "model": "flash-id"}, "escalation": {"provider": "dashscope", "model": "pro-id"}}},
           "dashscope": {"available_models": [{"id": "pro-id", "price_in": 12, "price_out": 24}, {"id": "flash-id", "price_in": 1, "price_out": 2}]}}

    def args(self, **kw):
        return SimpleNamespace(**{"max_output": 4000, "escalate_after": 1, **kw})

    def test_each_arm_is_the_model_and_the_path_it_names(self):
        import entity_trial as E
        got = {n: E.arm_setup(self.CFG, n, self.args()) for n in E.ARMS}
        self.assertEqual((got["pro"]["primary"]["model"], got["pro"]["escalation"], got["pro"]["prepare"]), ("pro-id", None, True))
        self.assertEqual((got["flash"]["primary"]["model"], got["flash"]["escalation"]), ("flash-id", None))
        self.assertEqual((got["mixed"]["primary"]["model"], got["mixed"]["escalation"]["model"], got["mixed"]["routing"], got["mixed"]["escalate_after"]),
                         ("flash-id", "pro-id", "escalate", 1))
        self.assertEqual((got["loop"]["prepare"], got["loop"]["routing"]), (False, "escalate"))
        self.assertEqual([(got[n].get("seed"), got[n].get("review")) for n in ("mixed", "seeded", "reviewed")],
                         [(False, False), (True, False), (True, True)])
        self.assertEqual(got["reviewed"]["escalation"]["model"], "pro-id", "the reviewer is the stronger model")
        cfg = E.arm_config(self.CFG, got["reviewed"])
        self.assertEqual((cfg["agent"]["seed_facts"], cfg["agent"]["review_meaning"]), (True, True))
        # checked: the cheaper writes alone, the stronger only marks (never takes over a write)
        from fdd_utils.agent import flag as F
        self.assertEqual((got["checked"]["primary"]["model"], got["checked"]["escalation"]["model"], got["checked"]["escalate_after"]),
                         ("flash-id", "pro-id", 99))
        cfg = E.arm_config(self.CFG, got["checked"])
        self.assertEqual((cfg["agent"]["review_meaning"], F.review_meaning(cfg), F.review_marks_only(cfg)), ("mark", True, True))
        self.assertFalse(F.review_marks_only(E.arm_config(self.CFG, got["reviewed"])))
        self.assertTrue(all(s["primary"]["max_output"] == 4000 for s in got.values()))
        cfg = E.arm_config(self.CFG, got["pro"])
        self.assertEqual((cfg["agent"]["models"]["primary"]["model"], cfg["agent"]["prepared_write"], cfg["agent"]["routing"]), ("pro-id", True, "single"))
        self.assertEqual(self.CFG["agent"]["models"]["primary"]["model"], "flash-id", "the arm's config is a copy")

    def test_the_legacy_row_is_the_ledger_for_that_runs_file_and_time_window(self):
        import entity_trial as E
        tmp = Path(tempfile.mkdtemp(prefix="trial_"))
        run = tmp / "run_20261030_180626"
        run.mkdir()
        (run / "results.yml").write_text("{}", encoding="utf-8")
        (run / "run_identity.json").write_text(json.dumps({"workbook": "C:/x/book.xlsx", "written_at": "2026-10-30T18:40:00"}), encoding="utf-8")
        rows = [
            {"time": "2026-10-30T18:07:00", "file": "book.xlsx", "provider": "dashscope", "model": "pro-id", "prompt_tokens": 1000, "completion_tokens": 100,
             "cached_prompt_tokens": 400},
            {"time": "2026-10-30T18:30:00", "file": "book.xlsx", "provider": "dashscope", "model": "pro-id", "ok": False},
            {"time": "2026-10-30T18:31:00", "file": "book.xlsx", "provider": "dashscope", "model": "pro-id", "token_source": "response_cache"},
            {"time": "2026-10-30T18:32:00", "file": "other.xlsx", "provider": "dashscope", "model": "pro-id", "prompt_tokens": 9999},
            {"time": "2026-10-30T20:00:00", "file": "book.xlsx", "provider": "dashscope", "model": "pro-id", "prompt_tokens": 9999},
        ]
        ledger = tmp / "usage.jsonl"
        ledger.write_text("\n".join(json.dumps(r) for r in rows), encoding="utf-8")
        got = E.legacy_usage(str(run), self.CFG, ledger=ledger)
        self.assertEqual({k: got["total"][k] for k in ("calls", "failed", "response_cache", "in", "cached", "out")},
                         {"calls": 1, "failed": 1, "response_cache": 1, "in": 1000, "cached": 400, "out": 100})
        self.assertEqual(got["total"]["cost"], round((1000 * 12 + 100 * 24) / 1e6, 4))
        self.assertIn("error", E.legacy_usage(str(run), self.CFG, ledger=tmp / "missing.jsonl"), "no ledger: said, not estimated")

    def test_an_arm_that_fails_halfway_keeps_what_it_did_and_what_it_spent(self):
        import entity_trial as E
        tmp = tempfile.mkdtemp(prefix="trial_fail_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        from test_claims import build as build_contract
        other = build_contract(account=OTHER)
        other.binding = source.binding.to_dict()
        source.contracts[OTHER] = other
        opened = lambda path, **kw: W.WorkSession(source, **{k: v for k, v in kw.items() if k != "config"}, config={"agent": {}})
        real, calls = E.coverage, {"n": 0}

        def coverage_then_fail(*a, **kw):
            calls["n"] += 1
            if calls["n"] == 2:
                raise RuntimeError("disk full")
            return real(*a, **kw)
        rows = []
        setup = E.arm_setup(self.CFG, "pro", self.args())
        with mock.patch.object(W.WorkSession, "open", side_effect=opened), mock.patch.object(E, "coverage", side_effect=coverage_then_fail), \
                mock.patch.object(E, "OUT_DIR", Path(tmp)):
            res = E.run_arm("pro", setup, self.CFG, book, Path(tmp), R.Limits(), select=lambda work: [ACCOUNT, OTHER],
                            scripted={"primary": E.ScriptedWriter("x")}, stamp="t", deck=False, checkpoint=rows.append)
        self.assertIn("disk full", res["error"])
        self.assertEqual((res["done"], len(rows), rows[0]["case"]), (1, 1, 1), "the finished case is kept and was checkpointed")
        self.assertEqual(res["books"]["calls"], 2, "both accounts' calls are on the books, the failed one's too")
        self.assertTrue(res.get("session_file"))

    def test_the_checked_arm_reports_the_reviewer_marks_and_their_cost_on_each_account(self):
        # 2026-11-10: the review marked six drafts, but the review file and its digest were written per account before the
        # review ran, so neither showed one reviewer mark and no account carried a review call
        import entity_trial as E
        from trial_digest import digest
        tmp = tempfile.mkdtemp(prefix="trial_checked_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        seen_open = []

        def opened(path, **kw):
            seen_open.append({k: kw.get(k) for k in ("financials_from", "financials_sheet")})
            return W.WorkSession(source, **{k: v for k, v in kw.items() if k not in ("config", "financials_from", "financials_sheet")},
                                 config={"agent": {"review_meaning": "mark"}})
        reviewer = Writer(lambda system, user, n: {"objections": [{"index": 0, "why": "余额口径是调整前，需写明"}], "missing": []}
                          if "Judge meaning only" in system else {})
        setup = E.arm_setup(self.CFG, "checked", self.args())
        with mock.patch.object(W.WorkSession, "open", side_effect=opened), mock.patch.object(E, "OUT_DIR", Path(tmp)):
            res = E.run_arm("checked", setup, self.CFG, book, Path(tmp), R.Limits(), select=lambda work: [ACCOUNT],
                            scripted={"primary": E.ScriptedWriter("x"), "escalation": reviewer}, stamp="t", deck=False, overview="none",
                            financials={"financials_from": "rollup.xlsx", "financials_sheet": "甲Financials"})
        self.assertFalse(res.get("error"), res.get("error"))
        self.assertEqual(seen_open, [{"financials_from": "rollup.xlsx", "financials_sheet": "甲Financials"}], "the roll-up's sheet is read")
        row = res["per_account"][0]
        self.assertEqual((row["review_status"], row["review_calls"], row["calls"]), ("marked", 1, 2), "the review call is the account's")
        marks = res["_texts"][ACCOUNT]["deck_marks"]
        self.assertEqual([(m["claim"], m["colour"]) for m in marks], [(0, "orange")])
        self.assertTrue(marks[0]["why"].startswith("review_objection"), marks[0]["why"])
        md = E.quality_markdown({"stamp": "t", "arms": {"checked": res}}, {}, [ACCOUNT])
        self.assertIn("(1 by the reviewer)", "\n".join(digest(md)))
        # a run made before this fix: its saved session holds the marks, and the digest reads them from it without a model call
        from trial_digest import session_digest
        saved = json.loads(next(Path(tmp).glob("trial_checked_t.agent-session.json")).read_text(encoding="utf-8"))
        head = session_digest(saved)[0]
        self.assertIn("1 orange (1 by the reviewer)", head)
        self.assertIn("'marked': 1", head)

    def test_a_saved_draft_is_rechecked_by_the_verifier_as_it_is_now_without_a_model_call(self):
        # Phase A froze one draft; a check added afterwards is measured on that same text, and the saved file is left alone
        import recheck_session as RS
        tmp = tempfile.mkdtemp(prefix="recheck_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        path = os.path.join(W.DEFAULT_DIR, f"test-recheck-{os.getpid()}.agent-session.json")

        def load(**kw):
            fresh = session_on(book)
            fresh.load_params = {"workbook": book}
            return fresh
        try:
            with mock.patch.object(W.SourceSession, "load", side_effect=load):
                work = W.WorkSession.open(book, session_path=path, model=answer_policy(), budget=C.Budget(max_steps=6))
            work.ask("应收账款期末余额是多少？")
            work.report("把这段放入报告")
            work.save(path)
            saved = json.loads(Path(path).read_text(encoding="utf-8"))
            claim = saved["candidates"][ACCOUNT]["claims"][0]
            claim["text"] = claim["text"].rstrip("。") + "，该公司为主要客户"     # verified when saved; the verifier now sends it to a person
            Path(path).write_text(json.dumps(saved, ensure_ascii=False), encoding="utf-8")
            before = Path(path).read_bytes()
            with mock.patch.object(W.SourceSession, "load", side_effect=load):
                result = RS.recheck(book, path)
            self.assertEqual(Path(path).read_bytes(), before, "the saved session is read, never written")
        finally:
            if os.path.exists(path):
                os.remove(path)
        row = result["accounts"][ACCOUNT]
        self.assertEqual((row["before"], [(m["claim"], m["colour"]) for m in row["after"]]), ([], [(0, "orange")]))
        self.assertIn("AMBIGUOUS_SUBJECT", row["codes"])
        self.assertIn("new 1, gone 0, recoloured 0", RS.report(result)[0])

    def test_a_red_mark_that_stays_red_is_listed_with_its_refusals_its_periods_and_the_lines_it_cites(self):
        # 2026-11-17: a recheck printed only marks that changed; one red sentence stayed red and the reason it was refused (a wrong
        # sentence or a wrong refusal) could not be told without the figures behind it
        import recheck_session as RS
        tmp = tempfile.mkdtemp(prefix="recheck_red_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        path = os.path.join(W.DEFAULT_DIR, f"test-recheck-red-{os.getpid()}.agent-session.json")

        def load(**kw):
            fresh = session_on(book)
            fresh.load_params = {"workbook": book}
            return fresh
        try:
            with mock.patch.object(W.SourceSession, "load", side_effect=load):
                work = W.WorkSession.open(book, session_path=path, model=answer_policy(), budget=C.Budget(max_steps=6))
            work.ask("应收账款期末余额是多少？")
            work.report("把这段放入报告")
            work.save(path)
            saved = json.loads(Path(path).read_text(encoding="utf-8"))
            saved["candidates"][ACCOUNT]["claims"][0]["text"] = "2024年12月31日应收账款余额130.0万元"   # the amount under the wrong year
            Path(path).write_text(json.dumps(saved, ensure_ascii=False), encoding="utf-8")
            with mock.patch.object(W.SourceSession, "load", side_effect=load):
                result = RS.recheck(book, path)
        finally:
            if os.path.exists(path):
                os.remove(path)
        row = result["accounts"][ACCOUNT]
        self.assertEqual([m["colour"] for m in row["after"]], ["orange"], "a period binding the agent has not read is orange, not red")
        self.assertEqual([d["claim"] for d in row["red"]], [0])
        detail = row["red"][0]
        self.assertTrue(any(f.startswith("WRONG_PERIOD") for f in detail["findings"]), detail["findings"])
        self.assertEqual(detail["binds"], ["130.0万元 -> 2024年12月31日"])
        self.assertEqual(len(detail["cited"]), 1)
        self.assertIn("130.00万", detail["cited"][0])
        self.assertIn("2025-12-31", detail["cited"][0])
        text = "\n".join(RS.report(result))
        self.assertIn("STILL ORANGE", text)
        self.assertIn("amount read under:  130.0万元 -> 2024年12月31日", text)

    def test_a_blind_review_file_has_the_sentences_and_what_they_cite_and_nothing_the_verifier_said(self):
        import blind_review as BR
        tmp = tempfile.mkdtemp(prefix="blind_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        path = os.path.join(W.DEFAULT_DIR, f"test-blind-{os.getpid()}.agent-session.json")

        def load(**kw):
            fresh = session_on(book)
            fresh.load_params = {"workbook": book}
            return fresh
        try:
            with mock.patch.object(W.SourceSession, "load", side_effect=load):
                work = W.WorkSession.open(book, session_path=path, model=answer_policy(), budget=C.Budget(max_steps=6))
            work.ask("应收账款期末余额是多少？")
            work.report("把这段放入报告")
            work.save(path)
            saved = json.loads(Path(path).read_text(encoding="utf-8"))
            claims = saved["candidates"][ACCOUNT]["claims"]
            claims[0]["text"] = "2024年12月31日应收账款余额130.0万元"          # a sentence the verifier refuses (red in the deck)
            claims.append(dict(claims[0], text="2025年12月31日应收账款余额130.0万元"))
            saved["candidates"][ACCOUNT]["flags"] = [{"kind": "source_gap", "why": "no ageing in the evidence"}]
            Path(path).write_text(json.dumps(saved, ensure_ascii=False), encoding="utf-8")
            with mock.patch.object(W.SourceSession, "load", side_effect=load):
                text = BR.blind(book, path)
        finally:
            if os.path.exists(path):
                os.remove(path)
        self.assertIn(f"## 科目 1：{ACCOUNT}", text)
        self.assertIn("[0] 2024年12月31日应收账款余额130.0万元", text)
        self.assertIn("[1] 2025年12月31日应收账款余额130.0万元", text)
        self.assertRegex(text, r"- F7：2025-12-31 .*1,300,000\.00")                # the cited fact as read from the workbook, in yuan
        for word in ("WRONG_PERIOD", "red", "RED", "orange", "refus", "verified", "source_gap", "no ageing", "marked", "flag"):
            self.assertNotIn(word, text, f"a blind file must not carry the verifier's side: {word!r}")

    def test_a_review_packet_has_each_sentence_with_the_facts_it_cites_and_no_marks(self):
        import blind_review as BR
        tmp = tempfile.mkdtemp(prefix="packet_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        path = os.path.join(W.DEFAULT_DIR, f"test-packet-{os.getpid()}.agent-session.json")

        def load(**kw):
            fresh = session_on(book)
            fresh.load_params = {"workbook": book}
            return fresh
        try:
            with mock.patch.object(W.SourceSession, "load", side_effect=load):
                work = W.WorkSession.open(book, session_path=path, model=answer_policy(), budget=C.Budget(max_steps=6))
            work.ask("应收账款期末余额是多少？")
            work.report("把这段放入报告")
            work.save(path)
            saved = json.loads(Path(path).read_text(encoding="utf-8"))
            saved["candidates"][ACCOUNT]["claims"][0]["text"] = "2024年12月31日应收账款余额130.0万元"      # refused by the verifier
            saved["candidates"][ACCOUNT]["flags"] = [{"kind": "source_gap", "why": "no ageing"}]
            Path(path).write_text(json.dumps(saved, ensure_ascii=False), encoding="utf-8")
            with mock.patch.object(W.SourceSession, "load", side_effect=load):
                text = BR.packet(book, path, every=1)
                skipped = BR.packet(book, path, every=2)
                everything = BR.packet(book, path, every=2, everything=True)
        finally:
            if os.path.exists(path):
                os.remove(path)
        self.assertIn(f"### 科目 1：{ACCOUNT}", text)
        self.assertIn("[0] 2024年12月31日应收账款余额130.0万元", text)
        self.assertRegex(text, r"    ← F7 T 25-12-31 \(合计\) 130\.00万 \[\w+\] @\S+!\d+")
        for word in ("WRONG_PERIOD", "red", "orange", "refus", "verified", "source_gap", "no ageing", "marked"):
            self.assertNotIn(word, text)
        self.assertEqual(skipped, "", "with one account, every second account selects none")
        self.assertEqual(everything, text)

    def test_the_packet_of_every_book_goes_into_one_file_with_a_book_line_for_each_trial_stamp(self):
        import portfolio_trial as PT
        tmp = Path(tempfile.mkdtemp(prefix="packet_all_"))
        found = [{"portfolio": "I", "rollup": Path("r.xlsx"), "pick": [
                     {"entity": "北湖", "path": Path("a.xlsx"), "sheet": "北湖Financials", "sha": "abcd1234"},
                     {"entity": "东湖", "path": Path("b.xlsx"), "sheet": "东湖Financials", "sha": "ffff0000"}]}]
        (tmp / "trial_20260101_000000.json").write_text(json.dumps({"databook_sha256": "abcd1234" + "0" * 56, "scripted": False,
                                                                    "arms": {"flash": {}}}), encoding="utf-8")
        (tmp / "trial_flash_20260101_000000.agent-session.json").write_text("{}", encoding="utf-8")
        seen = []

        def build(book, session, every, everything):
            seen.append((book, every, everything))
            return "### 科目 3：甲\n[0] s\n"
        lines = PT.packet_all(found, out_dir=tmp, build=build, every=3)
        self.assertEqual(seen, [("a.xlsx", 3, False)])
        self.assertEqual((tmp / "review_packet.txt").read_text(encoding="utf-8"), "BOOK|20260101_000000\n### 科目 3：甲\n[0] s\n")
        self.assertIn("1 account(s)", lines[0])
        self.assertIn("no paid trial of this workbook", lines[1])
        self.assertIn("written:", lines[-1])

    def test_the_blind_files_are_written_one_per_book_and_arm_from_the_newest_paid_trial(self):
        import portfolio_trial as PT
        tmp = Path(tempfile.mkdtemp(prefix="blind_all_"))
        found = [{"portfolio": "I", "rollup": Path("r.xlsx"), "pick": [
                     {"entity": "北湖", "path": Path("a.xlsx"), "sheet": "北湖Financials", "sha": "abcd1234"},
                     {"entity": "东湖", "path": Path("b.xlsx"), "sheet": "东湖Financials", "sha": "ffff0000"}]}]
        (tmp / "trial_20260101_000000.json").write_text(json.dumps({"databook_sha256": "abcd1234" + "0" * 56, "scripted": False,
                                                                    "arms": {"flash": {}}}), encoding="utf-8")
        (tmp / "trial_flash_20260101_000000.agent-session.json").write_text("{}", encoding="utf-8")
        seen = []
        lines = PT.blind_all(found, out_dir=tmp, build=lambda book, session: seen.append((book, Path(session).name)) or "# x\n## 科目 1：甲\n")
        self.assertEqual(seen, [("a.xlsx", "trial_flash_20260101_000000.agent-session.json")])
        self.assertEqual((tmp / "trial_blind_flash_20260101_000000.md").read_text(encoding="utf-8"), "# x\n## 科目 1：甲\n")
        self.assertIn("1 account(s)", lines[0])
        self.assertIn("no paid trial of this workbook", lines[1], "the second book has none")

    def test_a_portfolio_folder_runs_one_entity_per_portfolio_against_its_roll_up_sheet_with_one_gate(self):
        import portfolio_trial as PT
        from openpyxl import Workbook
        tmp = Path(tempfile.mkdtemp(prefix="portfolio_"))

        def book(name, sheets, hidden=()):
            wb = Workbook()
            wb.active.title = sheets[0]
            for s_ in sheets[1:]:
                wb.create_sheet(s_)
            for s_ in hidden:
                wb.create_sheet(s_).sheet_state = "hidden"
            wb.save(tmp / name)
        book("Project T.Portfolio I.databook. 主表.xlsx", ["南湖Financials", "北湖Financials", "Summary"])
        book("Project T.Portfolio I.南湖.xlsx", ["BS", "IS", "AR"], hidden=["H1", "H2", "H3", "H4"])   # hidden tabs are not counted
        book("Project T.Portfolio I.北湖.xlsx", ["BS", "IS", "AR", "AP"])
        book("Project T.Portfolio II.databook. 主表.xlsx", ["东湖Financials"])
        book("Project T.Portfolio II.东湖.xlsx", ["BS", "IS"])
        found = PT.survey(str(tmp))
        self.assertEqual([(g["portfolio"], [r["entity"] for r in g["pick"]]) for g in found], [("I", ["北湖"]), ("II", ["东湖"])])
        self.assertIn("will run 2 book(s): 北湖, 东湖", "\n".join(PT.show(found)))
        calls, gates = [], []
        from types import SimpleNamespace
        args = SimpleNamespace(arms="checked,pro", max_cost_per_book=12.0, overview="none", flash="f::x", pro="p::y")
        code = PT.run(found, args, trial=lambda argv: calls.append(argv) or 0, gate=lambda: gates.append(1) or "")
        self.assertEqual((code, len(gates), len(calls)), (0, 1, 2), "the gate once, then every book")
        first = calls[0]
        self.assertEqual(first[first.index("--financials-sheet") + 1], "北湖Financials")
        self.assertTrue(first[first.index("--financials-from") + 1].endswith("主表.xlsx"))
        self.assertIn("--skip-gate", first)
        self.assertEqual(len(first[first.index("--expect-sha") + 1]), 8)
        self.assertEqual([c[c.index("--max-cost") + 1] for c in calls], ["12.0", "12.0"])
        # one command: the free pre-flight before the paid books and what the verifier and the agent did with the drafts after them
        order = []
        with mock.patch.object(PT, "preflight_all", side_effect=lambda f: order.append("preflight") or ["PRE"]), \
                mock.patch.object(PT, "learn_all", side_effect=lambda f: order.append("learn") or ["LEARN"]):
            PT.run(found, SimpleNamespace(**dict(vars(args), preflight=True, then_learn=True)),
                   trial=lambda argv: order.append("trial") or 0, gate=lambda: "")
        self.assertEqual(order, ["preflight", "trial", "trial", "learn"])

        # --recheck: the newest paid trial of each pick (found by the workbook's sha), every arm's saved drafts, no model call
        out = tmp / "out"
        out.mkdir()
        pick = found[0]["pick"][0]
        (out / "trial_20260101_000000.json").write_text(json.dumps({"databook_sha256": pick["sha"] + "x" * 56, "scripted": False,
                                                                    "arms": {"checked": {}, "pro": {}}}), encoding="utf-8")
        (out / "trial_20250101_000000.json").write_text(json.dumps({"databook_sha256": pick["sha"], "scripted": False,
                                                                    "arms": {"flash": {}}}), encoding="utf-8")   # older: not read
        for arm in ("checked", "pro"):
            (out / f"trial_{arm}_20260101_000000.agent-session.json").write_text("{}", encoding="utf-8")
        seen = []

        def check(book_path, session):
            seen.append((Path(book_path).name, Path(session).name))
            return {"id": "s", "notice": "", "accounts": {}}
        lines = PT.recheck_all(found, out_dir=out, check=check)
        self.assertEqual(seen, [(pick["path"].name, "trial_checked_20260101_000000.agent-session.json"),
                                (pick["path"].name, "trial_pro_20260101_000000.agent-session.json")])
        self.assertIn("no paid trial of this workbook", "\n".join(lines), "the second portfolio has none")
        # --untried: the acceptance books are those no paid trial has run on
        again = PT.survey(str(tmp), untried=True, out_dir=out)
        self.assertEqual([[r["entity"] for r in g["pick"]] for g in again], [["南湖"], ["东湖"]])
        self.assertIn("tried before", "\n".join(PT.show(again)))

    def test_a_book_is_audited_before_a_paid_run_exactly_as_the_trial_will_read_it(self):
        import portfolio_trial as PT
        found = [{"portfolio": "I", "rollup": Path("roll.xlsx"), "pick": [
                     {"entity": "北湖", "path": Path("a.xlsx"), "sheet": "北湖Financials", "sha": "x"},
                     {"entity": "东湖", "path": Path("b.xlsx"), "sheet": None, "sha": "y"}]}]
        seen = []

        def load(args):
            seen.append((args.databook, args.financials_from, args.financials_sheet, args.entity, args.session))
            if args.databook == "b.xlsx":
                raise ValueError("no such sheet")
            return "session", {"workbook": args.databook}
        lines = PT.audit_all(found, load=load, audit=lambda session, params: [f"PERIOD AUDIT {params['workbook']}"],
                             gaps=lambda session: ["GAP PROBE 3 account(s) with something their evidence does not say; 2 of them ..."])
        self.assertEqual(seen, [("a.xlsx", "roll.xlsx", "北湖Financials", "", ""), ("b.xlsx", "", "", "", "")])
        self.assertEqual(lines[:4], ["===== 北湖 (Portfolio I)", "PERIOD AUDIT a.xlsx",
                                     "GAP PROBE 3 account(s) with something their evidence does not say; 2 of them ...", "===== 东湖 (Portfolio I)"])
        self.assertIn("could not be read: ValueError: no such sheet", lines[4], "one unreadable book does not stop the others")

    def test_the_months_the_audit_flags_are_looked_up_row_by_row_with_the_name_of_each_row(self):
        import portfolio_trial as PT
        import period_audit as PA
        from openpyxl import Workbook
        tmp = Path(tempfile.mkdtemp(prefix="where_"))
        wb = Workbook()
        ws = wb.active
        ws.title = "在建工程"
        ws.append(["项目", "2023年12月31日", "2024年12月31日"])
        ws.append(["甲工程", 100, 200])
        ws.append(["开工日期", "2021-12", "预计完工", "2022-12"])      # attributes of one project, not periods
        ws.append(["乙工程", 300, 400])
        wb.save(tmp / "w.xlsx")
        lines = PA.where_months(str(tmp / "w.xlsx"), "在建工程", ["2021-12", "2022-12"])
        self.assertEqual(lines[0], "WHERE 在建工程: 2021-12, 2022-12")
        self.assertEqual(len(lines), 2)
        self.assertIn("row    3 '开工日期'", lines[1])
        self.assertIn("B3='2021-12'", lines[1])
        self.assertIn("D3='2022-12'", lines[1])
        self.assertEqual(PA.where_months(str(tmp / "w.xlsx"), "没有", ["2021-12"])[-1], "  sheet not found")
        audit_lines = ["1 sheet(s) to check: 固定资产, 在建工程 (+3 more)", "    labels ['2023-12-31']",
                       "    months written 2+ times in header rows that no account uses: ['2021-12', '2022-12']",
                       "17 sheet(s) agree with their labels ['2023-12-31']: 其他应付款"]
        self.assertEqual(PT.flagged_months(audit_lines), [(["固定资产", "在建工程"], ["2021-12", "2022-12"])])
        self.assertEqual(PT.flagged_months(["sheets to check: 0 of 18"]), [])

    def test_the_scripted_writer_writes_the_latest_balance_it_is_shown(self):
        import entity_trial as E
        tmp = tempfile.mkdtemp(prefix="trial_w_")
        book = os.path.join(tmp, "wb.xlsx")
        write_book(book)
        source = session_on(book)
        source.load_params = {"workbook": book}
        work = W.WorkSession(source, model=E.ScriptedWriter("x"), model_name="m", budget=C.Budget(max_steps=8), prepare=True)
        turn = work.edit("撰写应收账款的段落", ACCOUNT, accept=True)
        self.assertTrue(turn.ok, turn.report)
        self.assertEqual(work.shared.calls, 1)


class AcceptanceAllowance(unittest.TestCase):
    """A cap declared on the paid acceptance command is ONE ceiling over the whole command. A review (2026-11-06) found the
    entity runs opened with fresh caps of their own: a declared 90 calls allowed 120 with the routing entity, 180 with all."""

    TOTAL = {"max_calls": 90, "max_tokens": 900_000, "max_cost": 9.0}

    @staticmethod
    def drain(total, runs, spend=lambda share: share):
        import agent_acceptance as A
        al, given = A.Allowance(total, runs), []
        for i in range(runs):
            share = al.next(f"run{i}")
            given.append(share)
            if share is not None:
                used = spend(share)
                al.charge({"calls": used["max_calls"] or 0, "charged_tokens": used["max_tokens"] or 0, "cost": used["max_cost"]})
        return al, given

    def test_runs_that_each_spend_their_whole_share_stay_within_the_total(self):
        for runs in (3, 4, 6):                      # the three task runs; + the routing entity; + every entity
            al, given = self.drain(self.TOTAL, runs)
            self.assertLessEqual(al.spent["max_calls"], 90, runs)
            self.assertLessEqual(al.spent["max_tokens"], 900_000, runs)
            self.assertLessEqual(al.spent["max_cost"], 9.0 + 1e-9, runs)
            self.assertTrue(all(g is not None for g in given), runs)

    def test_a_cap_below_the_number_of_runs_leaves_the_last_runs_unstarted(self):
        al, given = self.drain({"max_calls": 2, "max_tokens": None, "max_cost": None}, 3)
        self.assertEqual([g and g["max_calls"] for g in given], [1, 1, None])
        self.assertEqual(al.spent["max_calls"], 2)
        self.assertIn("used up", al.report()["runs"][-1]["not_started"])

    def test_token_and_cost_totals_run_out_like_calls(self):
        al, given = self.drain({"max_calls": None, "max_tokens": 1000, "max_cost": None}, 3, spend=lambda s: {**s, "max_tokens": 1000})
        self.assertEqual(given[1:], [None, None])
        al, given = self.drain({"max_calls": None, "max_tokens": None, "max_cost": 1.0}, 3, spend=lambda s: {**s, "max_cost": 1.0})
        self.assertEqual(given[1:], [None, None])

    def test_what_a_run_leaves_passes_to_the_runs_after_it(self):
        al, given = self.drain({"max_calls": 90, "max_tokens": None, "max_cost": None}, 4, spend=lambda s: {**s, "max_calls": 0})
        self.assertEqual([g["max_calls"] for g in given], [23, 30, 45, 90])

    def test_no_declared_cap_is_no_cap(self):
        al, given = self.drain({"max_calls": None, "max_tokens": None, "max_cost": None}, 6)
        self.assertTrue(all(g == {"max_calls": None, "max_tokens": None, "max_cost": None} for g in given))

    def test_the_paid_command_hands_out_caps_that_add_up_to_no_more_than_the_total(self):
        import agent_acceptance as A
        seen = []

        def spend_all(name, setup, databook, base_run, workdir, limits, **_):
            seen.append((name, limits))
            return {"books": {"calls": limits.max_calls, "charged_tokens": limits.max_tokens, "cost": None}}
        setups = {n: {"routing": "off", "primary": {"provider": "x"}} for n in A.CONFIGS}
        for entity_configs, runs in (("routing", 4), ("all", 6)):
            seen.clear()
            args = SimpleNamespace(databook="book.xlsx", base_run="run_x", i_accept_paid_calls=True, entity=True,
                                   entity_configs=entity_configs, max_calls=90, max_tokens=900_000, max_cost=0.0)
            with mock.patch.object(A, "_config", return_value={}), mock.patch.object(A, "preview_roles", return_value={}), \
                    mock.patch.object(A, "preflight", return_value=[]), mock.patch.object(A, "configurations", return_value=setups), \
                    mock.patch.object(A, "run_configuration", side_effect=spend_all), mock.patch.object(A, "run_entity", side_effect=spend_all), \
                    mock.patch.object(A, "_save", return_value=A.ROOT / "x.json"), mock.patch.object(A, "summary_text", return_value=""), \
                    mock.patch.object(A, "quality_dump", return_value={"path": "", "line": ""}), mock.patch("builtins.print"):
                self.assertEqual(A.cmd_paid(args), 0)
            self.assertEqual(len(seen), runs, entity_configs)
            self.assertLessEqual(sum(l.max_calls for _n, l in seen), 90, entity_configs)
            self.assertLessEqual(sum(l.max_tokens for _n, l in seen), 900_000, entity_configs)


class LengthFromFinishedReports(unittest.TestCase):
    """The writer's LENGTH follows what finished team reports wrote for the account (owner, 2026-11-09), not how much evidence
    there is; an account no report wrote keeps the evidence rule."""

    def test_a_listed_account_gets_the_reports_length_and_an_unlisted_one_the_evidence_rule(self):
        from fdd_utils.agent import lengths as L
        listed = next(iter(L.table()))
        self.assertEqual(C.length_target({"account": listed}), max(C.LENGTH_FLOOR, L.written_length(listed)))
        self.assertIn("as finished reports write this account", C.length_line({"account": listed}, "Chi"))
        unlisted = {"account": "没有报告写过的科目", "components": {"lines": []}}
        self.assertEqual(C.length_target(unlisted), 120)
        self.assertIn("LENGTH: at most about 120 Chinese characters", C.length_line(unlisted, "Chi"))

    def test_the_median_of_the_reports_and_a_floor_for_a_one_line_record(self):
        from fdd_utils.agent import lengths as L
        with mock.patch.object(L, "table", return_value={"甲": [100, 300, 200], "乙": [31]}):
            self.assertEqual(L.written_length("甲"), 200)
            self.assertEqual(C.length_target({"account": "乙"}), C.LENGTH_FLOOR)     # room for the latest balance and one point

    def test_the_table_is_built_from_a_finished_decks_text(self):
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import report_lengths
        dump = ("--- Slide 2 ---\n  [Text Placeholder 9]\n货币资金 – 截至2026年3月31日，货币资金余额为银行存款1.23亿元\n"
                "预付款项 – 截至2026年3月31日，预付款项无余额\n  [Text Placeholder 12]\n  资料来源：管理层报表\n")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "report-text.md"
            path.write_text(dump, encoding="utf-8")
            table = report_lengths.lengths([str(path), str(path)], [])
        self.assertEqual(table["预付款项"], [len("预付款项–截至2026年3月31日，预付款项无余额")] * 2)
        self.assertNotIn("应收账款", table)


if __name__ == "__main__":
    unittest.main(verbosity=2)
