"""Offline regression: Step 3 investigates the active workbook, never silently edits.

Run with .venv/bin/python ad-hoc/workbench/test_chat_lookup.py. Scripted chat,
actual temporary XLSX cells and (when present) a real databook; no provider.
"""
from __future__ import annotations

import contextlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook
from fdd_utils.agent import controller as C
from fdd_utils.agent import chat_lookup as L
from fdd_utils.agent import tools as T
from fdd_utils.agent.session import Candidate, claims_digest
from fdd_utils.ai import claims as cl
from fdd_utils.ui import review_flow as RF
from test_agent_controller import Policy, session_for, total_ref
from test_claims import build, P2


class ScriptedWorkbook(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = Path(self.tmp.name) / "chat.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "AR"
        ws["A1"] = "Receivables source"
        ws["A8"] = "甲公司"
        ws["C8"] = 1300000
        ws["B52"] = "The loan is secured by a pledge; management confirmation is pending."
        ws["A60"] = "End of the source tab"       # keep the requested row-52 context window in the fixture
        hidden = wb.create_sheet("Hidden")
        hidden.sheet_state = "hidden"
        hidden["A1"] = "guarantee secret not visible"
        wb.save(self.path)
        wb.close()
        self.source = session_for(build(notes=None), str(self.path))

    def test_lazy_script_must_receive_real_source_reads_before_accepting_a_gap(self):
        prompts = []
        def lazy(system, user, max_tokens):
            prompts.append(user)
            return {"content": json.dumps({"answer": {"claims": [], "unresolved": ["The loan explanation is not settled."]}})}
        run = C.AgentController(self.source, lazy).run("[应收账款] Investigate the loan explanation in the rejected sentence")
        self.assertEqual(run.stop_reason, C.STOP_ANSWERED, run.steps)
        self.assertGreaterEqual(len(prompts), 2)
        self.assertIn("AR!A1:AN30", prompts[0], "real cells read before the first answer")
        self.assertIn("secured by a pledge", prompts[-1], "source note below the initial block must actually be read")
        traces = run.report["source_reads"]
        self.assertTrue(any(t.get("location") == "AR!A50:AN56" for t in traces), traces)
        self.assertTrue(any(t.get("query") == "loan" and t.get("matches") == 1 for t in traces), traces)
        self.assertLessEqual(sum(t.get("tool") in ("read_source_block", "search_notes") for t in traces), L.MAX_LOOKUPS)
        self.assertEqual(self.source.candidates, {})
        self.assertEqual(self.source.exports, [])
        self.assertEqual(self.source.proposals, {})

    def test_specific_not_found_names_query_scope_and_hidden_sheet_limit(self):
        policy = Policy(lambda user, results: {"answer": {"claims": [], "unresolved": ["No guarantee note found."]}})
        run = C.AgentController(self.source, policy).run("[应收账款] Check the guarantee")
        shown = L.trace_text(run.report["source_reads"])
        self.assertIn("search_notes('guarantee'): 0", shown)
        self.assertIn("not found within the searched scope", shown)
        self.assertIn("hidden sheets skipped", shown)
        self.assertNotIn("secret", shown)
        self.assertIn("AR!A1:AN30", shown)

    def test_ask_cannot_validate_store_or_export_a_candidate(self):
        calls = []
        def malicious(system, user, max_tokens):
            calls.append(user)
            if len(calls) == 1:
                return {"content": json.dumps({"tool": "validate_candidate", "args": {"account": "应收账款", "claims": []}})}
            if len(calls) == 2:
                return {"content": json.dumps({"tool": "export_candidate", "args": {}})}
            return {"content": json.dumps({"answer": {"claims": [], "unresolved": ["No supported correction requested."]}})}
        run = C.AgentController(self.source, malicious).run("[应收账款] Check this sentence")
        self.assertEqual([s.get("error") for s in run.steps if s.get("tool")], ["CHAT_READ_ONLY", "CHAT_READ_ONLY"])
        self.assertEqual(self.source.candidates, {})
        self.assertEqual(self.source.exports, [])

    def test_uncited_descriptive_fact_and_unresolved_assertion_are_not_answers(self):
        for payload in ({"claims": [{"account": "应收账款", "kind": "descriptive", "text": "The balance is guaranteed.", "cites": [], "periods": []}], "unresolved": []},
                        {"claims": [], "unresolved": ["The balance is guaranteed."]}):
            with self.subTest(payload=payload):
                run = C.AgentController(self.source, Policy(lambda user, results: {"answer": payload}), budget=C.Budget(max_rejections=1)).run("[应收账款] Check the guarantee")
                self.assertEqual(run.stop_reason, C.STOP_REJECTED)
                self.assertIsNone(run.answer)
                self.assertIn("CHAT_UNSUPPORTED", run.steps[-1]["feedback"])

    def test_rejected_answer_report_preserves_exact_sentence_finding_and_reference(self):
        ref = total_ref(cl.evidence_view(self.source.contracts["应收账款"]), P2)
        sentence = "2025年12月31日应收账款余额130.0亿元。"
        model = Policy(lambda user, results: {"answer": {"claims": [{"account": "应收账款", "kind": "amount", "text": sentence,
                                                                     "periods": [P2], "cites": [ref]}], "unresolved": []}})
        run = C.AgentController(self.source, model, budget=C.Budget(max_rejections=1)).run("[应收账款] Check the sentence")
        self.assertEqual(run.stop_reason, C.STOP_REJECTED)
        detail = run.report["rejected_sentences"][0]
        self.assertEqual(detail["text"], sentence)
        text = L.rejection_text(detail)
        self.assertIn("UNIT_ERROR", text)
        self.assertIn(ref, text)
        self.assertIn("What to check:", text)
        self.assertIn("AR!row", text)

    def test_raw_block_never_becomes_a_citable_financial_fact(self):
        seen = set()
        ctl = C.AgentController(self.source, Policy(lambda user, results: {}))
        result = T.call_tool(self.source, "read_source_block", {"account": "应收账款"})
        ctl._absorb("read_source_block", {"account": "应收账款"}, result)
        self.assertEqual(ctl.seen_refs, seen)
        accepted, _why, _answer = ctl._gate_answer({"claims": [{"account": "应收账款", "kind": "amount", "text": "余额130.0万元",
                                                                "periods": [P2], "cites": ["AR!C8"]}], "unresolved": []})
        self.assertFalse(accepted)
        self.assertEqual(ctl._gate_codes, ["UNSEEN_REF"])


class ChatRouting(unittest.TestCase):
    def work(self):
        turn = SimpleNamespace(text="Looked in workbook", unresolved=[], question="", report={}, ok=True, stop_reason="")
        return SimpleNamespace(ask=mock.Mock(return_value=turn), edit=mock.Mock(), source=SimpleNamespace(candidates={}, contracts={}))

    def work_with_reading(self, found_by="agent"):
        work = self.work()
        work.source.proposals = {"AR": {"layout": {"item_col": "C", "category_col": "B", "block_headings": False}, "found_by": found_by}}
        return work

    def test_a_yes_is_read_by_the_model_like_any_other_message_and_applies_the_reading_that_waits(self):
        """2026-12-09, the owner: no list of words decides what a person means, a yes included (a review: is_yes and a pattern for the agent's offer stood
        in front of the model)."""
        work = self.work_with_reading()
        seen = {}

        def reads(work_, key, text, context, waiting=""):
            seen.update(text=text, waiting=waiting)
            return {"intent": "apply"}
        with mock.patch.object(RF, "_context_for", return_value=""), mock.patch.object(RF, "_read_intent", side_effect=reads):
            answer, failed = RF._reply(work, "AR", "好的，就照你說的", {})
        self.assertEqual((answer, failed), (RF.APPLY_READING, False))
        self.assertIn("C", seen["waiting"], "the model is told which reading waits")
        work.ask.assert_not_called()
        work.edit.assert_not_called()

    def test_the_same_yes_after_an_offer_to_investigate_is_a_question_and_a_page_reading_never_waits_in_the_chat(self):
        work = self.work_with_reading()
        with mock.patch.object(RF, "_context_for", return_value=""), mock.patch.object(
                RF, "_read_intent", return_value={"intent": "question", "instruction": "Investigate the source tab now, read-only"}):
            RF._reply(work, "AR", "ok", {})
        work.ask.assert_called_once()
        self.assertIn("Investigate the source tab", work.ask.call_args.args[0])
        self.assertEqual(RF._reading_waiting(work, "AR"), RF.reading_text(work.source.proposals["AR"]["layout"]))
        page = self.work_with_reading(found_by=RF.FOUND_BY_THE_PAGE)
        self.assertEqual(RF._reading_waiting(page, "AR"), "", "a reading the page found is a card on the tab: a yes in the chat does not take it")
        self.assertEqual(RF._reading_waiting(work, "AP"), "")

    def test_apply_is_an_answer_only_when_a_reading_waits(self):
        work = self.work()
        reply = {"choices": [{"message": {"content": '{"intent": "apply"}'}}], "content": '{"intent": "apply"}'}
        router = SimpleNamespace(roles=("primary",), call_as=mock.Mock(return_value=reply))
        work._router = lambda: router
        work.source.candidates = {}
        self.assertIsNone(RF._read_intent(work, "AR", "yes", "", ""), "nothing waits: apply is not an answer")
        self.assertEqual(RF._read_intent(work, "AR", "yes", "", "item C")["intent"], "apply")
        self.assertIn("A READING IS WAITING", router.call_as.call_args.args[2])

    def test_the_model_says_whether_a_question_is_about_a_refused_sentence_not_a_list_of_words(self):
        sentence = "The exact refused sentence."
        for flag, shown in ((True, True), (False, False)):
            with self.subTest(rejected=flag):
                work = self.work()
                work.source.candidates["AR"] = SimpleNamespace(claims=[{"account": "AR", "text": sentence, "cites": ["F1"]}],
                                                                outcome={"verdicts": [{"account": "AR", "text": sentence, "verdict": "failed",
                                                                                      "findings": [{"code": "CAUSE_UNSUPPORTED", "message": "No note", "severity": "failed"}]}]})
                with mock.patch.object(RF, "_context_for", return_value=""), mock.patch.object(
                        RF, "_read_intent", return_value={"intent": "question", "instruction": "what is the balance", "rejected": flag}):
                    answer, _ = RF._reply(work, "AR", "what is the balance of the sentence", {})
                self.assertEqual("CAUSE_UNSUPPORTED" in answer, shown)

    def test_when_the_intent_could_not_be_read_nothing_is_written_or_answered_on_a_guess(self):
        """2026-12-09, the owner: no fallback to a list of words, the model controls it. The person is asked to say it again."""
        for text in ("Check the rejected sentence and explain its source", "rewrite the second sentence", "请修改被拒句，使其符合净值口径"):
            with self.subTest(text=text):
                work = self.work()
                with mock.patch.object(RF, "_context_for", return_value=""), mock.patch.object(RF, "_read_intent", return_value=None):
                    answer, failed = RF._reply(work, "AR", text, {})
                self.assertTrue(failed)
                self.assertIn("say it again", answer)
                work.ask.assert_not_called()
                work.edit.assert_not_called()

    def test_the_model_that_read_the_intent_decides_between_a_question_and_an_edit_not_a_list_of_words(self):
        """2026-12-09, the owner: the company's run asked 请修改被拒句…使其符合净值口径 and got a reading back; a second gate of phrases stood behind the model
        that reads what the person means. Both ways: the words do not turn a model's edit into a question, nor a model's question into an edit."""
        for said, writes in (({"intent": "edit", "instruction": "改成净值口径"}, True), ({"intent": "question"}, False)):
            with self.subTest(intent=said["intent"]):
                work = self.work()
                with mock.patch.object(RF, "_context_for", return_value=""), mock.patch.object(RF, "_read_intent", return_value=said), \
                        mock.patch.object(RF, "_write_beside", return_value=("draft", False)) as write:
                    RF._reply(work, "AR", "请修改被拒句，使其符合净值口径", {})
                self.assertEqual(write.called, writes)
                self.assertEqual(work.ask.called, not writes)

    def test_explicit_rewrite_still_uses_the_existing_write_beside_path(self):
        work = self.work()
        with mock.patch.object(RF, "_context_for", return_value=""), mock.patch.object(RF, "_read_intent", return_value={"intent": "edit", "instruction": "rewrite the second sentence"}), \
                mock.patch.object(RF, "_write_beside", return_value=("draft", False)) as write:
            RF._reply(work, "AR", "rewrite the second sentence", {})
        write.assert_called_once()
        work.ask.assert_not_called()

    def test_context_and_user_diagnostic_do_not_truncate_the_rejected_sentence(self):
        sentence = "Exact rejected sentence " + "with important source meaning " * 12 + "at the very end."
        candidate = SimpleNamespace(claims=[{"account": "AR", "text": sentence, "cites": ["F1"]}],
                                    outcome={"verdicts": [{"account": "AR", "text": sentence, "verdict": "failed",
                                                          "findings": [{"code": "UNIT_ERROR", "message": "Check the source unit", "severity": "failed"}]}]})
        work = SimpleNamespace(source=SimpleNamespace(candidates={"AR": candidate}, contracts={}), config={})
        state = {RF.THREAD: []}
        with mock.patch.object(RF, "_split_findings", return_value=({}, [])), mock.patch.object(RF, "_decision", return_value={}), mock.patch.object(RF, "_explore_on", return_value=False):
            context = RF._context_for(work, "AR", state)
        self.assertIn(sentence, context)
        self.assertIn(sentence, RF._check_message(candidate, []))
        self.assertIn("F1", context)
        self.assertIn("What to check", context)

    def test_chat_itself_shows_the_original_rejected_sentence_even_if_model_omits_it(self):
        sentence = "The exact rejected sentence with its final qualification."
        work = self.work()
        work.source.candidates["AR"] = SimpleNamespace(claims=[{"account": "AR", "text": sentence, "cites": ["F1"]}],
                                                        outcome={"verdicts": [{"account": "AR", "text": sentence, "verdict": "failed",
                                                                              "findings": [{"code": "CAUSE_UNSUPPORTED", "message": "No source note supports this explanation", "severity": "failed"}]}]})
        with mock.patch.object(RF, "_context_for", return_value=""), mock.patch.object(RF, "_read_intent", return_value={"intent": "question", "instruction": "why was this sentence rejected", "rejected": True}):
            answer, failed = RF._reply(work, "AR", "why was this sentence rejected", {})
        self.assertFalse(failed)
        self.assertIn(sentence, answer)
        self.assertIn("CAUSE_UNSUPPORTED", answer)
        self.assertIn("References: F1", answer)
        self.assertIn("What to check", answer)
        work.edit.assert_not_called()


class RealDatabook(unittest.TestCase):
    def test_active_real_source_is_read_with_a_scripted_chat_and_no_provider(self):
        path = ROOT / "real-book-a.databook.xlsx"
        if not path.exists():
            self.skipTest("actual real-book-a workbook unavailable")
        from fdd_utils.agent import book as B
        def answer(user, results):
            return {"answer": {"claims": [], "unresolved": ["The collateral explanation still needs a source note."]}}
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            work = B.open_book(str(path), config={}, model=Policy(answer), language="Eng")
        key = next((a for a in work.source.contracts if "借款" in a or "loan" in a.lower()), next(iter(work.source.contracts)))
        turn = work.ask(f"[{key}] Investigate the collateral explanation")
        self.assertTrue(turn.ok, turn.report)
        self.assertTrue(turn.report.get("source_reads"), turn.report)
        self.assertTrue(any(t.get("location") for t in turn.report["source_reads"]), turn.report)
        self.assertEqual(work.source.candidates, {})
        print("REAL_CHAT " + json.dumps({"account": key, "stop": turn.stop_reason,
                                          "reads": [{k: t[k] for k in ("tool", "location", "query", "matches") if k in t} for t in turn.report["source_reads"]]}, ensure_ascii=False))


if __name__ == "__main__":
    unittest.main(verbosity=2)
