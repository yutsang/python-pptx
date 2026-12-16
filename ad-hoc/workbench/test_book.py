"""The whole-databook run (fdd_utils/agent/book.py) and what the app files from it. Zero tokens: the writer is scripted, the workbook a tiny file.

    python ad-hoc/workbench/test_book.py

What this proves: every account in scope is written, the ones the verifier accepts are finished and the one it refuses is carried with
its sentence marked, the runaway guard is the per-account one, the session says it wrote the whole book (so it exports its drafts), an
account can be written again with the person's guidance, and the state the app reads is filed. What it cannot show is how a model writes
or how the page looks; the scripted run through a real workbook is baseline_snapshot.py's.
"""
from __future__ import annotations

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

from fdd_utils.agent import book as B  # noqa: E402
from fdd_utils.agent import controller as C  # noqa: E402
from fdd_utils.agent import flag as F  # noqa: E402
from fdd_utils.agent import routing as R  # noqa: E402
from fdd_utils.agent import workspace as W  # noqa: E402
from test_agent_workflow import GOOD, OTHER, Writer, amount_claim, writer_view  # noqa: E402
from test_claims import build as build_contract  # noqa: E402
from test_workspace import ACCOUNT, P1, P2, PLAIN_AGENT, session_on, write_book  # noqa: E402


def two_account_work(fn, config=None):
    tmp = tempfile.mkdtemp(prefix="book_")
    book = os.path.join(tmp, "wb.xlsx")
    write_book(book)
    source = session_on(book)
    source.load_params = {"workbook": book}
    other = build_contract(account=OTHER)
    other.binding = source.binding.to_dict()
    source.contracts[OTHER] = other
    return W.WorkSession(source, model=Writer(fn), model_name="m", policy=R.Policy(mode="single"), budget=C.Budget(max_steps=8),
                         prepare=True, config=config or {"agent": dict(PLAIN_AGENT)})


def finishes_one_account(system, user, n):
    """The right balance for ACCOUNT. For OTHER the right balance and a wrong movement, which the verifier refuses however often it is
    asked to repair it (so OTHER ends as a draft with one verified sentence and one marked)."""
    view = writer_view(user)
    claim = amount_claim(view, P2, GOOD)
    if view["account"] == ACCOUNT:
        return {"draft": {"claims": [claim], "unresolved": []}} if "REJECTED" not in user else {"fix": [{"index": 0, "claim": claim}]}
    move = next(d["ref"] for d in view["derived"] if d["kind"] == "movement")
    wrong = {"kind": "movement", "periods": [P1, P2], "cites": [move], "text": "较2024年12月31日增加99.0万元"}
    if "REJECTED" in user:
        return {"fix": [{"index": 1, "claim": wrong}], "add": []}
    return {"draft": {"claims": [claim, wrong], "unresolved": []}}


class Preflight(unittest.TestCase):
    """Said before anything is spent: which model, the ceilings, what they allow at its price; one tiny call only when asked."""

    def work(self, fn=None):
        return two_account_work(fn or finishes_one_account)

    def test_without_a_ping_no_call_is_made_and_the_model_the_ceilings_and_the_accounts_are_said(self):
        work = self.work()
        lines, ok = B.preflight(work, [ACCOUNT, OTHER])
        text = "\n".join(lines)
        self.assertTrue(ok)
        self.assertEqual(work.model_calls, 0)
        self.assertIn(ACCOUNT, text)
        self.assertIn("model  m on", text)
        self.assertIn(f"model calls <= {B.book_cap({'agent': {}}, 2)}", text)
        self.assertIn("price  none written in config.yml", text)
        self.assertIn("nothing was written", text)

    def test_the_worst_case_at_the_models_price_is_computed_from_the_ceiling(self):
        work = self.work()
        spec = R.RoleSpec(R.ROLE_PRIMARY, lambda s, u, n: {}, provider="dashscope", model="flash", price=(1.0, 2.0))

        class Router:
            roles = {R.ROLE_PRIMARY: spec}
        work._router = lambda: Router()
        lines, ok = B.preflight(work, [ACCOUNT, OTHER], max_tokens=1_000_000)
        text = "\n".join(lines)
        self.assertIn("flash on dashscope", text)
        self.assertIn("1 in / 2 out yuan per million tokens", text)
        self.assertIn("at most 2.00 yuan", text, "1,000,000 tokens at the dearer of the two prices")

    def test_a_ping_is_one_small_call_and_says_what_answered(self):
        calls = []

        def answers(system, user, n):
            calls.append((system, user, n))
            return {"content": "OK", "prompt_tokens": 12, "completion_tokens": 1, "model_reported": "flash-0731"}
        work = two_account_work(finishes_one_account)
        spec = R.RoleSpec(R.ROLE_PRIMARY, answers, provider="dashscope", model="flash")

        class Router:
            roles = {R.ROLE_PRIMARY: spec}
        work._router = lambda: Router()
        lines, ok = B.preflight(work, [ACCOUNT], ping=True)
        self.assertTrue(ok)
        self.assertEqual(len(calls), 1)
        self.assertLessEqual(calls[0][2], 64)
        self.assertIn("flash-0731", "\n".join(lines))

    def test_a_failed_or_empty_ping_and_a_model_that_cannot_be_built_are_problems_not_exceptions(self):
        def boom(system, user, n):
            raise ConnectionError("gateway refused")

        def empty(system, user, n):
            return {"content": ""}
        for call, needle in ((boom, "PING FAILED  ConnectionError: gateway refused"), (empty, "PROBLEM the reply is empty")):
            work = two_account_work(finishes_one_account)
            spec = R.RoleSpec(R.ROLE_PRIMARY, call, provider="dashscope", model="flash")

            class Router:
                roles = {R.ROLE_PRIMARY: spec}
            work._router = lambda: Router()
            lines, ok = B.preflight(work, [ACCOUNT], ping=True)
            self.assertFalse(ok)
            self.assertIn(needle, "\n".join(lines))
        work = two_account_work(finishes_one_account)

        def cannot():
            raise ValueError("the primary model asks for provider 'x', which is not configured here")
        work._router = cannot
        lines, ok = B.preflight(work, [ACCOUNT])
        self.assertFalse(ok)
        self.assertIn("PROBLEM the model cannot be built: ValueError", "\n".join(lines))


class CommandLineDefault(unittest.TestCase):
    """`fdd_agent.py book` writes with the model the app starts on, not with `local` whatever the dropdown says."""

    def choice(self, yaml_text, **named):
        import argparse
        import fdd_agent
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "config.yml"
            path.write_text(yaml_text, encoding="utf-8")
            with mock.patch("fdd_utils.ai.get_default_config_path", return_value=str(path)):
                return fdd_agent._default_choice(argparse.Namespace(**{"model": None, "model_name": None, **named}))

    CONFIG = ("default:\n  ai_provider: dashscope\n  model: flash-id\n"
              "dashscope:\n  api_base: x\n  api_key: y\n  chat_model: other-id\n  available_models:\n"
              "    - {id: other-id, label: Other, kind: chat}\n    - {id: flash-id, label: Flash, kind: chat}\n")

    def test_no_flags_means_the_apps_default_model(self):
        self.assertEqual(self.choice(self.CONFIG), ("dashscope", "flash-id"))

    def test_a_named_provider_or_model_wins(self):
        self.assertEqual(self.choice(self.CONFIG, model="local"), ("local", None))
        self.assertEqual(self.choice(self.CONFIG, model_name="other-id"), ("dashscope", "other-id"))

    def test_with_no_readable_config_it_is_local_as_it_always_was(self):
        with mock.patch("fdd_utils.ai.get_default_config_path", return_value="/nonexistent/config.yml"):
            import argparse
            import fdd_agent
            self.assertEqual(fdd_agent._default_choice(argparse.Namespace(model=None, model_name=None)), ("local", None))


class RunBook(unittest.TestCase):
    def test_every_account_in_scope_is_written_the_refused_one_is_carried_marked_and_the_session_says_it_wrote_the_book(self):
        work = two_account_work(finishes_one_account)
        seen = []
        result = B.run_book(work, on_account=lambda key, turn: seen.append(key), overview=False, deck=False, issues_dir=None)
        self.assertEqual(sorted(seen), sorted([ACCOUNT, OTHER]))
        self.assertEqual(result.finished, [ACCOUNT])
        self.assertEqual(result.marked, [OTHER], "the draft the gate refused is still in the deck, its wrong sentence marked")
        self.assertIn(ACCOUNT, result.ai_results)
        self.assertIn(OTHER, result.ai_results)
        reviews = result.ai_results[OTHER]["agent_4_validation"]["clause_reviews"]
        self.assertTrue(any(r["category"] == "hallucination" and not r["supported"] for r in reviews), reviews)
        self.assertTrue(work.deck.get("whole_book"), "an export of this session is a first generation without being told")
        self.assertEqual(result.stopped, "")
        lines = result.summary_lines("wb.xlsx")
        self.assertIn("accounts in scope 2   finished 1", lines[1])
        self.assertIn("drafts carried with marked sentences 1", lines[1])
        self.assertTrue(any(l.strip().startswith("primary: m on") and "calls" in l for l in lines), "the model that wrote is named in the summary")
        self.assertTrue(any(l.strip().startswith(f"{OTHER}: a draft carried with marked sentences") for l in lines), lines)

    def test_the_layout_pass_runs_before_the_paragraphs_only_with_autoapply_wide(self):
        from fdd_utils.agent import layout_pass as LP
        seen = []
        for wide in (False, True):
            work = two_account_work(finishes_one_account, config={"agent": {"autoapply_wide": wide}})
            order = []
            with mock.patch.object(LP, "run", side_effect=lambda w, keys: order.append("layout") or {k: {"applied": True, "by": "python"} for k in keys}), \
                    mock.patch.object(type(work), "draft_entity", side_effect=lambda keys, **kw: order.append("write") or {"rows": []}):
                result = B.run_book(work, overview=False, deck=False, issues_dir=None)
            seen.append((order, sorted(result.layout_pass)))
        self.assertEqual(seen[0], (["write"], []), "off: nothing runs and nothing is recorded")
        self.assertEqual(seen[1][0], ["layout", "write"], "on: the reading comes before the first paragraph")
        self.assertEqual(len(seen[1][1]), 2)

    def test_a_deck_that_needs_review_says_why_even_when_informational_findings_come_first(self):
        work = two_account_work(finishes_one_account)
        findings = [{"code": "SELECTION_UNCHECKED_HISTORY", "severity": "info", "account": f"A{i}", "message": "history not checked"} for i in range(12)]
        findings += [{"code": "SOURCE_GAP", "severity": "review", "account": "X", "message": "the workbook does not give: ageing"},
                     {"code": "TOTAL", "severity": "blocked", "account": "Y", "message": "a total does not tie"}]
        result = B.BookResult(work=work, accounts=[ACCOUNT, OTHER],
                              export={"data": {"path": "d.pptx", "delivery": {"status": "blocked", "findings": findings}}})
        lines = result.summary_lines("wb.xlsx")
        blocked = next(i for i, l in enumerate(lines) if "[blocked] Y" in l)
        review = next(i for i, l in enumerate(lines) if "[review] X" in l)
        self.assertLess(blocked, review, "what blocks comes before what only needs a look")
        self.assertFalse(any("history not checked" in l for l in lines), "informational findings do not decide the status")

    def test_the_summary_names_why_an_account_was_not_drafted(self):
        work = two_account_work(finishes_one_account)
        result = B.run_book(work, overview=False, deck=False, issues_dir=None, max_calls=1)
        lines = "\n".join(result.summary_lines("wb.xlsx"))
        self.assertIn("not drafted (budget_session", lines)

    def test_the_guard_on_model_calls_is_per_account_not_the_ask_and_edit_cap(self):
        self.assertEqual(B.book_cap({}, 10), 40 * 12)
        self.assertEqual(B.book_cap({"agent": {"max_calls_per_account": 5}}, 10), 60)
        self.assertIsNone(B.book_cap({"agent": {"max_calls_per_account": 0}}, 10))
        self.assertEqual(F.max_calls_per_account({"agent": {"max_model_calls": 60}}), 40, "max_model_calls is for one ask or edit session")
        work = two_account_work(finishes_one_account, config={"agent": {"max_model_calls": 60, "max_calls_per_account": 7}})
        B.run_book(work, overview=False, deck=False, issues_dir=None)
        self.assertEqual(work.max_model_calls, 7 * (2 + 2), "a book of two accounts: the per-account guard, not the 60 of an ask session")
        explicit = two_account_work(finishes_one_account)
        B.run_book(explicit, overview=False, deck=False, issues_dir=None, max_calls=3)
        self.assertEqual(explicit.max_model_calls, 3)

    def test_a_book_is_held_to_the_per_account_token_guard_not_the_session_cap_of_an_ask(self):
        self.assertEqual(B.book_token_cap({}, 10), 120_000 * 12)
        self.assertEqual(B.book_token_cap({"agent": {"max_tokens_per_account": 5000}}, 10), 60_000)
        self.assertIsNone(B.book_token_cap({"agent": {"max_tokens_per_account": 0}}, 10))
        work = two_account_work(finishes_one_account, config={"agent": {"max_session_tokens": 400_000, "max_tokens_per_account": 7000}})
        work.shared.limits.max_tokens = 400_000                       # what agent_limits reads from max_session_tokens
        B.run_book(work, overview=False, deck=False, issues_dir=None)
        self.assertEqual(work.shared.limits.max_tokens, 7000 * 4, "the session cap of 400,000 is replaced for a book")
        explicit = two_account_work(finishes_one_account)
        B.run_book(explicit, overview=False, deck=False, issues_dir=None, max_tokens=1234)
        self.assertEqual(explicit.shared.limits.max_tokens, 1234)

    def test_the_run_stops_and_says_so_when_the_cap_is_reached_and_nothing_is_raised(self):
        work = two_account_work(finishes_one_account)
        result = B.run_book(work, overview=False, deck=False, issues_dir=None, max_calls=1)
        self.assertTrue(result.stopped, "a cap that stopped the run is in the result")
        self.assertLess(len(result.finished), 2)

    def test_an_account_can_be_written_again_with_the_persons_guidance(self):
        work = two_account_work(finishes_one_account)
        B.run_book(work, overview=False, deck=False, issues_dir=None)
        sent = []

        def again(system, user, n):
            sent.append(user)
            return finishes_one_account(system, user, n)
        work.model = Writer(again)
        result = B.redraft(work, ACCOUNT, "请突出余额与上年末的差异")
        self.assertTrue(any("请突出余额与上年末的差异" in u for u in work.model.users), "the guidance reaches the writer")
        self.assertIn("agent_4_validation", result)
        self.assertEqual(result["agent_4_validation"]["clause_reviews"][0]["supported"], True)

    def test_a_persons_remarks_on_an_account_reach_that_accounts_writer_and_only_that_one(self):
        work = two_account_work(finishes_one_account)
        B.run_book(work, overview=False, deck=False, issues_dir=None, guidance={ACCOUNT: "请说明租金回款的节奏", OTHER: "  "})
        users = work.model.users
        mine = [u for u in users if "EVIDENCE for 应收账款" in u]
        other = [u for u in users if f"EVIDENCE for {OTHER}" in u]
        self.assertTrue(mine and all("请说明租金回款的节奏" in u for u in mine))
        self.assertTrue(other and all("补充要求" not in u for u in other), "blank remarks add nothing")
        self.assertIn("补充要求", B.request_for(ACCOUNT, "x"))
        self.assertEqual(B.request_for(ACCOUNT, ""), f"根据工作簿中的证据，撰写{ACCOUNT}的报告段落")

    def test_the_refused_account_is_kept_as_a_case_and_nothing_else_is_written_to_disk_without_a_folder(self):
        work = two_account_work(finishes_one_account)
        with tempfile.TemporaryDirectory() as folder:
            result = B.run_book(work, overview=False, deck=False, issues_dir=folder)
            kept = list(Path(folder).rglob("*.json"))
        self.assertEqual(result.issue_cases, 1)
        self.assertEqual(len(kept), 1)


class WrittenSideBySide(unittest.TestCase):
    """agent.parallel (2026-12-12): the accounts of a book written several at a time have the results of one after another, and the caps hold with calls in
    flight. The real-book comparison is skipped without a databook in the repo folder."""

    @staticmethod
    def slow(fn, pause=0.05):
        import threading
        import time
        seen = {"now": 0, "max": 0, "lock": threading.Lock()}

        def wrapped(system, user, n):
            with seen["lock"]:
                seen["now"] += 1
                seen["max"] = max(seen["max"], seen["now"])
            time.sleep(pause)
            try:
                return fn(system, user, n)
            finally:
                with seen["lock"]:
                    seen["now"] -= 1
        return wrapped, seen

    @staticmethod
    def shape(work, done):
        return ([(r["account"], r["ok"], r["stop_reason"], r.get("turn")) for r in done["rows"]],
                # the claims without `source_version`: each fixture is its own temporary workbook and the version follows the file
                {k: (json.dumps([{x: y for x, y in cl.items() if x != "source_version"} for cl in c.claims], ensure_ascii=False, sort_keys=True),
                     c.accepted, c.validated, c.turn) for k, c in sorted(work.source.candidates.items())},
                [(t.n, t.ok, t.text, [c.get("text") for c in t.claims]) for t in work.turns],
                sorted(work.source.draft_failures))

    def test_two_at_a_time_is_the_same_book_as_one_after_another(self):
        results = []
        for workers in (1, 2):
            fn, seen = self.slow(finishes_one_account)
            work = two_account_work(fn, config={"agent": {"parallel": workers}})
            order = []
            done = work.draft_entity([ACCOUNT, OTHER], on_account=lambda key, turn: order.append((key, turn.n)))
            results.append((self.shape(work, done), order, seen["max"], work.shared.calls))
        serial, parallel = results
        self.assertEqual(serial[2], 1)
        self.assertEqual(parallel[2], 2, "the two accounts were really in the model at the same time")
        self.assertEqual(parallel[0], serial[0])
        self.assertEqual(parallel[1], serial[1], "on_account is called in the order of the accounts, from the caller's thread")
        self.assertEqual(parallel[3], serial[3], "the same number of model calls")
        turns = parallel[0][2]
        self.assertEqual([t[0] for t in turns], [1, 2])

    def test_each_turn_keeps_its_own_call_records_when_two_run_together(self):
        fn, _ = self.slow(finishes_one_account)
        work = two_account_work(fn, config={"agent": {"parallel": 2}})
        work.draft_entity([ACCOUNT, OTHER])
        for turn in work.turns:
            records = turn.usage["call_records"]
            self.assertTrue(records, turn.n)
            self.assertEqual({r["turn"] for r in records}, {turn.n})
        self.assertEqual(sorted(r.n for r in work.shared.records), list(range(1, work.shared.calls + 1)), "a call's number is its place in the books")

    def test_a_call_cap_holds_when_two_calls_reach_it_together(self):
        fn, seen = self.slow(finishes_one_account, pause=0.2)
        work = two_account_work(fn, config={"agent": {"parallel": 2}})
        work.max_model_calls = 1
        done = work.draft_entity([ACCOUNT, OTHER])
        self.assertEqual(work.shared.calls, 1, "one call was allowed: the second was held at the gate, not sent")
        # which account wins the one call is a race (OTHER needs a repair call and stops on the cap too when it wins): the cap is what must hold
        self.assertGreaterEqual(sum(1 for r in done["rows"] if r["stop_reason"] == "budget_session"), 1, done["rows"])
        self.assertEqual(work.shared._inflight, 0, "nothing is left reserved")
        self.assertEqual(work.shared._reserved_tokens, 0)

    def test_an_account_that_breaks_is_recorded_and_the_other_is_written(self):
        def fn(system, user, n):
            if writer_view(user)["account"] == OTHER:
                raise KeyError("evidence of this account")
            return finishes_one_account(system, user, n)
        outcomes = []
        for workers in (1, 2):
            work = two_account_work(fn, config={"agent": {"parallel": workers}})
            done = work.draft_entity([ACCOUNT, OTHER])
            outcomes.append(([(r["account"], r["ok"], r["stop_reason"]) for r in done["rows"]], done["ok"], done["not_finished"]))
        self.assertEqual(outcomes[0], outcomes[1])
        self.assertEqual(outcomes[1][1], [ACCOUNT])

    def test_the_run_of_a_book_asks_for_one_account_at_a_time_unless_told_otherwise(self):
        self.assertEqual(F.parallel({}), 1)
        self.assertEqual(F.parallel({"agent": {"parallel": 4}}), 4)
        self.assertEqual(F.parallel({"agent": {"parallel": 99}}), 8)
        self.assertEqual(F.parallel({"agent": {"parallel": 0}}), 1)

    def test_a_real_book_written_two_at_a_time_is_the_book_written_one_at_a_time(self):
        import glob
        books = sorted(p for p in glob.glob(str(HERE.parents[1] / "databook.xlsx")))
        if not books:
            self.skipTest("no databook.xlsx in the repo folder")
        import contextlib
        import io
        import entity_trial
        shapes = []
        for workers in (1, 4):
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                work = B.open_book(books[0], model=entity_trial.ScriptedWriter("flash"), model_name="scripted-flash", config={"agent": {"parallel": workers}})
                done = work.draft_entity()
            digests = {k: c.claims_digest for k, c in sorted(work.source.candidates.items())}
            shapes.append(([(r["account"], r["ok"], r["stop_reason"]) for r in done["rows"]], digests, [(t.n, t.text) for t in work.turns]))
        self.assertGreater(len(shapes[0][0]), 3)
        self.assertEqual(shapes[1], shapes[0])


class WhatWentWrong(unittest.TestCase):
    def test_a_provider_that_is_not_configured_is_named_not_just_counted(self):
        def refuses(system, user, n):
            raise ValueError("the primary model asks for provider 'dashscope', which is not configured here")
        work = two_account_work(refuses)
        result = B.run_book(work, overview=False, deck=False, issues_dir=None)
        self.assertEqual(result.finished, [])
        self.assertIn("not configured here", result.first_error)
        self.assertTrue(any("NO ACCOUNT WAS WRITTEN." in line and "not configured here" in line for line in result.summary_lines("x")))


    def test_a_model_that_answered_but_was_never_accepted_is_not_called_unreachable(self):
        def wrong_only(system, user, n):
            view = writer_view(user)
            move = next(d["ref"] for d in view["derived"] if d["kind"] == "movement")
            wrong = {"kind": "movement", "periods": [P1, P2], "cites": [move], "text": "较2024年12月31日增加99.0万元"}
            return {"fix": [{"index": 0, "claim": wrong}], "add": []} if "REJECTED" in user else {"draft": {"claims": [wrong], "unresolved": []}}
        work = two_account_work(wrong_only)
        result = B.run_book(work, overview=False, deck=False, issues_dir=None)
        self.assertEqual((result.finished, result.marked), ([], []))
        self.assertEqual(result.first_error, "")
        self.assertIn("the model answered", result.why_no_text)
        self.assertNotIn("not configured", result.why_no_text)


class CommandLine(unittest.TestCase):
    def test_fdd_agent_book_runs_the_same_book_and_prints_its_summary(self):
        import contextlib
        import io
        import fdd_agent
        work = two_account_work(finishes_one_account)
        out = io.StringIO()
        with mock.patch.object(B, "open_book", return_value=work) as opened, contextlib.redirect_stdout(out):
            code = fdd_agent.main(["book", "wb.xlsx", "--model", "dashscope", "--model-name", "m", "--no-deck", "--max-calls", "50", "--max-tokens", "90000"])
        text = out.getvalue()
        self.assertEqual(opened.call_args.kwargs["model_type"], "dashscope")
        self.assertEqual(opened.call_args.kwargs["model_name"], "m")
        self.assertIn("accounts in scope 2   finished 1", text)
        self.assertIn("drafts carried with marked sentences 1", text)
        self.assertEqual(code, 2, "no deck was asked for, so nothing is ready to deliver")
        self.assertEqual((work.max_model_calls, work.shared.limits.max_tokens), (50, 90000))


class TheDatabookIsAFolder(unittest.TestCase):
    """The probe takes a folder and the command did not: `fdd_agent.py book nav_qoe` opened the folder as a file ('PermissionError: [Errno 13]' on Windows)."""

    def run_with(self, names):
        import contextlib
        import io
        import fdd_agent
        folder = tempfile.mkdtemp(prefix="dbf_")
        for name in names:
            os.makedirs(os.path.dirname(os.path.join(folder, name)), exist_ok=True)
            Path(folder, name).write_bytes(b"x")
        work = two_account_work(finishes_one_account)
        out = io.StringIO()
        with mock.patch.object(B, "open_book", return_value=work) as opened, contextlib.redirect_stdout(out):
            code = fdd_agent.main(["book", folder, "--model", "dashscope", "--model-name", "m", "--no-deck", "--dry-run"])
        return folder, opened, out.getvalue(), code

    def test_a_folder_with_one_workbook_is_that_workbook(self):
        folder, opened, text, _code = self.run_with(["only.xlsx", "~$only.xlsx", "notes.txt"])
        self.assertEqual(opened.call_args.args[0], os.path.join(folder, "only.xlsx"))
        self.assertIn("the one workbook in", text)

    def test_the_workbook_is_looked_for_under_the_folder_too(self):
        folder, opened, _text, _code = self.run_with([os.path.join("sub", "deep.xlsx")])
        self.assertEqual(opened.call_args.args[0], os.path.join(folder, "sub", "deep.xlsx"))

    def test_a_folder_with_several_workbooks_lists_them_and_opens_none(self):
        folder, opened, text, code = self.run_with(["a.xlsx", "b.xlsm"])
        opened.assert_not_called()
        self.assertEqual(code, 2)
        self.assertIn("2 workbooks", text)
        self.assertIn(os.path.join(folder, "b.xlsm"), text)

    def test_a_folder_with_none_says_so(self):
        _folder, opened, text, code = self.run_with(["notes.txt"])
        opened.assert_not_called()
        self.assertEqual(code, 2)
        self.assertIn("holds no .xlsx", text)


class AppState(unittest.TestCase):
    def test_what_the_app_files_from_a_run_and_that_a_blocked_deck_is_still_offered(self):
        from fdd_utils.ui import agent_run
        work = two_account_work(finishes_one_account)
        result = B.run_book(work, overview=False, deck=False, issues_dir=None)
        with tempfile.TemporaryDirectory() as tmp:
            deck = os.path.join(tmp, "x_DRAFT-BLOCKED.pptx")
            Path(deck).write_bytes(b"deck")
            result.export = {"ok": False, "data": {"path": deck, "delivery": {"status": "blocked", "findings": []}},
                             "error": {"code": "DELIVERY_BLOCKED", "message": "draft"}}
            state = agent_run.book_state(result)
        self.assertEqual(state["pptx_download_data"], b"deck")
        self.assertTrue(state["pptx_ready"])
        self.assertEqual(state["delivery_decision"]["status"], "blocked")
        self.assertIs(state[agent_run.WORK_KEY], work)
        self.assertEqual(sorted(state["ai_results"]), sorted(["__run_health__", ACCOUNT, OTHER]))

    def test_no_deck_means_not_ready_and_no_bytes(self):
        from fdd_utils.ui import agent_run
        work = two_account_work(finishes_one_account)
        result = B.run_book(work, overview=False, deck=False, issues_dir=None)
        state = agent_run.book_state(result)
        self.assertFalse(state["pptx_ready"])
        self.assertNotIn("pptx_download_data", state)

    def test_the_batch_phase_returns_the_bundle_the_batch_view_swaps_in(self):
        from fdd_utils.ui import agent_run
        work = two_account_work(finishes_one_account)
        extracted = {"_internal": {"entity_name": "甲实体", "temp_path": work.source.workbook_path, "selected_sheet": "AR", "financials_from": None,
                                   "financials_sheet": None, "mapping_overrides": None, "effective_language": "Chn",
                                   "raw_state": {"dfs": {}, "workbook_list": []}, "reconciliation": None, "resolution": None}}
        with tempfile.TemporaryDirectory() as tmp:
            deck = os.path.join(tmp, "e.pptx")
            Path(deck).write_bytes(b"deck")
            real_run = B.run_book

            def run(w, accounts=None, **kw):
                done = real_run(w, accounts, overview=False, deck=False, issues_dir=None, on_account=kw.get("on_account"))
                done.export = {"ok": True, "data": {"path": deck, "delivery": {"status": "ready"}}}
                return done
            progress = []
            with mock.patch.object(B, "open_book", return_value=work), mock.patch.object(B, "run_book", side_effect=run):
                out = agent_run.run_for_entity(extracted=extracted, model_type="dashscope", model_name="m",
                                               progress_callback=lambda done, total, key: progress.append((done, total, key)))
        self.assertEqual(out["status"], "ok")
        self.assertEqual([p[:2] for p in progress], [(1, 2), (2, 2)])
        bundle = out["state"]
        for key in ("ai_results", "section_summaries", "delivery_decision", "pptx_download_data", "pptx_download_filename", "agent_work",
                    "dfs", "entity_name", "language"):
            self.assertIn(key, bundle)
        self.assertEqual(bundle["entity_name"], "甲实体")


if __name__ == "__main__":
    unittest.main()
