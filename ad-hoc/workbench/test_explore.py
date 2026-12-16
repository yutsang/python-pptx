"""Bindings (fdd_utils/agent/explore.py, PLAN_agent_state.md S3-S6): Python's reading as bindings, a range the agent binds to a line, the gates on a
binding, the facts a support files and what the writer and the verifier make of them; the survey and the key findings with the new tools, driven
by a scripted model. Free; no model call.

    FDD_FLOW_WORKBOOK=<a databook .xlsx> python ad-hoc/workbench/test_explore.py

The parts on a real book use databook.xlsx in the repo folder (or the book named): its revenue-by-customer tab is a table on another sheet than the
revenue tab, which ties to the adjusted revenue in every period.
"""
from __future__ import annotations

import contextlib
import io
import json
import os
import sys
import unittest
from unittest import mock
from pathlib import Path
from types import SimpleNamespace

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from fdd_utils.agent import explore as X  # noqa: E402
from fdd_utils.agent import graph as G  # noqa: E402
from fdd_utils.agent import state as S  # noqa: E402

WORKBOOK = os.environ.get("FDD_FLOW_WORKBOOK") or str(ROOT / "databook.xlsx")
#: on databook.xlsx: the revenue line, its tab, and a table of revenue by customer on another sheet (header and labels included)
REVENUE, REVENUE_TAB, CROSS_SHEET, CROSS_RANGE = "Operating income", "Sales", "Sales by customer", "B2:K17"


class Ties(unittest.TestCase):
    def test_a_range_ties_is_bridged_by_the_adjustment_differs_or_is_not_comparable(self):
        self.assertEqual(X.tie_status(1000000.0, 1000000.4)["status"], "ties")
        self.assertEqual(X.tie_status(900000.0, 1000000.0, adjustment=100000.0)["status"], "bridged", "the gap is the adjustment")
        self.assertEqual(X.tie_status(900000.0, 1000000.0, adjustment=-100000.0)["status"], "bridged", "whichever sign the tab writes it with")
        self.assertEqual(X.tie_status(900000.0, 1000000.0, adjustment=5.0)["status"], "differs")
        self.assertEqual(X.tie_status(900000.0, None)["status"], "not_comparable", "no balance for that period")
        self.assertEqual(X.tie_status(900000.0, 900000.0, comparable=False)["status"], "not_comparable", "terms, days, another period")


class Refusals(unittest.TestCase):
    """A binding is refused, with its reason, before anything is read: a hidden sheet, the Financials, a line not in the state."""

    def setUp(self):
        digest = {"hidden_sheets": ["Old"], "sheets": {"Fin": {"kind": "financial_summary", "status": "financials"}, "AR": {"kind": "x", "status": "mapped"},
                                                        "Old": {"hidden": True}}}
        self.src = SimpleNamespace(digest=digest, workbook_path="", financials_sheet="Fin", contracts={}, dfs={})
        self.book = S.BookState(lines=[S.LineState(statement="BS", name="AR", tab="AR")])

    def code(self, **kw):
        from fdd_utils.agent.tools import ToolError
        args = dict(line="AR", sheet="AR", cells="A1:C9") | kw
        try:
            X.bind(self.src, self.book, args.pop("line"), args.pop("sheet"), args.pop("cells"), **args)
        except ToolError as exc:
            return exc.code
        return "bound"

    def test_a_line_is_found_by_a_row_of_the_state_copied_whole_or_with_its_statement_in_front(self):
        # 2026-12-06: a Portfolio I book's survey had 21 of its 61 steps refused for "BS | 固定资产 | 5,510.9 | ..." as the line
        book = S.BookState(lines=[S.LineState(name="固定资产", statement="BS"), S.LineState(name="Operating income", statement="IS")])
        fixed = book.line("固定资产")
        for said in ("BS | 固定资产 | 5,510.9 | tab: 固定资产 | supported", "BS 固定资产", "BS · 固定资产", "固定资产 ", "bs｜固定资产｜1.0"):
            self.assertIs(book.line(said), fixed, said)
        self.assertIs(book.line("IS: operating income"), book.line("Operating income"))
        for said in ("tab: 固定资产", "BS", "", None, "固定资产 note"):
            self.assertIsNone(book.line(said), said)

    def test_each_refusal_says_why(self):
        self.assertEqual(self.code(sheet="Old"), "HIDDEN_SHEET")
        self.assertEqual(self.code(line="No such line"), "UNKNOWN_LINE")
        self.assertEqual(self.code(role="total"), "BAD_ARGS")
        with mock_frames({"Fin": None, "AR": None}):
            self.assertEqual(self.code(sheet="Fin"), "FINANCIALS_SHEET")


class Replies(unittest.TestCase):
    """2026-12-06, the first real run with agent.explore: step 4 stopped on two replies in a row it could not read, and nothing of them was kept."""

    def test_a_cut_reply_gives_the_steps_before_the_cut_and_says_it_was_cut(self):
        whole = json.dumps({"actions": [{"action": "grep", "number": "1"}, {"action": "read", "sheet": "A", "range": "A1:B2"}]})
        self.assertEqual(G._read_reply(whole, G.EXPLORE_ACTIONS), (json.loads(whole)["actions"], ""))
        cut = whole[:whole.index('{"action": "read"') + 30]
        steps, note = G._read_reply(cut, G.EXPLORE_ACTIONS)
        self.assertEqual((steps, note), ([{"action": "grep", "number": "1"}], "cut"))
        self.assertEqual(G._read_reply('```json\n{"actions": [{"action": "gre', G.EXPLORE_ACTIONS), (None, "unreadable"))
        thinking = '<think>the {braces} of a thought</think>' + whole
        self.assertEqual(G._read_reply(thinking, G.EXPLORE_ACTIONS)[1], "", "a thought written into the answer is left out")
        self.assertEqual(G._parse_actions(cut, G.EXPLORE_ACTIONS), [{"action": "grep", "number": "1"}])

    def test_a_step_whose_own_json_is_broken_is_skipped_and_the_steps_after_it_are_kept(self):
        text = ('```json\n{"actions": [{"action": "finding", "title": "A", "figures": [{"expr": 1/2}]}, '
                '{"action": "area", "area": "cash", "verdict": "cleared", "why": "w"}, {"action": "finding", "title": "B", "what": "cut he')
        steps, note = G._read_reply(text, ("finding", "area", "done"))
        self.assertEqual(([x["action"] for x in steps], note), (["area"], "cut"))

    def test_the_ceiling_told_is_the_one_the_router_allowed(self):
        self.assertIn("(ceiling 1500 tokens)", G._reply_problem({"content": "{", "ceiling": 1500}, "cut", 6000))

    def test_what_the_model_is_told_about_a_reply_it_could_not_read_has_its_size_tokens_and_ends(self):
        text = G._reply_problem({"content": "Sure! " + "x" * 400 + " the end", "completion_tokens": 3000}, "unreadable", 3000)
        self.assertIn("3000 of 3000 tokens", text)
        self.assertIn("began 'Sure!", text)
        self.assertIn("the end'", text)
        self.assertIn("cut off", G._reply_problem({"content": "{"}, "cut", 3000))


@contextlib.contextmanager
def mock_frames(frames):
    from unittest import mock
    import pandas as pd
    filled = {k: (v if v is not None else pd.DataFrame([[None] * 3] * 3)) for k, v in frames.items()}
    with mock.patch.object(X, "frames", return_value=filled):
        yield


def load(path=WORKBOOK):
    from fdd_utils.agent.session import SourceSession
    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
        return SourceSession.load(path)


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class OnABook(unittest.TestCase):
    """S3 on a real book."""

    def setUp(self):
        self.src = load()
        self.book = S.attach(self.src)

    def contracts(self):
        return {k: json.dumps(c.to_dict(), sort_keys=True, default=str) for k, c in self.src.contracts.items()}

    def test_pythons_reading_is_written_as_bindings_and_the_contracts_do_not_change(self):
        before = self.contracts()
        S.attach(self.src, rebuild=True)
        self.assertEqual(self.contracts(), before)
        book = self.src.book_state
        for line in book.lines:
            if line.status == S.SKIPPED or not line.tab or line.tab not in self.src.dfs:
                continue
            head = book.headline_of(line)
            self.assertIsNotNone(head, line.name)
            attrs = self.src.dfs[line.tab].attrs
            self.assertEqual((head.located_by, head.stage, head.sheet), (S.BY_PYTHON, attrs.get("prompt_analysis_stage"), attrs.get("source_sheet_name")))
            projected = {c["date"]: c["col_idx"] for c in attrs["normalized_columns"] if c["stage"] == attrs.get("prompt_analysis_stage")}
            self.assertEqual(head.period_cols, projected, "the binding says which column each period was read from")

    def bind_revenue(self):
        from fdd_utils.agent import tools as T
        return T.call_tool(self.src, "bind", {"line": REVENUE, "sheet": CROSS_SHEET, "range": CROSS_RANGE, "kind": "breakdown", "why": "revenue by customer"})

    def test_a_range_on_another_tab_becomes_facts_the_writer_is_shown_and_a_sentence_citing_one_is_verified(self):
        import claim_eval as CE
        from fdd_utils.ai import claims as cl
        from fdd_utils.ai import evidence_contract as ec
        result = self.bind_revenue()
        self.assertTrue(result.ok, result.error)
        self.assertEqual({t["status"] for t in result.data["ties"].values()}, {"ties"}, "the table ties to the adjusted revenue in every period")
        contract = self.src.contracts[REVENUE_TAB]
        bound = [f for f in contract.facts if f.get("binding")]
        self.assertEqual(sorted({f["ref"] for f in bound}), sorted(result.data["facts"]))
        self.assertEqual({(f["basis"], f["role"], f["sheet"], f["stage"]) for f in bound}, {(ec.BASIS_LOCATED, ec.ROLE_SUPPORT, CROSS_SHEET, "Indicative adjusted")})
        table = next(t for t in cl.evidence_view(contract)["supporting_tables"] if t.get("binding"))
        self.assertIn("may be written as its make-up", table["binding"]["rule"])
        fact = max((f for f in bound if f["period"] == contract.periods[-1] and not f.get("subtotal")), key=lambda f: abs(f["value"]))
        claim = {"account": REVENUE_TAB, "kind": "amount", "periods": [fact["period"]], "cites": [fact["ref"]], "text": f"{fact['line']}收入{CE.wan(fact['value'])}"}
        self.assertEqual(cl.verify_claim(claim, self.src.contracts, default_account=REVENUE_TAB)["verdict"], "verified")
        for name, good, _ok in CE.correct_claims(contract, cl):
            self.assertEqual(cl.verify_claim(good, self.src.contracts, default_account=REVENUE_TAB)["verdict"], "verified", name)

    def test_a_range_that_is_not_a_table_says_which_condition_it_fails(self):
        # 2026-12-06, the fourth run: one row of a trial balance (its header far above) came back with every reason at once
        from fdd_utils.agent import tools as T
        res = T.call_tool(self.src, "bind", {"line": REVENUE, "sheet": CROSS_SHEET, "range": "C5:K5"})
        self.assertFalse(res.ok)
        self.assertIn("one row: a table is bound with its header row", res.error["message"])
        self.assertNotIn("is a tie-out", res.error["message"], "only the reasons that apply")

    def test_an_empty_range_and_one_that_overlaps_what_the_line_already_has_are_refused(self):
        from fdd_utils.agent import tools as T
        self.assertTrue(self.bind_revenue().ok)
        again = self.bind_revenue()
        self.assertEqual(again.error["code"], "OVERLAP")
        empty = T.call_tool(self.src, "bind", {"line": REVENUE, "sheet": CROSS_SHEET, "range": "AA200:AC220"})
        self.assertEqual(empty.error["code"], "NO_TABLE")
        fin = T.call_tool(self.src, "bind", {"line": REVENUE, "sheet": sorted(X.financial_sheets(self.src))[0], "range": "A1:H40"})
        self.assertEqual(fin.error["code"], "FINANCIALS_SHEET")

    def test_a_headline_in_another_stage_is_sent_back_once_then_kept_as_a_proposal_and_pythons_own_range_confirms(self):
        from fdd_utils.agent import tools as T
        line = self.book.line(REVENUE)
        head = self.book.headline_of(line)
        audited = [c["col"] for b in X.stage_columns(self.src, head.sheet)["blocks"] for c in b["columns"] if c["stage"] == "Audited"]
        r0, r1 = head.region[0], head.region[1]
        rng = f"{X.letter(head.label_col)}{r0 - 1}:{X.letter(max(audited))}{r1 + 1}"
        first = T.call_tool(self.src, "bind", {"line": REVENUE, "sheet": head.sheet, "range": rng, "role": "headline"})
        self.assertTrue(first.ok and first.data["ok"] is False and "sent back" in first.data["sent_back"], first.data)
        second = T.call_tool(self.src, "bind", {"line": REVENUE, "sheet": head.sheet, "range": rng, "role": "headline", "why": "the audited figure is the one used"})
        self.assertIn("proposed", second.data)
        proposed = self.book.bindings[second.data["proposed"]]
        self.assertEqual(proposed.status, S.PROPOSED)
        self.assertIn("kept against the stage gate", proposed.note)
        self.assertEqual(line.headline, head.id, "the headline is not changed by the agent")
        same = T.call_tool(self.src, "bind", {"line": REVENUE, "sheet": head.sheet, "range": head.range, "role": "headline"})
        self.assertEqual(same.data.get("confirmed"), head.id)

    def test_unbind_takes_the_facts_out_and_a_reopened_session_reads_the_range_again_with_the_same_refs(self):
        from fdd_utils.agent import tools as T
        result = self.bind_revenue()
        bid, refs = result.data["binding"]["id"], result.data["facts"]
        contract = self.src.contracts[REVENUE_TAB]
        X._unfile(contract, bid)
        self.assertEqual(X.refile_bindings(self.src, self.book), [])
        self.assertEqual(sorted(f["ref"] for f in contract.facts if f.get("binding") == bid), sorted(refs), "refiled in order: the refs come out as they were")
        self.book.bindings[bid].fingerprint = "something else"
        X._unfile(contract, bid)
        self.assertEqual(X.refile_bindings(self.src, self.book), [bid], "a range that reads differently is stale, not refiled")
        self.assertEqual(self.book.bindings[bid].status, S.STALE)
        python = next(b for b in self.book.bindings.values() if b.located_by == S.BY_PYTHON)
        self.assertEqual(T.call_tool(self.src, "unbind", {"id": python.id}).error["code"], "NOT_YOURS")
        mine = self.bind_revenue()
        gone = T.call_tool(self.src, "unbind", {"id": mine.data["binding"]["id"]})
        self.assertEqual(gone.data["facts_removed"], len(mine.data["facts"]))
        self.assertFalse([f for f in contract.facts if f.get("binding") == mine.data["binding"]["id"]])


class Router:
    """A scripted model behind call_as: gives these replies in order (the last one again when they run out) and keeps what it was shown."""

    roles = ("primary", "escalation")

    def __init__(self, replies):
        self.replies, self.shown, self.i = list(replies), [], 0

    def call_as(self, role, system, user, max_tokens, label):
        self.shown.append(user)
        self.i += 1
        return {"content": json.dumps(self.replies[min(self.i, len(self.replies)) - 1], ensure_ascii=False)}


class RawRouter(Router):
    """As Router, and a reply that is a string is sent as it is (a reply that was cut, or that is not JSON)."""

    def call_as(self, role, system, user, max_tokens, label):
        self.shown.append(user)
        self.i += 1
        reply = self.replies[min(self.i, len(self.replies)) - 1]
        return {"content": reply if isinstance(reply, str) else json.dumps(reply, ensure_ascii=False), "completion_tokens": 3000}


def confirm_the_largest(book, n=8):
    """The steps that answer the gate on done: confirm the largest lines' headlines, note the ones with no tab."""
    ranked = sorted((x for x in book.lines if x.status != S.SKIPPED and x.value is not None), key=lambda x: -abs(x.value))[:n]
    return [{"action": "confirm", "line": x.name} if x.headline else {"action": "note", "line": x.name, "note": "no tab; the Financials is all"} for x in ranked]


class BoundWriter:
    """The scripted writer of entity_trial, which also writes one sentence on the first figure of a table the agent bound, when the evidence shows one."""

    def __init__(self, kind="amount"):
        import entity_trial
        self.inner, self.cited, self.kind, self.users = entity_trial.ScriptedWriter("flash"), [], kind, []

    def __call__(self, system, user, max_tokens):
        import entity_trial
        self.users.append(user)
        reply = json.loads(self.inner(system, user, max_tokens)["content"])
        view = entity_trial._writer_view(user)
        table = next((t for t in (view or {}).get("supporting_tables") or [] if t.get("binding")), None)
        if table is not None:
            rows = sorted((r for r in table["rows"] if not r.get("subtotal") and r["refs"][-1]), key=lambda r: -abs(r["wan"][-1] or 0))[:2 if self.kind == "composition" else 1]
            claim = {"account": view["account"], "kind": self.kind, "periods": [table["columns"][-1]["period"]], "cites": [r["refs"][-1] for r in rows],
                     "text": ("收入主要来自" if self.kind == "composition" else "") + "、".join(f"{r['line']}收入{abs(r['wan'][-1]):,.1f}万元" for r in rows)}
            self.cited.append(rows[0]["refs"][-1])
            if "draft" in reply:
                reply["draft"]["claims"].append(claim)
            elif "add" in reply:
                reply["add"].append(claim)
        return {"content": json.dumps(reply, ensure_ascii=False), "prompt_tokens": None, "completion_tokens": None}


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class InquiryOnABook(unittest.TestCase):
    """agent.investigate_refusals on a real book (2026-12-12): the agent looks into a refused sentence, binds the schedule that backs the account as a
    support through its own hands, names the figures it filed, and Python holds it to them."""

    def open(self, asker):
        import re
        from fdd_utils.agent.workspace import WorkSession
        from test_agent_controller import total_ref

        class Writer(BoundWriter):
            def __call__(self, system, user, max_tokens):
                if "The checker flags; you decide" in system:
                    return {"content": json.dumps(asker(user), ensure_ascii=False), "prompt_tokens": None, "completion_tokens": None}
                reply = super().__call__(system, user, max_tokens)
                if "draft" in json.loads(reply["content"]):
                    import entity_trial
                    view = entity_trial._writer_view(user)
                    period = view["periods"][-1]
                    y, m, d = period.split("-")
                    body = json.loads(reply["content"])
                    body["draft"]["claims"].append({"account": view["account"], "kind": "amount", "periods": [period], "cites": [total_ref(view, period)],
                                                    "text": f"{y}年{int(m)}月{int(d)}日营业收入999.0万元"})
                    reply = {"content": json.dumps(body, ensure_ascii=False), "prompt_tokens": None, "completion_tokens": None}
                return reply
        self.writer = Writer()
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            return WorkSession.open(WORKBOOK, model=self.writer, model_name="scripted", config={"agent": {"investigate_refusals": True}})

    def test_the_agent_binds_a_support_with_its_own_hands_and_the_figures_it_filed_are_what_it_may_name(self):
        import re
        asked = []

        def asker(user):
            asked.append(user)
            if "refs you may name" not in user:
                return {"actions": [{"action": "bind", "sheet": CROSS_SHEET, "range": CROSS_RANGE, "kind": "breakdown", "why": "revenue by customer"}]}
            refs = re.findall(r"\n\s+(F\d+): ", user.split("refs you may name")[1])
            return {"found": [{"index": 1, "refs": refs[:1], "why": "the by-customer table backs the account"}]}
        work = self.open(asker)
        turn = work.edit("重写这段", account=REVENUE_TAB)
        self.assertGreaterEqual(len(asked), 2, [a[-300:] for a in asked])
        self.assertIn("refs you may name", asked[1], "the agent was told the refs its bind filed")
        report = turn.report["inquiries"][0]
        self.assertEqual((report["rounds"], report["found"] >= 1, report["filed"] > 0), (2, True, True), report)
        self.assertTrue(any("the workbook backs this sentence in a range you bound: cite F" in u for u in self.writer.users), "the writer heard where it is")
        facts = [f for f in work.source.contracts[REVENUE_TAB].facts if f.get("basis") == "located_support"]
        self.assertTrue(facts, "Python filed the figures as facts of the account")
        later = next(u for u in reversed(self.writer.users) if "REJECTED" in u or "READING" in u)
        self.assertIn(facts[0]["ref"], later, "the figures it bound are in the evidence the writer is shown next")


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class ExploringSurvey(unittest.TestCase):
    """S4: the survey with agent.explore, driven by a scripted model. What the model says it does, and what the state becomes."""

    def setUp(self):
        from fdd_utils.agent.workspace import WorkSession
        self.writer = BoundWriter()
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            self.work = WorkSession.open(WORKBOOK, model=self.writer, model_name="scripted", config={"agent": {"explore": True}})
        self.book = self.work.state

    def survey(self, replies, steps=8):
        from fdd_utils.agent import graph as G
        router = Router(replies)
        events = []
        self.work.survey = G.supervise(self.work.source, router, max_steps=steps, explore=True, on_step=events.append)
        return router, events

    def test_end_to_end_a_grep_finds_a_range_on_another_tab_it_is_bound_its_facts_reach_the_writer_and_the_sentence_is_verified(self):
        revenue = self.book.line(REVENUE)
        latest = self.src_contract().total(self.src_contract().periods[-1], "authority_adjusted")
        router, events = self.survey([
            {"actions": [{"action": "grep", "number": f"{latest / 10000:,.1f}", "unit": "万元"}]},
            {"actions": [{"action": "stages", "sheet": CROSS_SHEET}, {"action": "read", "sheet": CROSS_SHEET, "range": "B1:K18"}]},
            {"actions": [{"action": "bind", "line": REVENUE, "sheet": CROSS_SHEET, "range": CROSS_RANGE, "role": "support", "kind": "breakdown", "why": "revenue by customer"}]},
            {"actions": confirm_the_largest(self.book)[:6]}, {"actions": confirm_the_largest(self.book)[6:]},
            {"actions": [{"action": "done", "why": "the large lines are read where they should be"}]}])
        self.assertIn(f"{CROSS_SHEET}!", router.shown[1], "the grep's hits on the other tab came back to the model")
        self.assertRegex(router.shown[1], r"Indicative adjusted", "each with the stage of its column")
        self.assertIn("READ", router.shown[2])
        bound = [b for b in self.book.bindings.values() if b.located_by == S.BY_AGENT]
        self.assertEqual([(b.line, b.sheet, b.status, b.tie_summary()) for b in bound], [(REVENUE, CROSS_SHEET, S.IN_FORCE, "ties")])
        self.assertIn(bound[0].id, revenue.supports)
        self.assertEqual(self.work.survey.trail[-1]["gate"], "the model is satisfied")
        self.assertTrue(any(e["kind"] == "bind" for e in events), "the steps are reported as they happen")
        turn = self.work.edit("重写这段", account=REVENUE_TAB)
        candidate = self.work.source.candidates[REVENUE_TAB]
        self.assertTrue(self.writer.cited, "the writer was shown the bound table")
        verdicts = {c["text"]: v["verdict"] for c, v in zip(candidate.claims, candidate.outcome["verdicts"])}
        sentence = next(t for c, t in ((c, c["text"]) for c in candidate.claims) if self.writer.cited[-1] in c.get("cites", []))
        self.assertEqual(verdicts[sentence], "verified", (turn.stop_reason, verdicts))

    def src_contract(self):
        return self.work.source.contracts[REVENUE_TAB]

    def test_the_state_says_what_done_will_ask_for_and_at_the_last_replies_that_reading_is_not_kept(self):
        # 2026-12-06, the first real run: 32 replies of grep, read and open, and nothing bound, confirmed, noted or asked
        router, _ = self.survey([{"actions": [{"action": "map"}]}] * 4, steps=4)
        self.assertIn("TO ANSWER FOR BEFORE done", router.shown[0])
        self.assertNotIn("THE LAST REPLIES", router.shown[0])
        self.assertIn("THE LAST REPLIES: what you grepped and read is not kept", router.shown[-1])

    def test_a_reply_cut_off_runs_the_steps_before_the_cut_and_the_model_reads_that_it_was_cut(self):
        from fdd_utils.agent import graph as G
        head = self.book.headline_of(self.book.line(REVENUE))
        whole = json.dumps({"actions": [{"action": "question", "line": REVENUE, "question": "who are the customers?"},
                                        {"action": "read", "sheet": head.sheet, "range": head.range}]}, ensure_ascii=False)
        router = RawRouter([whole[:whole.index('{"action": "read"') + 20], "not json at all", {"actions": [{"action": "done"}]}])
        self.work.survey = G.supervise(self.work.source, router, max_steps=3, explore=True)
        self.assertEqual(self.book.line(REVENUE).questions, ["who are the customers?"], "the step before the cut was done")
        self.assertIn("your last reply was cut off", router.shown[1])
        self.assertIn("your last reply could not be read", router.shown[2])
        self.assertIn("began 'not json at all'", router.shown[2], "with how it began")
        self.assertEqual([t["did"] for t in self.book.trail if t.get("node") == "model"], ["a reply cut off", "a reply with no step in it"])

    def test_a_step_asked_again_is_not_run_the_next_state_ends_with_it_and_notes_are_asked_in_the_books_language(self):
        # 2026-12-06, the fourth real run: the same grep on the same sheet four times running; a Chinese book noted in English
        head = self.book.headline_of(self.book.line(REVENUE))
        grep = {"action": "grep", "query": "customer", "sheet": head.sheet}
        router, _ = self.survey([{"actions": [grep, dict(grep, why="look again"), {"action": "confirm", "line": REVENUE}]},
                                 {"actions": [grep, {"action": "confirm", "line": REVENUE}]}, {"actions": [{"action": "done"}]}], steps=3)
        greps = [t for t in self.book.trail if t.get("node") == "grep"]
        self.assertEqual([t["gate"].startswith("GREP") for t in greps], [True, False, False], "run once, then not again")
        self.assertEqual(greps[1]["gate"], "a repeat, not run again: nothing new")
        self.assertIn("YOUR LAST REPLY REPEATED 1 STEP(S)", router.shown[1])
        self.assertTrue(router.shown[1].rstrip().endswith("bind, confirm, note, question or done."), "it is the last thing the model reads")
        self.assertIn("YOUR LAST REPLY REPEATED 2 STEP(S)", router.shown[2], "the repeated confirm too")
        self.assertNotIn("YOUR LAST REPLY REPEATED", router.shown[0])
        self.assertTrue(router.shown[0].startswith("WRITE NOTES AND QUESTIONS IN English."))

    def test_a_question_asked_again_is_kept_once_and_two_idle_replies_stop_the_survey(self):
        # 2026-12-06, the fifth run: one question asked five times; one line opened ten times running at the end
        ask = {"action": "question", "line": REVENUE, "question": "who are the customers?"}
        router, _ = self.survey([{"actions": [ask, dict(ask, question=" who are  the customers? ")]}, {"actions": [{"action": "open", "line": REVENUE}]},
                                 {"actions": [{"action": "open", "line": REVENUE}, ask]}, {"actions": [{"action": "open", "line": REVENUE}]},
                                 {"actions": [{"action": "done"}]}], steps=8)
        self.assertEqual(self.book.line(REVENUE).questions, ["who are the customers?"])
        self.assertEqual(router.i, 4, "replies 3 and 4 did nothing new: the fifth is not asked for")
        self.assertEqual(self.book.trail[-1]["gate"], "stopped: 2 replies in a row did nothing new")

    def test_done_is_sent_back_while_a_large_headline_is_unconfirmed_and_let_through_after_two(self):
        router, _ = self.survey([{"actions": [{"action": "done"}]}] * 3)
        gates = [t["gate"] for t in self.work.survey.trail if t.get("node") == "done"]
        self.assertEqual(len(gates), 3)
        self.assertTrue(gates[0].startswith("sent back:") and gates[1].startswith("sent back:"))
        self.assertEqual(gates[2], "the model is satisfied")
        self.assertIn("sent back:", router.shown[1], "the model reads why it was sent back")

    def test_a_refusal_is_a_result_the_model_reads_and_the_read_shows_columns_past_the_tenth(self):
        head = self.book.headline_of(self.book.line(REVENUE))
        router, _ = self.survey([
            {"actions": [{"action": "bind", "line": REVENUE, "sheet": sorted(X.financial_sheets(self.work.source))[0], "range": "A1:H30"},
                         {"action": "read", "sheet": head.sheet, "range": head.range}, {"action": "question", "line": REVENUE, "question": "who are the customers?"}]},
            {"actions": [{"action": "done"}]}], steps=2)
        self.assertIn("BIND refused: FINANCIALS_SHEET", router.shown[1])
        last_col = X.letter(max(head.period_cols.values()))
        self.assertRegex(router.shown[1], rf"\b{last_col}\d+=", "the read shows the last projected column, past the tenth")
        self.assertEqual(self.book.line(REVENUE).questions, ["who are the customers?"])
        self.assertIs(self.work.survey, self.work.source.book_state, "the survey is the session's one state")


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class Basis(unittest.TestCase):
    """S5: the writer is shown the line's state (agent.explore), and a figure from a range that does not tie is held to its basis."""

    PART = "B2:K10"          # the first customers of the by-customer table, without the rest: it does not tie to the revenue

    def open(self, explore, kind="amount"):
        from fdd_utils.agent.workspace import WorkSession
        writer = BoundWriter(kind)
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            work = WorkSession.open(WORKBOOK, model=writer, model_name="scripted", config={"agent": {"explore": explore, "harness": False}})
        return work, writer

    def test_end_to_end_a_range_that_differs_written_as_the_make_up_of_the_balance_is_orange(self):
        from fdd_utils.agent import tools as T
        work, writer = self.open(True, kind="composition")
        work.state                                                                  # Python's reading, then the agent's binding on it
        bound = T.call_tool(work.source, "bind", {"line": REVENUE, "sheet": CROSS_SHEET, "range": self.PART, "kind": "breakdown"})
        self.assertEqual({t["status"] for t in bound.data["ties"].values()}, {"differs"})
        work.edit("重写这段", account=REVENUE_TAB)
        candidate = work.source.candidates[REVENUE_TAB]
        verdict = next(v for c, v in zip(candidate.claims, candidate.outcome["verdicts"]) if writer.cited[-1] in c.get("cites", []))
        self.assertEqual(verdict["verdict"], "unverified", "orange: a person decides")
        self.assertIn("BASIS_DIFFERS_AS_COMPOSITION", [f["code"] for f in verdict["findings"]])
        self.assertIn("never as the make-up of the adjusted balance", writer.users[-1], "the writer was told the rule with the table")

    def test_a_sentence_on_a_figure_that_differs_must_say_its_basis(self):
        from fdd_utils.agent import tools as T
        from fdd_utils.ai import claims as cl
        src = load()
        S.attach(src)
        T.call_tool(src, "bind", {"line": REVENUE, "sheet": CROSS_SHEET, "range": self.PART})
        contract = src.contracts[REVENUE_TAB]
        fact = max((f for f in contract.facts if f.get("binding") and f["period"] == contract.periods[-1]), key=lambda f: abs(f["value"]))
        plain = {"account": REVENUE_TAB, "kind": "amount", "periods": [fact["period"]], "cites": [fact["ref"]], "text": f"{fact['line']}收入{abs(fact['value']) / 1e4:,.1f}万元"}
        said = dict(plain, text="管理层口径下，" + plain["text"])
        v1, v2 = (cl.verify_claim(c, src.contracts, default_account=REVENUE_TAB) for c in (plain, said))
        self.assertEqual((v1["verdict"], [f["code"] for f in v1["findings"] if f["severity"] == "review"]), ("unverified", ["BASIS_NOT_STATED"]))
        self.assertEqual(v2["verdict"], "verified")

    def test_the_writer_is_shown_the_line_state_with_the_flag_and_not_without_it(self):
        from fdd_utils.agent import tools as T
        for explore in (True, False):
            work, writer = self.open(explore)
            work.state.line(REVENUE).insight.append("revenue is concentrated in a few customers")
            T.call_tool(work.source, "bind", {"line": REVENUE, "sheet": CROSS_SHEET, "range": CROSS_RANGE})
            work.edit("重写这段", account=REVENUE_TAB)
            prompt = writer.users[-1]
            self.assertEqual("LINE STATE" in prompt, explore, explore)
            if explore:
                self.assertIn("revenue is concentrated in a few customers", prompt)
                self.assertLess(prompt.index("EVIDENCE for"), prompt.index("LINE STATE"), "after the evidence, before what changes between repairs")


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class ExploringFindings(unittest.TestCase):
    """S6: step 4 on the same state with the same hands, driven by a scripted model."""

    def setUp(self):
        self.src = load()
        self.book = S.attach(self.src)

    def run_findings(self, replies, steps=6):
        from fdd_utils.agent import findings as FD
        router = RawRouter(replies)                 # a reply given as a string is sent as written
        out = FD.investigate(self.src, router, state=self.book, max_steps=steps, explore=True)
        return out, router

    def clear_all(self):
        from fdd_utils.agent import findings as FD
        return [{"action": "area", "area": k, "verdict": "cleared", "why": "looked at the panel and the tables"} for k, _ in FD.AREAS]

    def test_a_figure_read_from_a_sheet_in_its_own_unit_is_a_number_seen_and_the_finding_links_its_lines_and_their_bindings(self):
        from fdd_utils.agent import tools as T
        T.call_tool(self.src, "bind", {"line": REVENUE, "sheet": CROSS_SHEET, "range": CROSS_RANGE})
        read = T.call_tool(self.src, "read", {"sheet": CROSS_SHEET, "range": CROSS_RANGE}).data
        cell = next(v for r in read["rows"] for k, v in r["cells"].items() if isinstance(v, float) and v > 1000)
        wan = round(cell * 1000 / 10000, 2)                                     # the tab is in 千元: the same figure in 万元
        out, router = self.run_findings([
            {"actions": [{"action": "read", "sheet": CROSS_SHEET, "range": CROSS_RANGE}, {"action": "open", "account": REVENUE}]},
            {"actions": [{"action": "finding", "area": "revenue", "title": "Customer concentration", "accounts": [REVENUE], "what": "w",
                          "figures": [{"label": "largest customer", "expr": f"{wan}*1", "value": wan, "unit": "万元"}]}] + self.clear_all()},
            {"actions": [{"action": "done"}]}])
        self.assertIn("READ", router.shown[1], "the read came back with every column")
        self.assertIn("LINE STATE", router.shown[1], "open shows the line's bindings")
        finding = out["findings"][0]
        self.assertEqual(finding["checks"][0]["status"], "ok", "a figure read in 千元 is seen in 万元 too")
        self.assertEqual(finding["lines"], [REVENUE])
        self.assertTrue(finding["bindings"], "linked to the line's bindings")
        self.assertIs(self.book.findings, out["findings"], "written back to the state the writer reads")
        from fdd_utils.agent.state import line_state_text
        self.assertIn("Customer concentration", line_state_text(self.book, REVENUE_TAB))

    def test_a_figure_sent_back_says_where_each_of_its_numbers_was_seen(self):
        out, router = self.run_findings([
            {"actions": [{"action": "finding", "area": "revenue", "title": "T", "accounts": [REVENUE], "what": "w",
                          "figures": [{"label": "x", "expr": "777777*2", "value": 5, "unit": "万元"}]}]},
            {"actions": [{"action": "done"}]}], steps=2)
        self.assertIn("777777 (not seen anywhere)", router.shown[1])
        self.assertIn("2 (a constant)", router.shown[1])

    def test_a_cut_reply_in_step_four_keeps_its_steps_says_so_and_a_repeated_search_is_said_for_what_it_is(self):
        from fdd_utils.agent import findings as FD
        whole = json.dumps({"actions": [{"action": "search", "query": "股东借款"}, {"action": "search", "query": "股东借款"},
                                        {"action": "finding", "area": "debt", "title": "T", "what": "w", "figures": []}]}, ensure_ascii=False)
        router = RawRouter([whole[:whole.index('{"action": "finding"') + 25], {"actions": [{"action": "done"}]}])
        out = FD.investigate(self.src, router, state=self.book, max_steps=2, explore=True)
        kinds = [x["kind"] for x in out["steps"]]
        self.assertEqual(kinds[:3], ["cut", "search", "search"])
        self.assertIn("again: the same as before", out["steps"][2]["text"])
        self.assertIn("Your last reply was cut off", router.shown[1])
        self.assertIn("the same search as before", router.shown[1])

    def test_a_search_of_the_same_words_in_another_order_is_said_and_a_reply_not_read_is_kept_whole(self):
        from fdd_utils.agent import findings as FD
        router = RawRouter([{"actions": [{"action": "search", "query": "股东协议, 投资协议"}, {"action": "search", "query": "投资协议、股东协议"}]},
                            "I think the answer is {not json", {"actions": [{"action": "done"}]}])
        out = FD.investigate(self.src, router, state=self.book, max_steps=3, explore=True)
        self.assertIn("again: the same as before", [x for x in out["steps"] if x["kind"] == "search"][1]["text"])
        self.assertEqual(out["problem_replies"], ["I think the answer is {not json"])

    def test_a_finding_sent_again_replaces_the_one_recorded_and_a_line_with_no_tab_opened_twice_is_a_repeat(self):
        # 2026-12-06, the third real run: 15 findings of which about six differed (the same title again with a figure more), and a line with no
        # tab opened 19 times in 24 replies.
        first = {"action": "finding", "area": "equity", "title": "Retained earnings do not tie to net profit", "accounts": ["Retained earnings"],
                 "what": "w", "figures": []}
        longer = dict(first, area="consistency", title="Retained earnings do not tie to net profit, possibly a dividend")
        again = dict(first, title="retained earnings do NOT tie to net profit.")
        other = {"action": "finding", "area": "revenue", "title": "Revenue grew", "accounts": [REVENUE], "what": "w", "figures": []}
        out, router = self.run_findings([
            {"actions": [first, {"action": "open", "account": "Other non-current assets"},
                         {"action": "open", "account": "BS | Other non-current assets | 12.0 | tab: (none)"}]},
            {"actions": [longer, again, other]},
            {"actions": [{"action": "done"}]}], steps=3)
        self.assertEqual([f["title"] for f in out["findings"]], [again["title"], "Revenue grew"], "the later one in the earlier one's place")
        self.assertEqual(out["findings"][0]["areas"], ["equity", "consistency"])
        self.assertEqual(self.book.areas["consistency"]["findings"], [again["title"]])
        self.assertIn("speaks of it at", router.shown[1], "a line with no tab says where the workbook speaks of it")
        self.assertIn("\nREAD ", router.shown[1], "and shows those rows")
        self.assertIn("asked before, and it still has no tab", router.shown[1], "the second open, as a row of the state, is the same line")
        self.assertIn("FINDING 1 UPDATED", router.shown[2])
        self.assertEqual([x["text"] for x in out["steps"] if x["kind"] == "finding"][1:3],
                         [f"Finding 1 updated: {longer['title']} (medium)", f"Finding 1 updated: {again['title']} (medium)"])

    def test_a_tool_step_asked_again_is_not_run_and_the_next_prompt_ends_with_what_was_repeated(self):
        grep = {"action": "grep", "query": "customer"}
        out, router = self.run_findings([{"actions": [grep, dict(grep, why="again")]}, {"actions": [grep]}, {"actions": [{"action": "done"}]}], steps=3)
        texts = [x["text"] for x in out["steps"] if x["kind"] == "grep"]
        self.assertEqual(len(texts), 3)
        self.assertTrue(texts[0].startswith("GREP") and texts[1].endswith("again: the same as before") and texts[2].endswith("again: the same as before"))
        self.assertTrue(router.shown[1].rstrip().endswith("YOUR LAST REPLY REPEATED 1 STEP(S) ALREADY DONE (not done again; they show nothing new): "
                                                          "grep query=customer. Do something not done yet."))
        self.assertIn("YOUR LAST REPLY REPEATED 1 STEP(S)", router.shown[2])

    def test_consistency_cleared_against_what_the_panel_flags_is_sent_back_once(self):
        # 2026-12-06, the fourth run: "retained earnings move with net profit" while the panel said they differ by 45.8
        from fdd_utils.agent import findings as FD
        flagged = "Retained earnings against net profit: 2026-06-30: retained earnings moved -68.7, net profit -114.5 (differ by 45.8: a dividend, ...)"
        clear = {"action": "area", "area": "consistency", "verdict": "cleared", "why": "the statements tie and retained earnings move with profit"}
        with mock.patch.object(FD, "panel", return_value=(flagged, [])):
            out, router = self.run_findings([{"actions": [clear]}, {"actions": [clear]}, {"actions": [{"action": "done"}]}], steps=3)
        self.assertIn("AREA consistency NOT CLEARED: the PANEL flags Retained earnings against net profit", router.shown[1])
        self.assertEqual(self.book.areas["consistency"]["state"], "cleared", "sent again, it stands with its reason")
        self.assertEqual([x["kind"] for x in out["steps"]][:2], ["gate", "area"])

    def test_a_finding_sent_again_unchanged_or_past_two_updates_is_not_taken_and_two_idle_replies_stop_the_run(self):
        # 2026-12-06, the fifth run: one finding sent fifteen times, each an update; the replies after the last area did nothing
        f = {"action": "finding", "area": "equity", "title": "Retained earnings do not tie", "accounts": ["Retained earnings"], "what": "w1", "figures": []}
        grep = {"action": "grep", "query": "customer"}
        out, router = self.run_findings([{"actions": [f, grep]}, {"actions": [f]}, {"actions": [dict(f, what="w2")]}, {"actions": [dict(f, what="w3")]},
                                         {"actions": [dict(f, what="w4"), grep]}, {"actions": [grep]}, {"actions": [{"action": "done"}]}], steps=7)
        self.assertEqual([x["text"] for x in out["steps"] if x["kind"] == "finding"],
                         ["Finding 1: Retained earnings do not tie (medium)", "Finding 1 again: the same as recorded",
                          "Finding 1 updated: Retained earnings do not tie (medium)", "Finding 1 updated: Retained earnings do not tie (medium)",
                          "Finding 1 again: updated 2 times already: it stands"])
        self.assertEqual(out["findings"][0]["what"], "w3")
        # 2026-12-06, the sixth run: with an area open, two idle replies give one last reply to write in, then the run ends
        self.assertIn({"kind": "gate", "text": "2 replies in a row did nothing new: one last reply to write the findings and answer the open areas"}, out["steps"])
        self.assertIn("THIS IS YOUR LAST REPLY", router.shown[6])
        self.assertIn("REPLIES LEFT: 1", router.shown[6])
        self.assertEqual(out["model_calls"], 7)
        self.assertIn({"kind": "done", "text": "enough"}, out["steps"], "the last reply's done is let through")
        self.assertEqual(self.book.areas["debt"]["state"], "not_looked")

    def test_a_finding_in_the_last_reply_is_kept_with_its_checks_not_sent_back(self):
        off = {"action": "finding", "area": "revenue", "title": "Off", "accounts": [REVENUE], "what": "w",
               "figures": [{"label": "x", "expr": "10/4", "value": 4, "unit": "x"}]}   # 2.5 written 3 is its rounding (2026-12-07)
        out, router = self.run_findings([{"actions": [off]}], steps=1)
        self.assertEqual([(f["title"], [c["status"] for c in f["checks"]]) for f in out["findings"]], [("Off", ["off"])])

    def test_a_verdict_calling_fine_an_account_a_finding_is_about_is_sent_back_once_and_numbers_with_commas_are_read(self):
        # 2026-12-07, the seventh run: equity cleared as explained while a finding said the gap was not; a reply read as cut for "value": 8,426.1
        f = {"action": "finding", "area": "consistency", "title": "Retained earnings do not tie", "accounts": ["Retained earnings"], "what": "w", "figures": []}
        clear = {"action": "area", "area": "equity", "verdict": "cleared", "why": "Paid-in capital and Retained earnings are stable"}
        raw = ('```json\n{"actions": [{"action": "ratio", "label": "big", "expr": "11,067.9 * 1", "value": 11,067.9, "unit": "万元"}, '
               + json.dumps(clear) + "]}\n```")
        out, router = self.run_findings([{"actions": [f, clear]}, raw, {"actions": [{"action": "done"}]}], steps=3)
        self.assertIn({"kind": "gate", "text": "Equity and net assets not cleared: finding 1 is about Retained earnings"}, out["steps"])
        self.assertIn("AREA equity NOT CLEARED: finding 1 “Retained earnings do not tie” is about Retained earnings", router.shown[1])
        self.assertIn({"kind": "ratio", "text": "big = 11,067.9万元"}, out["steps"], "the reply with 11,067.9 as a value is read whole")
        self.assertEqual(self.book.areas["equity"]["state"], "cleared", "sent again, it stands")
        self.assertNotIn("cut", [x["kind"] for x in out["steps"]])

    def test_two_idle_replies_with_every_area_answered_stop_the_run(self):
        from fdd_utils.agent import findings as FD
        grep = {"action": "grep", "query": "customer"}
        again = {"action": "area", "area": "consistency", "verdict": "cleared", "why": "what the panel flags is answered in the tables"}
        verdicts = self.clear_all()
        batches = [{"actions": verdicts[i:i + FD.MAX_ACTIONS]} for i in range(0, len(verdicts), FD.MAX_ACTIONS)]
        out, router = self.run_findings(batches + [{"actions": [again, grep]}, {"actions": [grep]}, {"actions": [grep]},
                                                    {"actions": [{"action": "done"}]}], steps=len(batches) + 5)
        self.assertEqual(out["steps"][-1], {"kind": "stop", "text": "2 replies in a row did nothing new: stopped"})
        self.assertEqual(out["model_calls"], len(batches) + 3)

    def test_steps_set_aside_are_said_told_and_kept_and_a_finding_or_area_in_another_form_is_taken(self):
        # 2026-12-06, the sixth run: both books ended with no finding and every area not looked at, and nothing said what the model had sent
        untitled = {"action": "finding", "area": "revenue", "what": "no title here"}
        label = {"action": "area", "area": "Debt and debt-like items", "verdict": "no data", "why": "there is no borrowing in the book"}
        nested = {"action": "finding", "finding": {"title": "Nested", "area": "cash", "what": "w", "figures": []}}
        ratios = [{"action": "ratio", "label": f"r{i}", "expr": f"{i}+1"} for i in range(8)]
        out, router = self.run_findings([{"actions": [untitled, label, {"action": "note", "line": REVENUE, "note": "x"}]},
                                         {"actions": [nested] + ratios}, {"actions": [untitled, {"action": "done"}]}], steps=3)
        ignored = [x["text"] for x in out["steps"] if x["kind"] == "ignored"]
        self.assertEqual(ignored, ["1 item(s) not a step of step 4: note", "a finding with no title (it came with: area, what)",
                                   "1 step(s) past the eighth: ratio", "a finding with no title (it came with: area, what)"])
        self.assertIn('NOT TAKEN: a finding with no "title" (it came with: area, what)', router.shown[1])
        self.assertIn("NOT TAKEN: 1 item(s) of your reply are not a step here (note)", router.shown[1])
        self.assertIn("NOT TAKEN: 1 step(s) after the eighth (ratio): a reply carries 8 steps", router.shown[2])
        self.assertEqual(self.book.areas["debt"]["state"], "no_data", "an area named by its label, 'no data' as the ledger writes it")
        self.assertEqual([(f["title"], f["areas"]) for f in out["findings"]], [("Nested", ["cash"])], "a finding sent inside 'finding' is read")
        self.assertEqual(len(out["replies"]), 3)
        self.assertEqual(len(out["not_taken_replies"]), 3, "each reply with a step not taken is kept whole")
        self.assertNotIn({"kind": "gate", "text": "2 replies in a row did nothing new: one last reply to write the findings and answer the open areas"},
                         out["steps"], "a step set aside for its form is not a repeat")

    def test_a_long_table_is_looked_up_by_the_agents_columns_and_its_totals_are_numbers_seen(self):
        # 2026-12-06: a trial balance of a whole portfolio, one row per company, year and account; no range of it binds
        line = self.book.line(REVENUE)
        frame = long_table(line.period, line.value)
        wan = round(line.value / 10000.0, 1)
        look = {"action": "lookup", "sheet": "TB", "where": {"项目简称": "Target", "D": "=实收资本"}, "sum": "FDD金额", "by": "年份", "line": REVENUE}
        cite = {"action": "finding", "area": "equity", "title": "Capital", "accounts": [REVENUE], "what": "w",
                "figures": [{"label": "twice", "expr": f"{wan} * 2", "value": wan * 2, "unit": "万元"}]}
        with on_a_long_table(frame):
            out, router = self.run_findings([{"actions": [look]}, {"actions": [cite]}, {"actions": [{"action": "done"}]}], steps=3)
        shown = router.shown[1]
        self.assertIn(f"LOOKUP TB (header row 1) where B 项目简称 ~ Target, D 科目 ~ =实收资本: 2 row(s)", shown)
        self.assertIn(f"line {REVENUE} at {line.period} {wan:,.1f}万: the {line.period[:4]} total ties, opposite sign", shown)
        self.assertNotIn("Other", shown.split("LOOKUP TB")[1].split("WORKED OUT")[0], "another company's rows are not read")
        self.assertEqual([c["status"] for c in out["findings"][0]["checks"]], ["ok"], "a total the lookup showed is a number seen")

    def test_a_figure_mixing_a_part_year_with_a_full_year_and_words_rising_the_wrong_way_are_sent_back(self):
        from fdd_utils.agent import findings as FD
        basis = FD.period_basis(self.src)
        part = next(k for k, v in basis.items() if v == {"part"} and k > 100)
        year = next(k for k, v in basis.items() if v == {"year"} and k > 100)
        mixed = {"action": "finding", "area": "revenue", "title": "Revenue fell", "accounts": [REVENUE], "what": "w",
                 "figures": [{"label": "change", "expr": f"{part} - {year}", "value": round(part - year, 2), "unit": "万元"}]}
        worded = {"action": "finding", "area": "expenses", "title": "Costs", "accounts": [REVENUE], "what": "费用从95.1万元下降至126.7万元", "figures": []}
        out, router = self.run_findings([{"actions": [mixed, worded]}, {"actions": [{"action": "done"}]}], steps=2)
        self.assertIn(f"{part:g} is a part-year amount and {year:g} a full-year one", router.shown[1])
        self.assertIn("its words: “费用从95.1万元下降至126.7万元”: from 95.1万元 to 126.7万元 is a rise", router.shown[1])
        self.assertEqual([x["text"] for x in out["steps"] if x["kind"] == "sent_back"],
                         ["“Revenue fell” sent back: a figure mixes a part-year amount with a full-year one",
                          "“Costs” sent back: its words say a rise or a fall the other way; its words give a number not worked out"])


    def test_look_again_carries_on_from_the_state(self):
        first, _ = self.run_findings([{"actions": [{"action": "finding", "area": "debt", "title": "First", "what": "w", "figures": []},
                                                   {"action": "area", "area": "cash", "verdict": "no_data", "why": "no cash line at all"}]},
                                      {"actions": [{"action": "done"}]}], steps=4)
        self.assertEqual(self.book.areas["revenue"]["state"], "not_looked")
        second, router = self.run_findings([{"actions": [{"action": "finding", "area": "revenue", "title": "Second", "what": "w", "figures": []}]},
                                            {"actions": [{"action": "done"}]}], steps=4)
        self.assertEqual([f["title"] for f in second["findings"]], ["First", "Second"], "the first run's finding is kept")
        self.assertEqual(self.book.areas["cash"]["state"], "no_data", "an answered area stays answered")
        self.assertEqual(self.book.areas["revenue"]["state"], "finding", "an area left unanswered opened again and was answered")
        self.assertIn("FINDINGS RECORDED (1): First", router.shown[0])
        self.assertEqual(self.book.findings_calls, first["model_calls"] + second["model_calls"])


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
def long_table(period, value):
    """A trial balance as a long table: one row per company, year and account, a target company and another, a detail account under the target's."""
    import pandas as pd
    year = int(str(period)[:4])
    rows = [["Portfolio", "项目简称", "年份", "科目", "FDD金额"]]
    for y in (year - 1, year):
        rows += [["P", "Target", y, "实收资本", -float(value)], ["P", "Other", y, "实收资本", -3.0 * float(value)]]
    rows.append(["P", "Target", year, "实收资本-股东甲", -1000.0])
    return pd.DataFrame(rows)


@contextlib.contextmanager
def on_a_long_table(frame, sheet="TB"):
    """The book with one more visible sheet, the long table (explore reads the sheets through frames and visible)."""
    real_frames, real_visible = X.frames, X.visible
    with mock.patch.object(X, "frames", lambda source: {**real_frames(source), sheet: frame}), \
            mock.patch.object(X, "visible", lambda source: {**real_visible(source), sheet: {"unit_markers": []}}):
        yield


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class LongTable(unittest.TestCase):
    """lookup: the agent names the columns and the values; Python reads the rows and adds them up."""

    def setUp(self):
        self.src = load()
        self.book = S.attach(self.src)
        self.line = self.book.line(REVENUE)
        self.frame = long_table(self.line.period, self.line.value)

    def test_the_rows_of_one_company_and_account_by_year_and_how_the_latest_year_compares(self):
        with on_a_long_table(self.frame):
            d = X.lookup(self.src, self.book, "TB", {"B": "Target", "科目": "=实收资本"}, "E", "C", REVENUE)
            loose = X.lookup(self.src, self.book, "TB", {"项目简称": "Target", "科目": "实收资本"}, "FDD金额")
        year = str(self.line.period)[:4]
        self.assertEqual((d["header_row"], d["matched"]), (1, 2))
        self.assertEqual(d["sum"]["by"][year]["total"], -round(float(self.line.value), 2))
        self.assertEqual(sorted(d["sum"]["by"]), [str(int(year) - 1), year])
        self.assertEqual((d["tie"]["status"], d["tie"]["sign"], d["tie"]["against"]), ("ties", "opposite", f"the {year} total"))
        self.assertEqual(loose["matched"], 3, "a part of the cell: the detail account too")
        labelled = long_table(self.line.period, self.line.value)
        labelled[2] = labelled[2].map(lambda y: f"6M{str(y)[2:]}" if str(y) == year else y)
        with on_a_long_table(labelled):
            d6 = X.lookup(self.src, self.book, "TB", {"B": "Target", "科目": "=实收资本"}, "E", "C", REVENUE)
        self.assertEqual(d6["tie"]["against"], f"the 6M{year[2:]} total", "a year written 6M26 is the period's year (2026-12-07)")
        self.assertEqual(loose["distinct"], {"D 科目": {"实收资本": 2, "实收资本-股东甲": 1}}, "and the model is shown that the account column holds two")

    def test_a_column_that_is_not_there_says_which_are(self):
        with on_a_long_table(self.frame):
            with self.assertRaises(Exception) as caught:
                X.lookup(self.src, self.book, "TB", {"公司": "Target"})
        self.assertEqual(getattr(caught.exception, "code", ""), "UNKNOWN_COLUMN")
        self.assertIn("B 项目简称", str(caught.exception))
        with on_a_long_table(self.frame):
            none = X.lookup(self.src, self.book, "TB", {"B": "Targat"}, "E", line=REVENUE)
        self.assertEqual((none["matched"], none["values"], "tie" in none), (0, {"B 项目简称": ["Target", "Other"]}, False),
                         "no row: what the column holds, and no comparison of nothing with the line")

    def test_the_survey_runs_it_as_a_step_and_the_model_reads_what_it_found(self):
        from fdd_utils.agent import tools as T
        with on_a_long_table(self.frame):
            event = G._explore_step(self.src, self.book, {"action": "lookup", "sheet": "TB", "where": {"B": "Target"}, "sum": "E", "line": REVENUE}, set())
            refused = T.call_tool(self.src, "lookup", {"sheet": "TB", "where": "B=Target"})
        self.assertTrue(event["gate"].startswith("LOOKUP TB (header row 1) where B 项目简称 ~ Target: 3 row(s)"), event["gate"])
        self.assertIn("sum of E FDD金额", self.book.seen[-1])
        self.assertEqual(refused.error["code"], "BAD_ARGS")


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class OnePaidRun(unittest.TestCase):
    """fdd_agent.py findings --survey --explore prints what the survey bound and confirmed, then the findings: steps 2 and 3 of the acceptance in one
    run, the survey paid once (2026-12-05, the owner: fewer rounds)."""

    def test_findings_with_the_survey_prints_the_surveys_bindings_then_the_findings_and_keeps_both_in_the_file(self):
        import tempfile
        from unittest import mock
        import fdd_agent
        from fdd_utils.agent import findings as FD
        from fdd_utils.agent.workspace import WorkSession
        writer = BoundWriter()
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            work = WorkSession.open(WORKBOOK, model=writer, model_name="scripted", config={"agent": {"explore": True}})
        survey = [{"actions": [{"action": "bind", "line": REVENUE, "sheet": CROSS_SHEET, "range": CROSS_RANGE, "role": "support", "kind": "breakdown", "why": "by customer"},
                               {"action": "question", "line": REVENUE, "question": "who are the customers?"}]},
                  {"actions": [{"action": "done"}]}]
        margin = {"action": "finding", "area": "revenue", "title": "Margin fell", "accounts": [REVENUE], "what": "the margin fell",
                  "figures": [{"label": "gross margin", "expr": "(10-12)/10*100", "value": -20, "unit": "%"}]}
        findings = [{"actions": [margin, {"action": "note", "line": REVENUE, "note": "x"}] + [{"action": "area", "area": k, "verdict": "cleared", "why": "looked"} for k, _ in FD.AREAS]},
                    {"actions": [{"action": "done"}]}]
        replies = {"survey": iter(survey), "findings": iter(findings)}

        def model(system, user, max_tokens):
            if system.startswith("You supervise a buy-side"):
                return {"content": json.dumps(next(replies["survey"], {"actions": [{"action": "done"}]}))}
            if system.startswith("You are the senior of a financial due diligence team"):
                return {"content": json.dumps(next(replies["findings"], {"actions": [{"action": "done"}]}))}
            return writer(system, user, max_tokens)
        work.model = work.escalation = model
        tmp = tempfile.mkdtemp(prefix="one_paid_run_")
        here = os.getcwd()
        os.chdir(tmp)
        self.addCleanup(os.chdir, here)
        out = io.StringIO()
        with mock.patch.object(fdd_agent, "_work", return_value=work), contextlib.redirect_stdout(out), contextlib.redirect_stderr(io.StringIO()):
            fdd_agent.main(["findings", WORKBOOK, "--survey", "--explore", "--steps", "4"])
        text = out.getvalue()
        self.assertIn("SURVEY (step 2)", text)
        self.assertRegex(text, rf"bind B\d+ {REVENUE}: support {CROSS_SHEET}!{CROSS_RANGE} .*ties", "the range the survey bound, with its tie")
        self.assertIn(f"ask  {REVENUE}: who are the customers?", text)
        self.assertLess(text.index("SURVEY (step 2)"), text.index("FINDINGS (step 4"))
        self.assertIn("areas: revenue finding", text)
        self.assertRegex(text, r"survey did: \d+ reply\(ies\); steps .*bind 1, question 1", "what the model did in the survey, counted once each")
        self.assertIn("refused/ignored x2  done: sent back:", text)
        with open(os.path.join(tmp, "findings_run.txt"), encoding="utf-8") as fh:
            kept = fh.read()
        self.assertIn("SURVEY (step 2)", kept, "the file keeps both")
        self.assertIn("SURVEY TRAIL", kept)
        self.assertNotIn("REPLIES CUT OR NOT READ", kept, "none here")
        self.assertIn("1. [medium] Margin fell  areas revenue", kept)
        self.assertIn("figure gross margin = (10-12)/10*100 = -20 %  [ok, Python got -20.0]", kept, "each figure as written and as Python worked it out")
        self.assertIn("  not taken: 1 item(s) not a step of step 4: note", text, "a step set aside is in the summary")
        self.assertIn("FINDINGS REPLIES WITH A STEP NOT TAKEN (whole, the first three)\n{\"actions\": [{\"action\": \"finding\"", kept, "with the reply whole")


if __name__ == "__main__":
    unittest.main()
