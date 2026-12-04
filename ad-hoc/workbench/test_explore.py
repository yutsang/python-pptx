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
from pathlib import Path
from types import SimpleNamespace

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from fdd_utils.agent import explore as X  # noqa: E402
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

    def test_each_refusal_says_why(self):
        self.assertEqual(self.code(sheet="Old"), "HIDDEN_SHEET")
        self.assertEqual(self.code(line="No such line"), "UNKNOWN_LINE")
        self.assertEqual(self.code(role="total"), "BAD_ARGS")
        with mock_frames({"Fin": None, "AR": None}):
            self.assertEqual(self.code(sheet="Fin"), "FINANCIALS_SHEET")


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


if __name__ == "__main__":
    unittest.main()
