"""The one state of a databook (fdd_utils/agent/state.py) and the agent's raw moves on the workbook (fdd_utils/agent/explore.py). Free; no model.

    FDD_FLOW_WORKBOOK=<a databook .xlsx> python ad-hoc/workbench/test_state.py

The state is tried on fake sources (saved and read back, dropped when the workbook changed); the tools on a real book when one is named or
databook.xlsx is in the repo folder.
"""
from __future__ import annotations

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


class Ranges(unittest.TestCase):
    def test_an_a1_range_is_read_both_ways_and_anything_else_is_not_a_range(self):
        self.assertEqual(X.parse_a1("T5:W20"), (4, 19, 19, 22))
        self.assertEqual(X.parse_a1("W20:T5"), (4, 19, 19, 22), "corners in either order")
        self.assertEqual(X.parse_a1("b7"), (6, 6, 1, 1))
        self.assertEqual(X.range_text((4, 19, 19, 22)), "T5:W20")
        for bad in ("", "T", "5:7", "A0", "sheet!A1"):
            self.assertIsNone(X.parse_a1(bad), bad)


class Map(unittest.TestCase):
    def test_the_map_has_one_row_per_visible_sheet_and_none_for_a_hidden_one(self):
        digest = {"hidden_sheets": ["Old"], "sheets": {
            "AR": {"kind": "financial_schedule", "status": "mapped", "accounts": ["AR"], "title": "应收账款", "shape": [40, 12],
                   "blocks": [{"id": 0, "numeric": 30}, {"id": 1, "numeric": 2}], "coverage": {"numeric_nonzero": 28}},
            "Old": {"hidden": True, "kind": "financial_schedule", "status": "unmapped", "blocks": []}}}
        rows = S.book_map(SimpleNamespace(digest=digest))
        self.assertEqual([r["sheet"] for r in rows], ["AR"])
        self.assertEqual((rows[0]["blocks"], rows[0]["numbers"], rows[0]["accounts"]), (1, 28, ["AR"]), "a block of two numbers is not a block of figures")


class OneState(unittest.TestCase):
    """S1: the state is one object, saved and read back, dropped when the workbook changed."""

    def sample(self) -> S.BookState:
        line = S.LineState(statement="BS", name="其他应付款", tab="OP", value=7.2e7, status=S.SUPPORTED, insight=["92% of liabilities"], questions=["who lent it"])
        book = S.BookState(lines=[line], source_version="v1", pool={"H1": {"sheet": "S", "text": "x"}}, numbers={"720.00": "TABLES"},
                           trail=[{"step": 1, "node": "note", "line": "其他应付款"}], areas={"debt": {"state": "finding"}}, findings=[{"title": "T", "accounts": ["OP"]}])
        book.bindings["B1"] = S.Binding(id="B1", line="其他应付款", role="headline", sheet="OP", range="B5:K40", period_cols={"2022-09-30": 10},
                                       stage="Indicative adjusted", ties={"2022-09-30": {"status": "ties", "gap": 0.0}})
        line.headline = "B1"
        return book

    def test_the_names_the_survey_always_used_are_the_states_classes(self):
        from fdd_utils.agent import graph as G
        self.assertIs(G.Survey, S.BookState)
        self.assertIs(G.Line, S.LineState)

    def test_a_state_is_saved_and_read_back_whole(self):
        import json
        book = self.sample()
        back = S.BookState.from_dict(json.loads(json.dumps(book.to_dict(), ensure_ascii=False)))
        self.assertEqual(back.to_dict(), book.to_dict())
        self.assertEqual(back.headline_of(back.lines[0]).period_cols, {"2022-09-30": 10}, "a column is an int again after JSON")
        self.assertEqual(back.bindings["B1"].tie_summary(), "ties")
        self.assertEqual(back.findings_for(tab="OP")[0]["title"], "T")

    def test_a_saved_state_is_dropped_with_the_reason_when_the_workbook_changed_and_put_back_when_it_did_not(self):
        data = self.sample().to_dict()
        source = SimpleNamespace(source_version="v2", digest=None)
        why = S.restore(source, data)
        self.assertIn("source version v1", why)
        self.assertFalse(hasattr(source, "book_state"), "nothing of the old reading is put back")
        source = SimpleNamespace(source_version="v1", digest=None)
        self.assertIsNone(S.restore(source, data))
        self.assertEqual(source.book_state.lines[0].insight, ["92% of liabilities"])

    def test_attach_keeps_the_sessions_state_while_the_workbook_reads_the_same_and_reads_again_when_it_does_not(self):
        from unittest import mock
        built = []
        source = SimpleNamespace(source_version="v1", digest=None)
        with mock.patch.object(S, "build", side_effect=lambda src: built.append(1) or S.BookState(source_version=src.source_version)):
            first = S.attach(source)
            self.assertIs(S.attach(source), first)
            source.source_version = "v2"
            self.assertIsNot(S.attach(source), first)
        self.assertEqual(len(built), 2)

    def test_the_findings_keep_their_working_memory_on_the_state(self):
        import json
        import pandas as pd
        from fdd_utils.agent import findings as FD
        replies = [{"actions": [{"action": "ratio", "label": "r", "expr": "1000.0/2", "unit": "x"}, {"action": "area", "area": "cash", "verdict": "no_data", "why": "no cash line at all"}]},
                   {"actions": [{"action": "done"}]}]

        class Router:
            roles = ("primary",)
            i = 0

            def call_as(self, *a):
                Router.i += 1
                return {"content": json.dumps(replies[min(Router.i, len(replies)) - 1])}
        book = S.BookState()
        src = SimpleNamespace(bs_is_results={"balance_sheet": pd.DataFrame({"Description": ["Total assets"], "p": [10000000]}), "income_statement": None},
                              contracts={}, candidates={}, language="Eng", reconciliation=None)
        out = FD.investigate(src, Router(), state=book, max_steps=4)
        self.assertIs(out["findings"], book.findings)
        self.assertIs(out["areas"], book.areas)
        self.assertEqual(book.areas["cash"]["state"], "no_data")
        self.assertEqual(book.numbers["1000.00"], "TABLES", "a number is kept with where it was seen")
        self.assertEqual(book.numbers["500.00"], "worked out: r")
        self.assertEqual(book.inquiry["steps"], out["steps"])
        self.assertEqual(book.findings_calls, out["model_calls"])


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK)")
class SavedWithTheSession(unittest.TestCase):
    """S1 on a real book: with agent.explore on the state goes into the session file and comes back; off, the file is as it was."""

    @classmethod
    def setUpClass(cls):
        import contextlib
        import io
        from fdd_utils.agent.workspace import WorkSession
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            cls.on = WorkSession.open(WORKBOOK, config={"agent": {"explore": True}})
            cls.off = WorkSession.open(WORKBOOK, config={"agent": {"harness": False}})

    def test_off_the_session_file_carries_no_state(self):
        self.off.state.lines[0].insight.append("x")
        self.assertNotIn("book_state", self.off.to_dict())

    def test_on_the_state_is_saved_and_read_back_with_the_session_and_a_changed_workbook_drops_it(self):
        import json
        book = self.on.state
        book.model_calls, book.explored = 3, True
        book.lines[0].insight = ["the agent's note"]
        data = json.loads(json.dumps(self.on.to_dict(), ensure_ascii=False, default=str))
        self.assertIn("book_state", data)
        self.on.source.book_state = None
        self.on._restore_state(data["book_state"])
        self.assertEqual(self.on.state.lines[0].insight, ["the agent's note"])
        self.assertIs(self.on.survey, self.on.source.book_state, "a state a model made is the session's survey again")
        data["book_state"]["source_version"] = "another"
        self.on.source.book_state = None
        self.on._restore_state(data["book_state"])
        self.assertIn("source version another", self.on.state_notice)
        self.assertEqual(self.on.state.lines[0].insight, [], "the state starts again from Python's reading")


def fake_source(sheets, hidden=(), financials="Fin"):
    digest = {"hidden_sheets": list(hidden), "sheets": {name: dict(entry, hidden=name in hidden) for name, entry in sheets.items()}}
    return SimpleNamespace(digest=digest, workbook_path="", financials_sheet=financials, source_version="v1")


def sheet(cells=(), texts=(), status="unmapped", kind="financial_schedule"):
    return {"kind": kind, "status": status, "cells": {"r": [c[0] for c in cells], "c": [c[1] for c in cells], "v": [c[2] for c in cells], "block": [0] * len(cells)},
            "texts": [[t[0], t[1], t[2], 0, "label"] for t in texts], "row_labels": {str(t[0]): t[2] for t in texts if t[1] == 0}, "col_labels": {}, "blocks": []}


class Grep(unittest.TestCase):
    """S2: grep a word or a number; a number in another unit is found, the Financials are left out, a hidden sheet is not read."""

    def src(self):
        return fake_source({"Fin": sheet([(3, 2, 12345678.0)], kind="financial_summary", status="financials"),
                            "AR": sheet([(5, 3, 12345.678), (6, 3, 99.0)], [(5, 0, "应收账款合计")], status="mapped"),
                            "Ageing": sheet([(9, 4, 1234.5678)], [(9, 0, "一年以内"), (2, 0, "账龄分析表")]),
                            "Old": sheet([(1, 1, 12345678.0)])}, hidden=("Old",))

    def test_a_number_is_found_in_a_sheet_in_thousands_and_one_in_ten_thousands_and_not_in_the_financials_or_a_hidden_sheet(self):
        out = X.grep(self.src(), number="12,345,678", unit="yuan")
        self.assertEqual(sorted((h["sheet"], h["cell"], h["scale"]) for h in out["hits"]), [("AR", "D6", 1000.0), ("Ageing", "E10", 10000.0)])
        self.assertEqual(out["left_out"], ["Fin"])
        self.assertEqual(out["hits"][0]["row_label"] or out["hits"][1]["row_label"], "应收账款合计")

    def test_a_number_written_in_wan_with_one_decimal_matches_within_that_precision_and_a_small_one_is_refused(self):
        hits = X.grep(self.src(), number="1,234.6", unit="万元")["hits"]
        self.assertIn(("AR", "D6"), [(h["sheet"], h["cell"]) for h in hits], "1,234.6万 is 12,346,000 yuan, within half a tenth of 万 of 12,345,678")
        from fdd_utils.agent.tools import ToolError
        with self.assertRaises(ToolError):
            X.grep(self.src(), number="12", unit="yuan")
        with self.assertRaises(ToolError):
            X.grep(self.src(), number="12345678", unit="lakh")

    def test_words_are_found_in_any_case_every_word_in_one_cell(self):
        out = X.grep(self.src(), query="账龄 分析")
        self.assertEqual([(h["sheet"], h["cell"]) for h in out["hits"]], [("Ageing", "A3")])
        self.assertEqual(X.grep(self.src(), query="账龄 应收")["total"], 0)

    def test_the_tools_are_registered_out_of_the_writers_prompt(self):
        from fdd_utils.agent import tools as T
        for name in ("map", "grep", "stages", "read"):
            self.assertIn(name, T.TOOLS)
            self.assertFalse(T.TOOLS[name].in_prompt, name)
        bad = T.call_tool(SimpleNamespace(source_version="v", stale_reason=lambda: None, log=lambda **k: None, digest=None), "read", {"sheet": "Nope"})
        self.assertEqual(bad.error["code"], "UNKNOWN_SHEET")


BOOKS = sorted(p for p in ROOT.glob("*.xlsx") if "databook" in p.name.lower())


@unittest.skipUnless(BOOKS, "needs a local databook")
class ProbePairing(unittest.TestCase):
    """binding_probe reads a portfolio's entity file with its roll-up, as the app does, and says the roll-up is one (2026-12-05: the first run
    on the company's folder read seven entity files without their Financials and the roll-up as a databook)."""

    def test_an_entity_file_is_paired_with_the_rollup_sheet_of_its_name_and_the_rollup_is_a_line_that_says_so(self):
        import contextlib
        import io
        import shutil
        import tempfile
        from openpyxl import Workbook
        import binding_probe as BP
        tmp = Path(tempfile.mkdtemp(prefix="probe_pairing_"))
        self.addCleanup(shutil.rmtree, tmp, True)
        wb = Workbook()
        wb.active.title = "AlphaFinancials"
        wb.create_sheet("BetaFinancials")
        rollup = tmp / "Demo.Portfolio I.databook. 主表.xlsx"
        wb.save(rollup)
        entity = tmp / "Demo.Portfolio I.Alpha.xlsx"
        Workbook().save(entity)
        targets, rollups = BP.pairing([rollup, entity])
        self.assertEqual(targets, {entity: (rollup, "AlphaFinancials")})
        self.assertEqual(rollups, {rollup})
        out = io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(io.StringIO()):
            BP.main(["--dir", str(tmp)])
        text = out.getvalue()
        self.assertIn("roll-up: its sheets are the Financials of 1 entity file(s) here", text)
        self.assertIn(f"| {entity.name}", text, "the entity file has its line, with its whole name")

    def test_chinese_names_go_to_a_file_on_windows(self):
        # 2026-12-06: binding_probe ... --lines > probe_lines.txt raised UnicodeEncodeError (a redirected stdout is cp1252 there)
        import io
        from unittest import mock
        import binding_probe as BP
        raw = io.BytesIO()
        stream = io.TextIOWrapper(raw, encoding="cp1252")
        with mock.patch.object(sys, "stdout", stream):
            BP._utf8_out()
            print("甲公司 Financials")
            sys.stdout.flush()
        self.assertEqual(raw.getvalue().decode("utf-8").strip(), "甲公司 Financials")


@unittest.skipUnless(BOOKS, "needs a local databook")
class OnTheLocalBooks(unittest.TestCase):
    """S2 on every local book: the adjusted balance of every account is found by a number grep on its own tab, in the stage and the period production
    projected; the columns `stages` reports for that stage hold every column production projected. A tab with no stage row of its own (a roll-forward
    production standardizes before it reads it) is the one exception, and it is said to be one."""

    @classmethod
    def setUpClass(cls):
        import contextlib
        import io
        from fdd_utils.agent.session import SourceSession
        cls.sources = []
        for path in BOOKS:
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                cls.sources.append((path.name, SourceSession.load(str(path))))

    def accounts(self, src):
        from fdd_utils.ai import evidence_contract as ec
        for key, df in src.dfs.items():
            c, sheet = src.contracts.get(key), str(df.attrs.get("source_sheet_name") or "")
            if c is None or not sheet or not c.periods:
                continue
            raw = c.total(c.periods[-1], ec.BASIS_RAW)
            if raw is not None and abs(raw) >= X.MIN_NUMBER:
                yield key, df.attrs, sheet, c.periods[-1], raw

    def test_a_number_grep_finds_each_adjusted_balance_in_the_stage_and_period_production_projected(self):
        from fdd_utils.agent import tools as T
        checked, exceptions = 0, []
        for name, src in self.sources:
            for key, attrs, sheet, latest, raw in self.accounts(src):
                stage = attrs.get("prompt_analysis_stage")
                hits = (T.call_tool(src, "grep", {"number": f"{raw:.2f}", "sheet": sheet, "max_hits": 60}).data or {}).get("hits") or []
                if not X.stage_columns(src, sheet)["blocks"]:
                    exceptions.append((name, key))
                    continue
                checked += 1
                self.assertTrue(any(h["stage"] == stage and h["period"] == latest for h in hits), (name, key, stage, latest, hits[:3]))
        self.assertGreaterEqual(checked, 60)
        self.assertLessEqual(len(exceptions), 2, exceptions)

    def test_stages_holds_every_column_production_projected(self):
        for name, src in self.sources:
            for key, attrs, sheet, latest, raw in self.accounts(src):
                blocks = X.stage_columns(src, sheet)["blocks"]
                if not blocks:
                    continue
                stage = attrs.get("prompt_analysis_stage")
                projected = {int(c["col_idx"]) for c in attrs.get("normalized_columns") or [] if c["stage"] == stage}
                self.assertTrue(any(projected <= {c["col"] for c in b["columns"] if c["stage"] == stage} for b in blocks), (name, key, projected))

    def test_a_read_shows_the_projected_columns_past_the_tenth(self):
        from fdd_utils.agent import tools as T
        name, src = self.sources[0]
        for key, attrs, sheet, latest, raw in self.accounts(src):
            stage = attrs.get("prompt_analysis_stage")
            cols = [int(c["col_idx"]) for c in attrs.get("normalized_columns") or [] if c["stage"] == stage]
            if cols and max(cols) >= 10:
                row = int(src.dfs[key]["__source_row_idx"].iloc[-1]) + 1
                read = T.call_tool(src, "read", {"sheet": sheet, "row": row, "around": 1}).data
                self.assertTrue(any(cell.startswith(X.letter(max(cols))) for r in read["rows"] for cell in r["cells"]), (key, read["columns"]))
                return
        self.skipTest("no account with columns past the tenth on this book")


if __name__ == "__main__":
    unittest.main()
