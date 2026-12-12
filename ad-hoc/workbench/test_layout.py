"""agent/layout.py: reading which column of a tab is the item and which the category, what describe_account says, and what applying one does.

    python ad-hoc/workbench/test_layout.py

Most of it runs on small frames built here. The last class opens a real workbook and applies a reading end to end (the version moves, the
labels carry the counterparty, the figures and the checks stay, taking the reading back restores everything); it is skipped when there is
no workbook with an account that has two readable text columns: name one in FDD_LAYOUT_WORKBOOK, or leave a databook in the repo folder.
"""
from __future__ import annotations

import contextlib
import io
import json
import os
import sys
import unittest
from pathlib import Path
from unittest import mock

import pandas as pd

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(HERE))

from fdd_utils.agent import layout as LY  # noqa: E402


def raw_tab() -> pd.DataFrame:
    """A tab as pandas reads it with header=None: the category in B, the counterparty in C, the figures from D."""
    return pd.DataFrame([
        ["返回", None, None, None, None],
        [None, "应付账款", None, None, None],
        ["分类", "人民币千元", "供应商", "2023年12月31日", "2024年12月31日"],
        [None, "设计费", "甲设计院", 10, 20],
        [None, "设计费", "乙设计院", 5, 5],
        [None, "工程款", "丙建设", 100, 120],
        [None, None, "丁建设", 40, 50],                     # a category written once over its block is blank below it
        [None, "工程款", "甲设计院", 1, 2],
        [None, "合计", None, 156, 197],
    ], dtype=object)


class Letters(unittest.TestCase):
    def test_columns_are_letters_both_ways(self):
        self.assertEqual([LY.letter(i) for i in (0, 2, 25, 26, 27)], ["A", "C", "Z", "AA", "AB"])
        self.assertEqual([LY.index_of(x) for x in ("A", "c", "Z", "AA", "AB")], [0, 2, 25, 26, 27])
        for bad in ("", "1", "C1", "-"):
            with self.assertRaises(ValueError):
                LY.index_of(bad)

    def test_a_reading_is_cleaned_and_one_without_an_item_is_nothing(self):
        self.assertEqual(LY.clean_layout({"item_col": " c ", "category_col": "b"}), {"item_col": "C", "category_col": "B"})
        self.assertEqual(LY.clean_layout({"item_col": "C", "category_col": ""}), {"item_col": "C"})
        self.assertIsNone(LY.clean_layout({"category_col": "B"}))
        self.assertIsNone(LY.clean_layout(None))
        self.assertEqual(LY.clean_overrides({"应付账款": {"item_col": "c"}, "x": {}, "": {"item_col": "A"}}), {"应付账款": {"item_col": "C"}})


class Relabelling(unittest.TestCase):
    def test_category_and_item_become_one_label_on_the_rows_that_carry_figures(self):
        labels, target = LY.labels_for(raw_tab(), {"item_col": "C", "category_col": "B"})
        self.assertEqual(target, 1)
        self.assertEqual(labels, {3: "设计费-甲设计院", 4: "设计费-乙设计院", 5: "工程款-丙建设", 6: "工程款-丁建设", 7: "工程款-甲设计院"})

    def test_the_header_and_the_total_keep_what_they_say_and_the_copy_is_the_only_thing_changed(self):
        raw = raw_tab()
        out = LY.apply_layout(raw, {"item_col": "C", "category_col": "B"})
        self.assertEqual(raw.iat[3, 1], "设计费")                              # the cells the extractor cached are not touched
        self.assertEqual(out.iat[3, 1], "设计费-甲设计院")
        self.assertEqual((out.iat[2, 1], out.iat[8, 1]), ("人民币千元", "合计"))
        self.assertTrue(raw.drop(columns=[1]).equals(out.drop(columns=[1])), "only the label column moves")
        self.assertIs(LY.apply_layout(raw, None), raw)

    def test_an_item_alone_is_the_label_and_a_number_is_not_an_item(self):
        labels, _ = LY.labels_for(raw_tab(), {"item_col": "C"})
        self.assertEqual(labels[3], "甲设计院")
        raw = raw_tab()
        raw.iat[3, 2] = 12345
        self.assertNotIn(3, LY.labels_for(raw, {"item_col": "C", "category_col": "B"})[0])

    def test_the_decks_own_rule_turns_those_labels_into_headings(self):
        from fdd_utils.pptx.helpers import _group_plan_rows_by_category
        labels, _ = LY.labels_for(raw_tab(), {"item_col": "C", "category_col": "B"})
        plan = _group_plan_rows_by_category([{"kind": "data", "label": t, "values": {}} for t in labels.values()])
        self.assertEqual([e["kind"] for e in plan], ["group", "grouped", "grouped", "group", "grouped", "grouped", "grouped"])
        self.assertEqual([e["label"] for e in plan if e["kind"] == "group"], ["设计费", "工程款"])


class Stub:
    """Enough of a SourceSession for describe_account and propose_layout."""
    def __init__(self):
        self.dfs = {"应付账款": pd.DataFrame({"应付账款": ["设计费", "设计费", "工程款", "工程款", "工程款", "合计"], "__source_row_idx": [3, 4, 5, 6, 7, 8],
                                              "2023-12-31": [10.0, 5.0, 100.0, 40.0, 1.0, 156.0], "2024-12-31": [20.0, 5.0, 120.0, 50.0, 2.0, 197.0]})}
        self.dfs["应付账款"].attrs.update(source_sheet_name="应付账款")
        self.contracts = {"应付账款": object()}
        self.load_params = {}
        self.resolution = {"resolved": {"AP": {"sheet_name": "应付账款", "resolution_method": "alias", "score": 90, "matched_alias": "应付账款"}}}
        self.workbook_path = "unused.xlsx"
        self.proposals = {}

    def resolve_account(self, name):
        return name if name in self.dfs else None


class Describing(unittest.TestCase):
    def setUp(self):
        patch = mock.patch.object(LY, "_raw_of", lambda session, df: ("应付账款", raw_tab()))
        patch.start()
        self.addCleanup(patch.stop)
        self.session = Stub()

    def test_it_names_the_label_column_the_text_column_the_repeats_and_the_suggestion(self):
        d = LY.describe_account(self.session, "应付账款")
        roles = {c["col"]: c["role"] for c in d["columns"]}
        self.assertEqual((roles["B"], roles["C"], roles["D"]), ("label (read by the extractor)", "text", "figures"))
        self.assertEqual([(r["label"], r["times"]) for r in d["repeated_labels"]], [("工程款", 3), ("设计费", 2)])
        self.assertEqual(d["suggestion"], {"item_col": "C", "category_col": "B"})
        self.assertTrue(d["tie"]["ties"])
        self.assertEqual(d["mapping"]["method"], "alias")

    def test_shape_mode_names_nothing_from_the_workbook(self):
        text = json.dumps(LY.describe_account(self.session, "应付账款", shape=True), ensure_ascii=False)
        for word in ("设计费", "工程款", "甲设计院", "供应商", "人民币千元"):
            self.assertNotIn(word, text)
        self.assertEqual(json.loads(text)["suggestion"], {"item_col": "C", "category_col": "B"})

    def test_a_label_column_that_does_not_repeat_gets_no_suggestion(self):
        raw = raw_tab()
        for r, name in zip(range(3, 8), "ABCDE"):
            raw.iat[r, 1] = f"项目{name}"
        self.session.dfs["应付账款"]["应付账款"] = ["项目A", "项目B", "项目C", "项目D", "项目E", "合计"]
        with mock.patch.object(LY, "_raw_of", lambda session, df: ("应付账款", raw)):
            self.assertIsNone(LY.describe_account(self.session, "应付账款")["suggestion"])

    def test_a_proposal_shows_the_labels_and_changes_no_figure(self):
        p = LY.propose_layout(self.session, "应付账款", "c", "b")
        self.assertEqual((p["rows_relabelled"], p["headings"], p["categories"]), (5, 2, 2))
        self.assertEqual((p["repeated_before"], p["repeated_after"]), (2, 0))
        self.assertFalse(p["figures_changed"])
        self.assertEqual(p["preview"][0], {"excel_row": 4, "was": "设计费", "becomes": "设计费-甲设计院"})

    def test_a_proposal_that_gives_no_label_or_names_no_account_is_refused(self):
        with self.assertRaises(ValueError):
            LY.propose_layout(self.session, "应付账款", "D", "B")                 # D holds figures, not text
        with self.assertRaises(ValueError):
            LY.propose_layout(self.session, "不存在", "C", "B")


class ReportView(unittest.TestCase):
    """The ready-made block of a tab that the deck's table is drawn from: where it is, and which of its rows are headings."""

    def block(self):
        raw = pd.DataFrame([[None] * 8 for _ in range(12)], dtype=object)
        rows = [(2, ["示意性调整后应付账款", "2023年", "2024年", None]), (3, ["甲公司", 10, 20, None]), (4, ["乙公司", 5, 6, None]),
                (5, ["其他应付", None, None, None]), (6, ["甲公司", 1, 2, None]), (7, ["丙公司", 3, 4, None]), (8, ["合计", 19, 32, None]), (9, ["不属于表", 1, 1, None])]
        for r, cells in rows:
            for i, v in enumerate(cells):
                raw.iat[r, 4 + i] = v
        df = pd.DataFrame({"x": [1]})
        df.attrs["presentation_detail_table"] = {"header_row": 2, "label_col": 4, "periods": ["2023-12-31", "2024-12-31"], "tie_status": "ties",
                                                 "title": "示意性调整后应付账款", "rows": [{"label": "甲公司"}] * 4}
        return df, raw

    def test_headings_and_runs_are_found_between_the_header_and_the_total(self):
        df, raw = self.block()
        v = LY.report_view(df, raw)
        self.assertEqual((v["header_row"], v["label_col"], v["last_row_read"], v["headings_in_the_source"]), (3, "E", 9, 1))
        self.assertEqual([(r["rows"], r["pattern"], bool(r.get("heading"))) for r in v["runs"]],
                         [([3, 3], "TTT..", False), ([4, 5], "TNN..", False), ([6, 6], "T....", True), ([7, 9], "TNN..", False)])
        self.assertEqual(v["runs"][2]["text"], "其他应付")

    def test_shape_mode_names_no_title_and_no_heading(self):
        df, raw = self.block()
        text = json.dumps(LY.report_view(df, raw, shape=True), ensure_ascii=False)
        for word in ("其他应付", "示意性", "甲公司"):
            self.assertNotIn(word, text)
        self.assertIn("heading 1", text)

    def test_an_account_without_such_a_block_has_none(self):
        df, raw = self.block()
        self.assertIsNone(LY.report_view(pd.DataFrame({"x": [1]}), raw))


class BlockHeadings(unittest.TestCase):
    """The tab's ready-made block has heading rows (text, no figure) over its items; the extractor reads the block without them. The reading
    block_headings puts each heading in front of the items under it."""

    def test_the_labels_under_each_heading_take_it_and_nothing_else_moves(self):
        raw = pd.DataFrame([[None] * 8 for _ in range(12)], dtype=object)
        for r, cells in [(2, ["标题", "2023年", "2024年"]), (3, ["甲类", None, None]), (4, ["a", 1, 2]), (5, ["b", 3, 4]), (6, ["乙类", None, None]),
                         (7, ["c", 5, 6]), (8, ["d", 7, 8]), (9, ["合计", 16, 20])]:
            for i, v in enumerate(cells):
                raw.iat[r, 4 + i] = v
        table = {"header_row": 2, "label_col": 4, "periods": ["2023-12-31", "2024-12-31"]}
        self.assertEqual(LY.block_heading_labels(raw, table), {4: "甲类-a", 5: "甲类-b", 7: "乙类-c", 8: "乙类-d"})
        out = LY.apply_layout(raw, {"block_headings": True}, probe=lambda frame: table)
        self.assertEqual([out.iat[r, 4] for r in range(2, 10)], ["标题", "甲类", "甲类-a", "甲类-b", "乙类", "乙类-c", "乙类-d", "合计"])
        self.assertEqual(raw.iat[4, 4], "a", "the cells read from the file are not touched")
        self.assertTrue(raw.drop(columns=[4]).equals(out.drop(columns=[4])))
        self.assertIs(LY.apply_layout(raw, {"block_headings": True}), raw, "without a probe there is no block to find")

    def test_a_reading_may_be_either_or_both_and_one_that_says_neither_is_nothing(self):
        self.assertEqual(LY.clean_layout({"block_headings": True}), {"block_headings": True})
        self.assertEqual(LY.clean_layout({"item_col": "c", "block_headings": 1}), {"item_col": "C", "block_headings": True})
        self.assertIsNone(LY.clean_layout({"block_headings": False, "category_col": "B"}))

    def test_on_a_real_book_whose_block_is_given_two_headings(self):
        import tempfile
        from openpyxl import load_workbook
        from fdd_utils.pptx.helpers import _group_plan_rows_by_category
        found = None
        for path in real_book():
            try:
                work = OnARealBook().open(path)
            except Exception:                                              # noqa: BLE001
                continue
            for key, df in work.source.dfs.items():
                t = df.attrs.get("presentation_detail_table") or {}
                if len(t.get("rows") or []) >= 4 and t.get("header_row") is not None:
                    found = (path, key, t)
                    break
            if found:
                break
        if not found:
            self.skipTest("no workbook with an account whose tab carries a ready-made block of four rows or more")
        path, key, t = found
        sheet = work.source.dfs[key].attrs["source_sheet_name"]
        wb = load_workbook(path)
        ws = wb[sheet]
        top, left, width = int(t["header_row"]) + 2, int(t["label_col"]) + 1, len(t["periods"]) + 1
        block = []
        r = top
        while True:
            line = [ws.cell(r, left + j).value for j in range(width)]
            block.append(line)
            if str(line[0] or "").strip() in ("合计", "总计", "Total", "total") or r > top + 60:
                break
            r += 1
        below = [[ws.cell(top + len(block) + i, left + j).value for j in range(width)] for i in range(2)]      # what sits under the total moves down too
        if any(ws.cell(top + len(block) + 2 + i, left + j).value is not None for i in range(2) for j in range(width)):
            self.skipTest("the rows under the block are not free")
        items, total = block[:-1], block[-1]
        for i in range(len(block) + 4):
            for j in range(width):
                ws.cell(top + i, left + j).value = None
        seq = [["HEADING A"] + [None] * (width - 1)] + items[:2] + [["HEADING B"] + [None] * (width - 1)] + items[2:] + [total] + below
        for i, line in enumerate(seq):
            for j, v in enumerate(line):
                ws.cell(top + i, left + j).value = v
        fixture = os.path.join(tempfile.mkdtemp(prefix="block_"), "block.xlsx")
        wb.save(fixture)
        work = OnARealBook().open(fixture)
        rows = lambda: [x["label"] for x in work.source.dfs[key].attrs["presentation_detail_table"]["rows"]]     # noqa: E731
        sums = lambda: sorted((p, round(sum(float(x["values"].get(p) or 0) for x in work.source.dfs[key].attrs["presentation_detail_table"]["rows"]), 2))
                              for p in t["periods"])                                                           # noqa: E731
        was_labels, was_sums = rows(), sums()
        self.assertFalse(any(x.startswith("HEADING") for x in was_labels), "as read, the headings are dropped on the way")
        d = LY.describe_account(work.source, key, rows=5)
        self.assertEqual(d["report_view"]["headings_in_the_source"], 2)
        self.assertTrue((d["suggestion"] or {}).get("block_headings"))
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            work.set_layout(key, block_headings=True)
        now = rows()
        self.assertEqual(len(now), len(was_labels))
        self.assertEqual([x.split("-", 1)[0] for x in now[:2]], ["HEADING A"] * 2)
        self.assertTrue(all(x.startswith("HEADING B-") for x in now[2:]))
        self.assertEqual(sums(), was_sums, "the figures are the figures")
        plan = _group_plan_rows_by_category([{"kind": "data", "label": x, "values": {}} for x in now])
        self.assertEqual([e["label"] for e in plan if e["kind"] == "group"], ["HEADING A", "HEADING B"])


class Registered(unittest.TestCase):
    def test_the_agent_has_both_tools_and_neither_applies_anything(self):
        from fdd_utils.agent import tools as T
        self.assertEqual(list(T.TOOLS["propose_layout"].args), ["account", "item_col", "category_col", "block_headings"])
        self.assertIn("applies nothing", T.TOOLS["propose_layout"].help)
        self.assertEqual(T.TOOLS["describe_account"].args["account"]["required"], True)
        self.assertFalse(hasattr(T, "set_layout"), "no tool applies a reading: only a person does, through WorkSession.set_layout")


def real_book():
    for path in [os.environ.get("FDD_LAYOUT_WORKBOOK")] + sorted(str(p) for p in ROOT.glob("*.xlsx")):
        if path and os.path.exists(path):
            yield path


_FOUND = {}


def find_reading():
    """(workbook, account, suggested reading) of the first workbook with an account whose label column repeats beside a text column that
    does not; None when there is none. Looked for once."""
    if "x" not in _FOUND:
        _FOUND["x"] = None
        for path in real_book():
            try:
                work = OnARealBook().open(path)
            except Exception:                                              # noqa: BLE001 -- a workbook in the folder that is not a databook
                continue
            for key in work.source.contracts:
                if key in work.source.dfs:
                    suggestion = LY.describe_account(work.source, key, rows=3)["suggestion"]
                    if suggestion:
                        _FOUND["x"] = (path, key, suggestion)
                        break
            if _FOUND["x"]:
                break
    return _FOUND["x"]


class OnARealBook(unittest.TestCase):
    def open(self, path):
        import entity_trial
        from fdd_utils.agent import book as B
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            return B.open_book(path, model=entity_trial.ScriptedWriter("flash"), model_name="scripted-flash")

    def test_a_proposal_read_ahead_is_what_applying_it_gives_and_the_book_is_not_read_again(self):
        found = find_reading()
        if not found:
            self.skipTest("no workbook with an account whose label column repeats beside a text column that does not")
        from unittest import mock
        from fdd_utils.agent.session import SourceSession
        path, key, s = found
        work = self.open(path)
        self.assertFalse(work.source.prepare_reading(key, {"item_col": s["item_col"]}, "x"), "nothing is read ahead until a person is waiting")
        work.source.prefetch_readings = True
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            work.propose_layout(key, s["item_col"], s["category_col"])
        ahead = work.source._prepared[key]
        ahead["thread"].join()
        self.assertIsNone(ahead["error"])
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            with mock.patch.object(SourceSession, "load", side_effect=AssertionError("the book was read again")):
                result = work.set_layout(key, s["item_col"], s["category_col"])
        self.assertTrue(result["ok"], result)
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            plain = SourceSession.load(**work.source.load_params)
        self.assertEqual(work.source.source_version, plain.source_version, "the same reading as the plain one")
        self.assertEqual([str(x) for x in work.source.dfs[key].iloc[:, 0]], [str(x) for x in plain.dfs[key].iloc[:, 0]])
        self.assertEqual(work.source._prepared, {}, "what was read ahead is used once")
        # a reading that is not the one proposed is read the plain way
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            work.clear_layout(key)
            work.propose_layout(key, s["item_col"], s["category_col"])
            work.source._prepared[key]["thread"].join()
            with mock.patch.object(SourceSession, "load", side_effect=SourceSession.load) as load:
                work.set_layout(key, s["item_col"], "")
        self.assertEqual(load.call_count, 1)

    def test_autoapply_reads_a_real_tab_the_way_a_person_pressing_apply_would(self):
        found = find_reading()
        if not found:
            self.skipTest("no workbook with an account whose label column repeats beside a text column that does not")
        from fdd_utils.agent import harness as HN
        path, key, s = found
        work = self.open(path)
        work.source.harness = frozenset({"autoapply"})
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            work.propose_layout(key, s["item_col"], s["category_col"])
            before = HN.contract_totals(work.source)
            result = HN.autoapply(work, key)
        self.assertEqual(result.get("applied"), True, result)
        self.assertEqual(list(work.layout_overrides.values()), [s])
        self.assertEqual(HN.contract_totals(work.source), before, "the totals of every account are what they were")

    def test_applying_a_reading_moves_the_labels_and_nothing_else_and_taking_it_back_restores_them(self):
        found = find_reading()
        if not found:
            self.skipTest("no workbook with an account whose label column repeats beside a text column that does not")
        path, key, s = found
        work = self.open(path)
        contract = work.source.contracts[key]
        figures = lambda c: sorted((f["period"], round(float(f["value"]), 2)) for f in c.facts if f.get("role") == "component")     # noqa: E731
        checks = lambda c: sorted((x["period"], x["kind"], x["status"]) for x in c.checks)                                          # noqa: E731
        version, labels, before_figures, before_checks = work.source.source_version, [str(x) for x in work.source.dfs[key].iloc[:, 0]], figures(contract), checks(contract)
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            proposal = work.propose_layout(key, s["item_col"], s["category_col"])
            self.assertEqual(work.layout_overrides, {}, "a proposal applies nothing")
            work.set_layout(key, s["item_col"], s["category_col"])
        self.assertNotEqual(work.source.source_version, version)
        self.assertEqual(list(work.layout_overrides.values()), [s])
        self.assertNotIn(key, work.source.proposals)
        after = work.source.contracts[key]
        self.assertEqual(figures(after), before_figures, "the figures are the figures")
        self.assertEqual(checks(after), before_checks, "and so are the checks")
        self.assertLess(len(proposal["preview"]) and proposal["repeated_after"], max(proposal["repeated_before"], 1))
        self.assertTrue(any("-" in str(f.get("line")) for f in after.facts if f.get("role") == "component"), "the lines now carry the item")
        self.assertIn("layout_overrides", json.dumps(work.source.load_params))
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            work.clear_layout(key)
        self.assertEqual(work.source.source_version, version)
        self.assertEqual([str(x) for x in work.source.dfs[key].iloc[:, 0]], labels)


class LayoutPass(unittest.TestCase):
    """agent.autoapply_wide (2026-12-12): before a whole book is written every tab is read for a better layout; Python's suggestion, or the agent's choice of
    the two columns when a tab repeats its labels and Python has none; held by the repeated labels coming down and by every account's totals after it."""

    COLUMNS = [{"col": "B", "header": "分类", "text_rows": 5, "number_rows": 0, "distinct_text": 2, "role": "label (read by the extractor)", "examples": ["设计费", "工程款"]},
               {"col": "C", "header": "供应商", "text_rows": 5, "number_rows": 0, "distinct_text": 4, "role": "text", "examples": ["甲设计院"]}]
    REPEATED = [{"label": "设计费", "times": 2, "excel_rows": [4, 5]}, {"label": "工程款", "times": 2, "excel_rows": [6, 8]}]

    def described(self, suggestion=None, repeated=None, in_force=None, columns=None):
        return {"account": "A", "sheet": "S", "rows_read": 5, "layout_in_force": in_force, "columns": self.COLUMNS if columns is None else columns,
                "repeated_labels": self.REPEATED if repeated is None else repeated, "rows": [{"excel_row": 4, "label": "设计费"}], "suggestion": suggestion}

    @staticmethod
    def proposal(before=2, after=0, rows=5):
        return {"layout": {"item_col": "C", "category_col": "B"}, "figures_changed": False, "rows_relabelled": rows, "headings": 1,
                "repeated_before": before, "repeated_after": after, "total_ties_before": {"checked": True, "ties": False}}

    def work(self, reply=None, moved=False):
        from types import SimpleNamespace
        source = SimpleNamespace(harness=frozenset(), source_version="abc", book_state=None, proposals={},
                                 contracts={"A": SimpleNamespace(facts=[{"role": "total", "period": "p", "basis": "b", "value": 100.0}])})
        calls = {"set": [], "clear": 0, "asked": []}
        original = dict(source.contracts)

        def set_layout(key, item_col="", category_col="", block_headings=False):
            calls["set"].append((item_col, category_col))
            source.proposals.pop(key, None)
            if moved:
                source.contracts = {"A": SimpleNamespace(facts=[{"role": "total", "period": "p", "basis": "b", "value": 101.0}])}
            return {"ok": True}

        def clear_layout(key):
            calls["clear"] += 1
            source.contracts = dict(original)
            return {"ok": True}

        def call_as(role, system, user, max_tokens, purpose):
            calls["asked"].append((role, purpose, user))
            return {"content": reply if isinstance(reply, str) else json.dumps(reply)}
        router = SimpleNamespace(call_as=call_as)
        return SimpleNamespace(source=source, set_layout=set_layout, clear_layout=clear_layout, _router=lambda: router), calls

    def run_with(self, work, described, proposal):
        from fdd_utils.agent import layout_pass as LP
        with mock.patch.object(LY, "describe_account", return_value=described), mock.patch.object(LY, "propose_layout", return_value=proposal):
            return LP.run(work, ["A"])

    def test_a_suggestion_of_python_is_applied_without_the_harness_and_without_the_tab_tying(self):
        work, calls = self.work()
        out = self.run_with(work, self.described({"item_col": "C", "category_col": "B"}), self.proposal())
        self.assertEqual(out["A"]["applied"], True, out)
        self.assertEqual(out["A"]["by"], "python")
        self.assertEqual(calls["set"], [("C", "B")])
        self.assertEqual(calls["asked"], [], "Python had a suggestion: nobody is asked")

    def test_a_reading_after_which_a_total_moved_is_taken_back(self):
        work, calls = self.work(moved=True)
        out = self.run_with(work, self.described({"item_col": "C", "category_col": "B"}), self.proposal())
        self.assertEqual((out["A"]["applied"], out["A"].get("reverted")), (False, True))
        self.assertEqual((len(calls["set"]), calls["clear"]), (1, 1))
        self.assertEqual(work.source.contracts["A"].facts[0]["value"], 100.0)

    def test_with_repeated_labels_and_no_suggestion_the_agent_chooses_the_columns_and_python_holds_it(self):
        work, calls = self.work(reply={"item_col": "c", "category_col": "B", "why": "suppliers differ row by row"})
        out = self.run_with(work, self.described(None), self.proposal(before=2, after=0))
        self.assertEqual((out["A"]["applied"], out["A"]["by"]), (True, "agent"))
        self.assertEqual(calls["set"], [("C", "B")])
        self.assertEqual(calls["asked"][0][:2], ("primary", "layout"))
        self.assertIn("REPEATED LABELS", calls["asked"][0][2])

    def test_a_choice_that_does_not_take_the_repeats_down_is_not_applied(self):
        work, calls = self.work(reply={"item_col": "B", "category_col": ""})
        out = self.run_with(work, self.described(None), self.proposal(before=2, after=2))
        self.assertEqual(out["A"]["applied"], False)
        self.assertIn("repeated labels", out["A"]["why"])
        self.assertEqual(calls["set"], [])

    def test_a_column_that_gives_no_label_is_python_refusing_the_agents_reading(self):
        from fdd_utils.agent import layout_pass as LP
        work, calls = self.work(reply={"item_col": "Z", "category_col": ""})
        with mock.patch.object(LY, "describe_account", return_value=self.described(None)), \
                mock.patch.object(LY, "propose_layout", side_effect=ValueError("column Z gives no label")):
            out = LP.run(work, ["A"])
        self.assertEqual((out["A"]["applied"], out["A"]["by"]), (False, "agent"))
        self.assertEqual(calls["set"], [])

    def test_none_is_an_answer_and_a_model_that_fails_is_not_a_failure_of_the_book(self):
        work, calls = self.work(reply={"none": True, "why": "no column differs"})
        self.assertEqual(self.run_with(work, self.described(None), self.proposal())["A"]["applied"], False)
        self.assertEqual(calls["set"], [])
        work, calls = self.work(reply="not json at all")
        self.assertEqual(self.run_with(work, self.described(None), self.proposal())["A"]["applied"], False)
        work, _ = self.work()
        work._router = lambda: (_ for _ in ()).throw(RuntimeError("no model"))
        self.assertEqual(self.run_with(work, self.described(None), self.proposal())["A"]["applied"], False)

    def test_a_tab_that_needs_nothing_is_not_looked_at_and_costs_no_call(self):
        for described in (self.described(None, repeated=[]), self.described(None, repeated=self.REPEATED[:1]),
                          self.described({"item_col": "C", "category_col": "B"}, in_force={"item_col": "C"}), self.described(None, columns=[])):
            work, calls = self.work(reply={"item_col": "C"})
            self.assertEqual(self.run_with(work, described, self.proposal()), {}, described)
            self.assertEqual((calls["set"], calls["asked"]), ([], []))

    def test_a_reading_taken_back_is_not_tried_again_and_the_flag_is_off_by_default(self):
        from fdd_utils.agent import flag as F
        self.assertFalse(F.autoapply_wide({}))
        self.assertTrue(F.autoapply_wide({"agent": {"autoapply_wide": True}}))
        work, calls = self.work(moved=True)
        self.run_with(work, self.described({"item_col": "C", "category_col": "B"}), self.proposal())
        out = self.run_with(work, self.described({"item_col": "C", "category_col": "B"}), self.proposal())
        self.assertEqual(len(calls["set"]), 1, "the second pass finds the account in the skipped list")
        self.assertFalse(out["A"]["applied"])


class OnARealBookWide(unittest.TestCase):
    def test_the_pass_reads_a_real_tab_with_pythons_suggestion_and_no_total_moves(self):
        found = find_reading()
        if not found:
            self.skipTest("no workbook with an account whose label column repeats beside a text column that does not")
        from fdd_utils.agent import harness as HN
        from fdd_utils.agent import layout_pass as LP
        path, key, s = found
        work = OnARealBook().open(path)
        before = HN.contract_totals(work.source)
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            out = LP.run(work, [key])
        self.assertEqual((out[key]["applied"], out[key]["by"]), (True, "python"), out)
        self.assertEqual(list(work.layout_overrides.values()), [s])
        self.assertEqual(HN.contract_totals(work.source), before, "the totals of every account are what they were")


class ThroughTheTools(unittest.TestCase):
    def test_the_agent_looks_and_proposes_through_its_tools_and_nothing_is_applied(self):
        from fdd_utils.agent import tools as T
        found = find_reading()
        if not found:
            self.skipTest("no workbook with an account whose label column repeats beside a text column that does not")
        path, key, _ = found
        work = OnARealBook().open(path)
        look = T.call_tool(work.source, "describe_account", {"account": key, "rows": 5, "shape": True})
        self.assertTrue(look.ok, look.error)
        s = look.data["suggestion"]
        proposed = T.call_tool(work.source, "propose_layout", {"account": key, "item_col": s["item_col"], "category_col": s["category_col"]})
        self.assertTrue(proposed.ok, proposed.error)
        self.assertIn(key, work.source.proposals)
        self.assertEqual(work.layout_overrides, {}, "a tool proposes; a person applies")
        bad = T.call_tool(work.source, "propose_layout", {"account": key, "item_col": "1"})
        self.assertFalse(bad.ok)
        self.assertEqual(bad.error["code"], "BAD_ARGS")
        self.assertFalse(T.call_tool(work.source, "describe_account", {"account": "no such account"}).ok)


class InThePanel(unittest.TestCase):
    """The agent workbench: pick the account, preview the reading the page suggests, apply it, take it back. No model is called."""

    def test_preview_apply_and_take_back_through_the_page(self):
        from streamlit.testing.v1 import AppTest
        from test_agent_panel import app
        found = find_reading()
        if not found:
            self.skipTest("no workbook with an account whose label column repeats beside a text column that does not")
        path, key, _ = found
        work = OnARealBook().open(path)
        at = AppTest.from_function(app, kwargs={"work": work, "path": path}, default_timeout=60).run()
        at.button(key="agent_start").click().run()
        self.assertFalse(at.exception, at.exception)
        at.selectbox(key="agent_layout_account").select(key).run()
        self.assertTrue(any("stand on several rows" in w.value for w in at.warning), "the page says the repeated labels cannot be told apart")
        calls = getattr(work.model, "calls", 0)
        at.button(key=f"agent_layout_preview_{key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertIn(key, work.source.proposals)
        self.assertEqual(work.layout_overrides, {}, "previewing applies nothing")
        at.button(key=f"agent_layout_apply_{key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(len(work.layout_overrides), 1)
        self.assertEqual(at.session_state["layout_overrides"], work.layout_overrides, "the app keeps it, so the next whole-book run in this tab reads the tab the same way")
        self.assertNotIn(key, work.source.proposals)
        self.assertTrue(any("Write the account again" in x.value or "read with item" in x.value for x in at.success), [x.value for x in at.success])
        self.assertEqual(getattr(work.model, "calls", 0), calls, "reading a tab differently is not a model call")
        at.button(key=f"agent_layout_clear_{key}").click().run()
        self.assertFalse(at.exception, at.exception)
        self.assertEqual(work.layout_overrides, {})
        self.assertEqual(at.session_state["layout_overrides"], {})


if __name__ == "__main__":
    unittest.main()
