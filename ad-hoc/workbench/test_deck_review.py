"""What a review of a client deck (2026-12-10, 17 comments in PowerPoint) found and each of which was reproduced before it was changed:
an account whose tab is not an alias of its mapping dropped from the deck with no word; table accounts placed after the ones that follow
them; the sentences under a subtable written black; an income statement whose columns read as dates; statement pages not saying which
statement they are; "Total" under Chinese rows. Synthetic data; the parts that need the template skip without it.

    python ad-hoc/workbench/test_deck_review.py
"""
from __future__ import annotations

import logging
import sys
import unittest
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

from fdd_utils.pptx import build_pptx_structured_payloads  # noqa: E402
from fdd_utils.pptx import helpers as H  # noqa: E402
from fdd_utils.workbook import find_mapping_key, load_mappings, mapping_key_for_account, resolved_mapping_keys  # noqa: E402

TEMPLATE = ROOT / "fdd_utils" / "template.pptx"


def _frame(block_title=None):
    df = pd.DataFrame({"Description": ["x"], "2025-12-31": [1000.0]})
    df.attrs["any_period_nonzero_by_description"] = {"x": True}
    if block_title:
        df.attrs["block_title"] = block_title
    return df


class AccountNotDroppedByItsTabName(unittest.TestCase):
    """A tab called "S&D expenses" resolved to the mapping "Selling cost", and the tab's name is no alias of it: the deck dropped the account."""

    MAPPINGS = {"Selling cost": {"type": "IS", "category": "Expenses", "aliases": ["Selling cost", "Selling and distribution expenses"]}}

    def test_the_resolvers_answer_comes_first(self):
        resolution = {"resolved": {"Selling cost": {"sheet_name": "Tab 7", "mapping_key": "Selling cost"}}}
        self.assertEqual(resolved_mapping_keys(resolution), {"Tab 7": "Selling cost"})
        self.assertIsNone(find_mapping_key("Tab 7", self.MAPPINGS))
        self.assertEqual(mapping_key_for_account("Tab 7", self.MAPPINGS, resolved_mapping_keys(resolution)), "Selling cost")

    def test_the_title_of_the_block_is_the_next_answer(self):
        self.assertEqual(mapping_key_for_account("Tab 7", self.MAPPINGS, None, "Selling and distribution expenses"), "Selling cost")
        self.assertIsNone(mapping_key_for_account("Tab 7", self.MAPPINGS, None, "Something else"))

    def test_a_resolved_key_that_is_no_mapping_is_not_trusted(self):
        self.assertIsNone(mapping_key_for_account("Tab 7", self.MAPPINGS, {"Tab 7": "No such mapping"}))

    def test_the_payload_keeps_the_account_by_either_route(self):
        results = {"Tab 7": {"content": "text"}}
        for kwargs, frame in (({"resolved_keys": {"Tab 7": "Selling cost"}}, _frame()), ({}, _frame("Selling and distribution expenses"))):
            payloads = build_pptx_structured_payloads(results, self.MAPPINGS, dfs={"Tab 7": frame}, **kwargs)
            self.assertEqual([i["account_name"] for i in payloads["IS"]], ["Tab 7"], kwargs)

    def test_an_account_with_no_mapping_is_said_not_skipped_in_silence(self):
        results = {"Tab 7": {"content": "text"}}
        with self.assertLogs("fdd_utils.pptx.exporters", level="WARNING") as seen:
            payloads = build_pptx_structured_payloads(results, self.MAPPINGS, dfs={"Tab 7": _frame()})
        self.assertEqual(payloads, {"BS": [], "IS": []})
        self.assertTrue(any("Tab 7" in line for line in seen.output))

    def test_the_selling_and_distribution_tab_is_known_by_its_own_name(self):
        self.assertEqual(find_mapping_key("S&D expenses", load_mappings()), "Selling cost")


class HeaderPeriods(unittest.TestCase):
    def test_income_statement_columns_are_a_stretch_of_time(self):
        f = H._format_header_period
        self.assertEqual([f(p, True, "IS") for p in ("2023-12-31", "2026-01-31", "2026-03-31")], ["2023年", "2026年1月", "2026年1-3月"])
        self.assertEqual([f(p, False, "IS") for p in ("2023-12-31", "2026-01-31", "2026-03-31")], ["FY23", "1M26", "3M26"])

    def test_balance_sheet_columns_are_dates_as_they_were(self):
        f = H._format_header_period
        self.assertEqual(f("2023-12-31", True, "BS"), "2023年12月31日")
        self.assertEqual(f("2023-12-31", True), "2023年12月31日")
        self.assertEqual(f("2023-12-31", False, "BS"), "2023-12-31")

    def test_a_label_that_is_not_a_date_is_left_alone(self):
        for statement in ("IS", "BS", None):
            self.assertEqual(H._format_header_period("人民币千元", True, statement), "人民币千元")
            self.assertEqual(H._format_header_period("2025年12月31日(年化)", True, statement), "2025年12月31日(年化)")


class TotalLabel(unittest.TestCase):
    def test_the_english_word_for_a_total_is_chinese_in_a_chinese_report(self):
        g = H._localized_total_label
        self.assertEqual([g(x, True) for x in ("Total", "total:", "Subtotal", None, "")], ["合计", "合计", "小计", "合计", "合计"])
        self.assertEqual(g("Total payables", True), "Total payables")        # the sheet's own wording stays
        self.assertEqual(g("Total", False), "Total")
        self.assertEqual(g("", False), "Total")


class ExplanationKeepsItsColours(unittest.TestCase):
    """The sentences under a subtable (the "➢" lines) were all written black, so a refused sentence read as a verified one."""

    REVIEWS = [{"clause": "管理费用增加1.0万元，增幅8.6%。", "category": "hallucination"},
               {"clause": "销售费用保持稳定。", "category": "reasoning"}]

    def test_segments_by_line(self):
        rendered = "➢ 管理费用增加1.0万元，增幅8.6%。\n➢ 销售费用保持稳定。"
        by_line = H._segments_by_line(H._build_clause_segments(rendered, self.REVIEWS))
        self.assertEqual([[c for _t, c in line] for line in by_line], [["data-backed", "hallucination"], ["data-backed", "reasoning"]])
        self.assertEqual(["".join(t for t, _c in line) for line in by_line], rendered.split("\n"))

    def test_a_segment_across_a_line_break_is_kept_in_both_lines(self):
        self.assertEqual(H._segments_by_line([("a\nb", "reasoning"), ("c", "data-backed")]), [[("a", "reasoning")], [("b", "reasoning"), ("c", "data-backed")]])

    @unittest.skipUnless(TEMPLATE.exists(), "no template on this machine")
    def test_the_rendered_runs_carry_the_colours(self):
        from pptx import Presentation
        from pptx.util import Inches
        from fdd_utils.pptx import PowerPointGenerator
        generator = PowerPointGenerator(template_path=str(TEMPLATE), language="chinese")
        generator.load_template()
        slide = generator.presentation.slides[0]
        box = slide.shapes.add_textbox(0, 0, Inches(4), Inches(3))
        generator._append_explanation_to_frame(box.text_frame, "管理费用增加1.0万元，增幅8.6%。\n销售费用保持稳定。", True, 11.0, shape=box,
                                               clause_reviews=self.REVIEWS)
        colours = [[(r.text, str(r.font.color.rgb)) for r in p.runs] for p in box.text_frame.paragraphs if p.runs]
        self.assertEqual(colours, [[("➢ ", "000000"), ("管理费用增加1.0万元，增幅8.6%。", "C8102E")],
                                   [("➢ ", "000000"), ("销售费用保持稳定。", "D55E00")]])
        plain = slide.shapes.add_textbox(0, 0, Inches(4), Inches(3))
        generator._append_explanation_to_frame(plain.text_frame, "销售费用保持稳定。", True, 11.0, shape=plain)
        self.assertEqual({str(r.font.color.rgb) for p in plain.text_frame.paragraphs for r in p.runs}, {"000000"})


@unittest.skipUnless(TEMPLATE.exists(), "no template on this machine")
class DeckOrder(unittest.TestCase):
    """The statement's own order, whichever accounts carry a table: 营业收入 and 营业成本 first came out after the three accounts that follow
    them (税金及附加, 其他利润, 销售及分销费用)."""

    NAMES = ["营业收入", "营业成本", "税金及附加", "其他利润", "销售及分销费用", "管理费用", "财务费用", "营业外收入", "营业外支出", "所得税费用"]

    def plan(self, tabled):
        import fdd_utils.pptx.gen_packing as GP
        from fdd_utils.pptx import PowerPointGenerator

        def table(name):
            rows = [{"label": f"{name}{i}", "values": {"2024-12-31": 100.0 + i, "2025-12-31": 90.0 + i}, "kind": "item"} for i in range(4)]
            return {"rows": rows, "columns": ["2024", "2025"], "periods": ["2024-12-31", "2025-12-31"], "title": name}
        items = []
        for name in self.NAMES:
            df = pd.DataFrame({"a": [1]})
            if name in tabled:
                df.attrs["presentation_detail_table"] = table(name)
            items.append({"account_name": name, "mapping_key": name, "commentary": f"{name}的评述。" * 6, "financial_data": df,
                          "is_chinese": True, "category": "Revenue"})
        original = GP._select_presentation_tables
        GP._select_presentation_tables = lambda candidates, settings=None, totals=None: (list(candidates), [])
        logging.disable(logging.CRITICAL)
        try:
            generator = PowerPointGenerator(template_path=str(TEMPLATE), language="chinese")
            generator.pptx_settings["presentation_tables"] = {"enabled": True}
            generator.load_template()
            generator._table_block_exceeds_every_slot = lambda *a, **k: (False, "")
            prepared = generator._prepare_structured_data_for_slides(items)
            plan = generator._plan_slot_distribution(prepared, max_slides=4, start_slide=5, statement_type="IS", is_chinese_databook=True)
        finally:
            GP._select_presentation_tables = original
            logging.disable(logging.NOTSET)
        placed = [a["mapping_key"] for _s, _slot, accounts in plan for a in accounts]
        seen = []
        for key in placed:                                   # an account cut across two columns is listed once, where it first appears
            if key not in seen:
                seen.append(key)
        return seen

    def test_every_account_is_placed_in_the_statements_order(self):
        for tabled in ({"营业收入", "营业成本", "管理费用"}, {"营业收入"}, {"管理费用"}, {"营业成本", "财务费用"}, {"所得税费用"}, set(),
                       {"其他利润", "销售及分销费用"}, set(self.NAMES)):
            self.assertEqual(self.plan(tabled), self.NAMES, sorted(tabled))


@unittest.skipUnless(TEMPLATE.exists(), "no template on this machine")
class StatementPages(unittest.TestCase):
    def generator(self, chinese):
        from fdd_utils.pptx import PowerPointGenerator
        generator = PowerPointGenerator(template_path=str(TEMPLATE), language="chinese" if chinese else "english")
        generator.load_template()
        generator._is_chinese_mode = chinese
        return generator

    def shapes(self, slide):
        title = next(s for s in slide.shapes if s.name == "projTitle")
        labels = [s for s in slide.shapes if s.name.startswith("Text-commentary")]
        return title, labels

    def test_each_statement_page_says_which_statement_it_is(self):
        """Chinese: the entity fits the template's 32pt title. English: whether it fits depends on the template's title box, so both pages must
        take the same form (with the entity or without), and the band says the statement either way."""
        for chinese in (True, False):
            generator = self.generator(chinese)
            slides = list(generator.presentation.slides)
            generator._statement_slides = {"BS": slides[:1], "IS": slides[4:5]}
            generator.label_statement_slides("甲项目" if chinese else "Alpha")
            got = {statement: (self.shapes(group[0])[0].text_frame.text, self.shapes(group[0])[1][0].text_frame.text)
                   for statement, group in generator._statement_slides.items()}
            if chinese:
                self.assertEqual(got, {"BS": ("财务概览 - 资产负债表（甲项目）", "资产负债表概览"), "IS": ("财务概览 - 利润表（甲项目）", "利润表概览")})
                continue
            self.assertEqual(got["BS"][1], "Balance sheet overview")
            self.assertEqual(got["IS"][1], "Income statement overview")
            with_entity = got["BS"][0].endswith("(Alpha)")
            self.assertEqual(got["BS"][0], "Financial Overview - Balance Sheet" + (" (Alpha)" if with_entity else ""))
            self.assertEqual(got["IS"][0], "Financial Overview - Income Statement" + (" (Alpha)" if with_entity else ""))

    def test_a_long_entity_name_that_does_not_fit_drops_out_of_the_title_on_every_page(self):
        generator = self.generator(False)
        slides = list(generator.presentation.slides)
        generator._statement_slides = {"BS": slides[:1], "IS": slides[4:5]}
        generator.label_statement_slides("Alpha Logistics Park Holding Company Limited")
        texts = [self.shapes(slide)[0].text_frame.text for group in generator._statement_slides.values() for slide in group]
        self.assertEqual(texts, ["Financial Overview - Balance Sheet", "Financial Overview - Income Statement"])

    def test_a_slide_of_no_statement_is_left_as_it_was(self):
        generator = self.generator(True)
        slides = list(generator.presentation.slides)
        before = self.shapes(slides[2])[0].text_frame.text
        generator._statement_slides = {"BS": slides[:1]}
        generator.label_statement_slides("甲项目")
        self.assertEqual(self.shapes(slides[2])[0].text_frame.text, before)


if __name__ == "__main__":
    unittest.main(verbosity=2)
