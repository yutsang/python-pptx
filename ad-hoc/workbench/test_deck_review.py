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

    def test_the_resolvers_answer_fills_what_the_name_does_not(self):
        resolution = {"resolved": {"Selling cost": {"sheet_name": "Tab 7", "mapping_key": "Selling cost"}}}
        self.assertEqual(dict(resolved_mapping_keys(resolution)), {"Tab 7": "Selling cost"})
        self.assertIsNone(find_mapping_key("Tab 7", self.MAPPINGS))
        self.assertEqual(mapping_key_for_account("Tab 7", self.MAPPINGS, resolved_mapping_keys(resolution)), "Selling cost")

    def test_a_tabs_own_name_beats_the_resolvers_guess(self):
        """A review found the resolver filing "Deferred income" (a key of its own) under another account; the deck matched it by name before
        the resolver was used for it, and still does."""
        mappings = load_mappings()
        keys = resolved_mapping_keys({"resolved": {"AR": {"mapping_key": "AR", "sheet_name": "Other receivables"}}})
        self.assertEqual(find_mapping_key("Other receivables", mappings), "OR")
        self.assertEqual(mapping_key_for_account("Other receivables", mappings, keys, "Other receivables"), "OR")

    def test_a_tab_a_person_assigned_by_hand_beats_its_name(self):
        mappings = load_mappings()
        keys = resolved_mapping_keys({"resolved": {"AR": {"mapping_key": "AR", "sheet_name": "Other receivables", "resolution_method": "manual_override"}}})
        self.assertEqual(mapping_key_for_account("Other receivables", mappings, keys), "AR")

    def test_a_tab_name_with_a_trailing_space_is_found_by_the_name_the_deck_uses(self):
        keys = resolved_mapping_keys({"resolved": {"Selling cost": {"sheet_name": "Tab 7 ", "mapping_key": "Selling cost"}}})
        self.assertEqual(mapping_key_for_account("Tab 7", self.MAPPINGS, keys), "Selling cost")

    def test_the_title_of_the_block_is_the_next_answer(self):
        self.assertEqual(mapping_key_for_account("Tab 7", self.MAPPINGS, None, "Selling and distribution expenses"), "Selling cost")
        self.assertIsNone(mapping_key_for_account("Tab 7", self.MAPPINGS, None, "Something else"))

    def test_a_tab_the_resolver_answered_for_is_not_guessed_from_its_title(self):
        """The resolver named a key that is no mapping; the title of the block would file the account under another one."""
        keys = resolved_mapping_keys({"resolved": {"Custom": {"sheet_name": "Tab 7", "mapping_key": "Custom"}}})
        self.assertIsNone(mapping_key_for_account("Tab 7", self.MAPPINGS, keys, "Selling and distribution expenses"))

    def test_a_title_does_not_take_a_mapping_another_account_holds(self):
        frame = _frame("Selling and distribution expenses")
        results = {"Selling cost": {"content": "text"}, "Copied tab": {"content": "text"}}
        with self.assertLogs("fdd_utils.pptx.exporters", level="WARNING") as seen:
            payloads = build_pptx_structured_payloads(results, self.MAPPINGS, dfs={"Selling cost": _frame(), "Copied tab": frame})
        self.assertEqual([i["account_name"] for i in payloads["IS"]], ["Selling cost"])
        self.assertTrue(any("Copied tab" in line for line in seen.output))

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

    def test_a_fiscal_year_that_does_not_end_in_december(self):
        """The same columns for a year ending 31 March: 2025-12-31 is nine months into FY26, not a whole year."""
        f = lambda label, chinese: H._format_header_period(label, chinese, "IS", (3, 31))
        # In Chinese too: 2026年1-3月 reads as January to March 2026, and these months are counted from the fiscal year's start (2026-12-10 review).
        self.assertEqual([f(d, True) for d in ("2024-03-31", "2025-06-30", "2025-12-31", "2026-01-31")], ["FY24", "3M26", "9M26", "10M26"])
        self.assertEqual([f(d, False) for d in ("2024-03-31", "2025-06-30", "2025-12-31", "2026-01-31")], ["FY24", "3M26", "9M26", "10M26"])
        self.assertEqual(H._format_header_period("2025-12-31", False, "IS", (6, 30)), "6M26")
        self.assertEqual(H._format_header_period("2025-09-30", True, "IS", (9, 30)), "FY25")

    def test_a_date_that_is_no_period_end_is_shown_as_the_date(self):
        self.assertEqual(H._format_header_period("2025-12-15", True, "IS"), "2025年12月15日")
        self.assertEqual(H._format_header_period("2025-12-15", False, "IS"), "2025-12-15")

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
class PackerSlots(unittest.TestCase):
    """_append_table_accounts_to_distribution on blocks of a known height (its estimates are replaced), the three defects a review of the order
    change found in how a slot is chosen."""

    def generator(self):
        from fdd_utils.pptx import PowerPointGenerator
        generator = PowerPointGenerator(template_path=str(TEMPLATE), language="chinese")
        generator.load_template()
        return generator

    def cap(self, generator, slide, slot):
        return generator._slot_capacity_pt(slide, slot, 5) * generator._TABLE_SLOT_PACK_THRESHOLD

    def item(self, key):
        return {"mapping_key": key, "account_name": key, "_presentation_table": {"rows": []}, "commentary": f"{key}的评述。"}

    def placed(self, plan):
        return [(s, n, [(a["mapping_key"], a.get("_render_parts")) for a in accounts]) for s, n, accounts in plan if accounts]

    def test_a_statement_that_opens_with_a_table_account_can_split_it(self):
        generator = self.generator()
        cap = self.cap(generator, 0, "single")
        generator._estimate_table_account_parts_pt = lambda item, table, chinese: (0.4 * cap, 0.3 * cap, 0.5 * cap)      # 1.2 slots tall
        plan = generator._append_table_accounts_to_distribution([self.item("营业收入")], [], max_slides=4, start_slide=5, is_chinese_databook=True)
        self.assertEqual(self.placed(plan), [(0, "single", [("营业收入", ("lead", "table"))]), (1, "L", [("营业收入", ("expl",))])])

    def test_a_slot_the_packer_left_empty_is_used_before_a_new_page(self):
        generator = self.generator()
        cap_l = self.cap(generator, 1, "L")
        generator._estimate_lead_in_pt = lambda item, chinese: 0.9 * cap_l                  # the pool's last slot is nearly full
        generator._estimate_table_account_parts_pt = lambda item, table, chinese: (0.3 * cap_l, 0.1 * cap_l, 0.1 * cap_l)
        pool = [(0, "single", [self.item("前一")]), (1, "L", [self.item("前二")]), (1, "R", [])]
        plan = generator._append_table_accounts_to_distribution([self.item("营业收入")], pool, max_slides=4, start_slide=5, is_chinese_databook=True)
        placed = self.placed(plan)
        self.assertIn((1, "R", [("营业收入", None)]), placed)
        self.assertEqual([n for s, n, _a in plan if s == 1].count("R"), 1, "the empty entry is filled, not doubled")
        self.assertFalse(any(s == 2 and accounts for s, _n, accounts in plan))

    def test_a_free_slot_behind_the_flow_is_not_opened_for_a_later_account(self):
        """The packer's pool left (0, single) empty and wrote (1, L): the next account goes after the pool's, not into the empty first page."""
        generator = self.generator()
        cap_l = self.cap(generator, 1, "L")
        generator._estimate_lead_in_pt = lambda item, chinese: 0.9 * cap_l
        generator._estimate_table_account_parts_pt = lambda item, table, chinese: (0.3 * cap_l, 0.1 * cap_l, 0.1 * cap_l)
        pool = [(0, "single", []), (1, "L", [self.item("前一"), self.item("前二")]), (1, "R", [])]
        plan = generator._append_table_accounts_to_distribution([self.item("营业收入")], pool, max_slides=4, start_slide=5, is_chinese_databook=True)
        placed = self.placed(plan)
        self.assertNotIn(0, [s for s, _n, _a in placed], placed)
        self.assertIn((1, "R", [("营业收入", None)]), placed)

    def test_accounts_of_one_category_are_charged_one_heading_not_one_each(self):
        """A review of 1e0f2ca: 预收款项, 应交税费, 其他应付款 and 一年内到期的非流动负债 are all 流动负债, which is drawn once; each was charged its own
        heading, 32pt of them that were never drawn, and 未分配利润 (70 characters) went to a page of its own with 3 lines free."""
        from fdd_utils.pptx.helpers import _planning_std_lh_pt
        generator = self.generator()
        cap = self.cap(generator, 0, "single")
        tolerance = generator._tail_overflow_tolerance_units() * _planning_std_lh_pt(True)
        heading = _planning_std_lh_pt(True)
        table_pt = 0.4 * cap
        room = cap + tolerance - table_pt
        each = room / 3 + heading / 2                     # three of them with a heading each do not fit; with one heading between them they do
        generator._estimate_table_account_parts_pt = lambda item, table, chinese: (0.0, table_pt, 0.0)
        generator._estimate_lead_in_pt = lambda item, chinese: each
        table_item = dict(self.item("投资性房地产"), category="非流动资产")
        trailing = [{"mapping_key": k, "account_name": k, "commentary": "。", "category": "流动负债"} for k in ("预收款项", "应交税费", "其他应付款")]
        other = dict(trailing[0], mapping_key="未分配利润", account_name="未分配利润", category="所有者权益")
        plan = generator._append_table_accounts_to_distribution([table_item], [], max_slides=4, start_slide=5, is_chinese_databook=True,
                                                                trailing_items=trailing)
        placed = self.placed(plan)
        self.assertEqual([n for _s, _slot, accounts in placed for n, _p in accounts][:4], ["投资性房地产", "预收款项", "应交税费", "其他应付款"])
        self.assertEqual(len(placed), 1, "the first heading of the category is the table account's neighbour: all four in one column")
        plan = generator._append_table_accounts_to_distribution([table_item], [], max_slides=4, start_slide=5, is_chinese_databook=True,
                                                                trailing_items=[other] + trailing)
        self.assertGreater(len(self.placed(plan)), 1, "a category that changes is charged its heading: this one does not fit in one column")

    def test_an_account_after_the_explanation_of_one_of_its_category_is_charged_no_heading(self):
        """A review of fc289d7: the fragment that carries only an explanation (营业成本（续）) leaves the column's category as it was, and the
        render draws no heading for the next account of that category; the planner charged one."""
        from fdd_utils.pptx.helpers import _planning_std_lh_pt
        generator = self.generator()
        cap = self.cap(generator, 0, "single")
        cap_l = self.cap(generator, 1, "L")
        heading = _planning_std_lh_pt(True)
        tolerance = generator._tail_overflow_tolerance_units() * heading
        first = (0.4 * cap, 0.3 * cap, 0.5 * cap)                                  # 1.2 slots tall: the explanation goes to (1, L)
        room = cap_l + tolerance - (first[2] + generator._TABLE_CONTINUATION_HEADING_PT)
        generator._estimate_table_account_parts_pt = lambda item, table, chinese: first
        generator._estimate_lead_in_pt = lambda item, chinese: room + heading / 2   # fits behind the explanation only without a heading of its own
        table_item = dict(self.item("营业成本"), category="费用")
        plain = {"mapping_key": "管理费用", "account_name": "管理费用", "commentary": "。", "category": "费用"}
        plan = generator._append_table_accounts_to_distribution([table_item], [], max_slides=4, start_slide=5, is_chinese_databook=True, trailing_items=[plain])
        self.assertEqual(self.placed(plan)[1], (1, "L", [("营业成本", ("expl",)), ("管理费用", None)]))
        other = dict(plain, category="利润")
        plan = generator._append_table_accounts_to_distribution([table_item], [], max_slides=4, start_slide=5, is_chinese_databook=True, trailing_items=[other])
        self.assertEqual(self.placed(plan)[2], (1, "R", [("管理费用", None)]), "another category draws its heading and does not fit")

    def test_a_fragment_with_only_the_explanation_does_not_make_its_slot_a_slot_with_a_table(self):
        """The explanation of 营业收入 carried into (1, L) draws no table; the source caption is refunded only to a later table in a slot that
        has one drawn, so a block 8pt too tall for what is left does not fit by the 14pt refund of a table that is not there."""
        generator = self.generator()
        cap = self.cap(generator, 0, "single")
        cap_l = self.cap(generator, 1, "L")
        tolerance = generator._tail_overflow_tolerance_units() * __import__("fdd_utils.pptx.helpers", fromlist=["x"])._planning_std_lh_pt(True)
        first = (0.4 * cap, 0.3 * cap, 0.5 * cap)
        left = cap_l + tolerance - (first[2] + generator._TABLE_CONTINUATION_HEADING_PT)
        too_tall = left + 8.0
        parts = {"营业收入": first, "营业成本": (too_tall, 0.0, 0.0)}
        generator._estimate_table_account_parts_pt = lambda item, table, chinese: parts[item["mapping_key"]]
        plan = generator._append_table_accounts_to_distribution([self.item("营业收入"), self.item("营业成本")], [], max_slides=4, start_slide=5,
                                                                is_chinese_databook=True)
        placed = self.placed(plan)
        self.assertEqual(placed[0], (0, "single", [("营业收入", ("lead", "table"))]))
        self.assertEqual(placed[1], (1, "L", [("营业收入", ("expl",))]))
        self.assertEqual(placed[2], (1, "R", [("营业成本", None)]))


@unittest.skipUnless(TEMPLATE.exists(), "no template on this machine")
class SectionMarkerSaysTheStatementOfItsPage(unittest.TestCase):
    """The hidden UpSlide marker of every statement page said "Balance sheet overview", the income statement's too (review of 1e0f2ca)."""

    def test_the_marker_of_a_page_is_the_band_of_its_statement(self):
        from pptx.util import Emu
        from fdd_utils.pptx import PowerPointGenerator
        for language, band in (("chinese", "利润表概览"), ("english", "Income statement overview")):
            generator = PowerPointGenerator(template_path=str(TEMPLATE), language=language)
            generator.load_template()
            slide = generator.presentation.slides[0]
            marker = slide.shapes.add_textbox(Emu(0), Emu(0), Emu(1000), Emu(1000))
            marker.name = "UpSlide SubSection Marker 3"
            marker.text_frame.text = "Balance sheet overview"
            other = slide.shapes.add_textbox(Emu(0), Emu(0), Emu(1000), Emu(1000))
            other.name = "Free note"
            other.text_frame.text = "Balance sheet overview"
            generator._statement_slides = {"IS": [slide]}
            generator.label_statement_slides("甲项目")
            self.assertEqual(marker.text_frame.text, band)
            self.assertEqual(other.text_frame.text, "Balance sheet overview", "only the marker is rewritten")


@unittest.skipUnless(TEMPLATE.exists(), "no template on this machine")
class TableColumnsMeasuredAsDrawn(unittest.TestCase):
    """A Chinese deck of a sheet with English labels: the labels are translated as the table is drawn, and the columns were fitted to the English
    ones, so the label column took the width the four date headers needed and every one of them wrapped (a client deck, 2026-12-10)."""

    LABELS = ["Cash at bank and on hand", "Accounts receivable", "Total current assets", "Non-current liabilities due within one year"]

    def widths(self):
        from fdd_utils.pptx import PowerPointGenerator
        logging.disable(logging.CRITICAL)
        try:
            generator = PowerPointGenerator(template_path=str(TEMPLATE), language="chinese")
            generator.load_template()
            generator._is_chinese_mode = True
            df = pd.DataFrame({"Description": self.LABELS, "2023-12-31": [1.0] * 4, "2024-12-31": [1.0] * 4, "2025-12-31": [1.0] * 4, "2026-01-31": [1.0] * 4})
            slide = generator.presentation.slides[0]
            generator._embed_statement_table(slide, df, "BS", table_name="示意性调整后资产负债表", currency_unit="人民币千元",
                                             mappings=load_mappings(), is_chinese_mode=True)
            table = [sh for sh in slide.shapes if getattr(sh, "has_table", False) and sh.has_table][-1].table
            return [c.width / 12700.0 for c in table.columns]
        finally:
            logging.disable(logging.NOTSET)

    def test_the_date_headers_get_the_width_they_draw(self):
        from fdd_utils.text_metrics import get_measurer
        packing = {}
        measurer = get_measurer(H._measurer_family(True, packing), 7.0, is_cjk=True, metrics_path=H._resolve_font_metrics_path(True, packing))
        needed = measurer.text_width_pt("2023年12月31日") + H._GRID_CELL_PADDING_PT
        widths = self.widths()
        self.assertGreaterEqual(min(widths[1:4]), needed, widths)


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

    def test_the_size_a_title_inherits_is_the_size_it_is_measured_at(self):
        """A template whose title runs carry no size inherits it from the master; measuring those at a guessed 32pt removed the entity from a
        title that fitted and kept it in one that wrapped."""
        from pptx import Presentation
        from pptx.util import Pt
        from fdd_utils.pptx import PowerPointGenerator
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        title = slide.shapes.title
        title.text_frame.text = "x"
        self.assertIsNone(title.text_frame.paragraphs[0].runs[0].font.size)
        self.assertEqual(PowerPointGenerator._title_font_pt(title), 44.0)               # the default master's title style
        title.text_frame.paragraphs[0].runs[0].font.size = Pt(18)
        self.assertEqual(PowerPointGenerator._title_font_pt(title), 18.0)

    def test_one_narrow_title_box_decides_for_every_page(self):
        from pptx.util import Inches, Pt
        generator = self.generator(True)
        slide = generator.presentation.slides[0]
        boxes = []
        for width in (Inches(12), Inches(1.5)):
            box = slide.shapes.add_textbox(0, 0, width, Inches(1))
            box.text_frame.text = "x"
            box.text_frame.paragraphs[0].runs[0].font.size = Pt(24)
            boxes.append(box)
        entity = "甲项目控股有限公司"
        self.assertTrue(generator._titles_fit_with_entity(boxes[:1], entity, True))
        self.assertFalse(generator._titles_fit_with_entity(boxes, entity, True))
        self.assertTrue(generator._titles_fit_with_entity(boxes, "", True))                # no entity, nothing to drop

    def test_a_slide_of_no_statement_is_left_as_it_was(self):
        generator = self.generator(True)
        slides = list(generator.presentation.slides)
        before = self.shapes(slides[2])[0].text_frame.text
        generator._statement_slides = {"BS": slides[:1]}
        generator.label_statement_slides("甲项目")
        self.assertEqual(self.shapes(slides[2])[0].text_frame.text, before)


class SecondReviewOfTheFix20261210(unittest.TestCase):
    """What a review of the commit that fixed the first review's findings reproduced, and what the decks it produced showed."""

    def test_a_dynamic_manual_override_is_a_persons_choice_too(self):
        keys = resolved_mapping_keys({"resolved": {"AR": {"mapping_key": "AR", "sheet_name": "Other receivables",
                                                         "resolution_method": "manual_dynamic_override"}}})
        self.assertEqual(set(keys.manual), {"Other receivables"})
        self.assertEqual(mapping_key_for_account("Other receivables", load_mappings(), keys), "AR")

    def test_a_tab_two_accounts_resolve_to_keeps_the_first_the_workbook_is_read_for(self):
        keys = resolved_mapping_keys({"resolved": {"DTA": {"mapping_key": "DTA", "sheet_name": "Tax"},
                                                   "DTL": {"mapping_key": "DTL", "sheet_name": "Tax"}}})
        self.assertEqual(dict(keys), {"Tax": "DTA"})
        keys = resolved_mapping_keys({"resolved": {"DTA": {"mapping_key": "DTA", "sheet_name": "Tax"},
                                                   "DTL": {"mapping_key": "DTL", "sheet_name": "Tax", "resolution_method": "manual_override"}}})
        self.assertEqual(dict(keys), {"Tax": "DTL"})

    def test_a_february_year_end_meets_29_february(self):
        self.assertEqual(H._format_header_period("2024-02-29", False, "IS", (2, 28)), "FY24")
        self.assertEqual(H._format_header_period("2025-02-28", False, "IS", (2, 28)), "FY25")
        self.assertEqual(H._format_header_period("2025-03-31", False, "IS", (3, 28)), "FY25")

    def test_a_fiscal_year_that_is_not_the_calendar_year_never_reads_as_calendar_months(self):
        """2025-04-30 of a March year is the first month of FY26; `2026年1月` said it was January 2026."""
        self.assertEqual(H._format_header_period("2025-04-30", True, "IS", (3, 31)), "1M26")
        self.assertEqual(H._format_header_period("2025-12-31", True, "IS", (3, 31)), "9M26")
        self.assertEqual(H._format_header_period("2025-03-31", True, "IS", (3, 31)), "FY25")
        self.assertEqual(H._format_header_period("2026-03-31", True, "IS", (12, 31)), "2026年1-3月")
        self.assertEqual(H._format_header_period("2025-12-31", True, "IS", None), "2025年")

    def test_a_full_stop_glued_to_the_next_character_is_no_sentence_end(self):
        text = "2025年度管理费用较上年增加，主要系对Shanghai Trading Co., Ltd.的全额坏账计提所致，" * 4
        cut = H._truncate_text_at_boundary(text, 60, True)
        self.assertFalse(cut.endswith("Ltd."), cut)
        self.assertEqual(H._truncate_text_at_boundary("The account grew. It then fell back sharply in the year after that.", 30, False),
                         "The account grew.")

    def test_a_label_padded_for_alignment_loses_the_space_between_chinese_characters(self):
        from fdd_utils.workbook.statements import _collapse_cjk_spaces
        self.assertEqual(_collapse_cjk_spaces("货币资 金"), "货币资金")
        self.assertEqual(_collapse_cjk_spaces("Cash 货币资金"), "Cash 货币资金")
        self.assertEqual(_collapse_cjk_spaces("Total current assets"), "Total current assets")

    def test_a_hyphenated_word_is_not_a_prefix_the_label_column_restates(self):
        import importlib.util
        spec = importlib.util.spec_from_file_location("inspect_pptx_for_test", ROOT / "inspect_pptx.py")
        module = importlib.util.module_from_spec(spec)
        sys.modules["inspect_pptx_for_test"] = module
        spec.loader.exec_module(module)
        self.assertIsNone(module._label_head("Non-operating income"))
        self.assertIsNone(module._label_head("Non-current assets"))
        self.assertEqual(module._label_head("Interest income - Bank deposits"), "Interest income")
        self.assertEqual(module._label_head("应收账款-关联方"), "应收账款")


@unittest.skipUnless(TEMPLATE.exists(), "no template on this machine")
class TitlesAndSummaryOfTheSecondReview(unittest.TestCase):
    def generator(self):
        from fdd_utils.pptx import PowerPointGenerator
        logging.disable(logging.CRITICAL)
        try:
            return PowerPointGenerator(template_path=str(TEMPLATE), language="chinese")
        finally:
            logging.disable(logging.NOTSET)

    def title_box(self, width_in=6.0, pt=24):
        from pptx import Presentation
        from pptx.util import Inches, Pt
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        box = slide.shapes.add_textbox(Inches(0), Inches(0), Inches(width_in), Inches(0.6))
        run = box.text_frame.paragraphs[0].add_run()
        run.text = "x"
        if pt:
            run.font.size = Pt(pt)
        return slide, box

    def test_a_text_box_does_not_inherit_the_masters_title_size(self):
        generator = self.generator()
        _, box = self.title_box(width_in=8.0, pt=None)
        self.assertIsNone(generator._title_font_pt(box))
        self.assertTrue(generator._titles_fit_with_entity([box], "甲维华仓储", True))

    def test_a_deck_of_income_statement_pages_is_not_judged_by_the_longer_balance_sheet_title(self):
        generator = self.generator()
        entity = "甲项目维华仓储公司"
        is_width, bs_width = self.width(generator, "利润表", entity), self.width(generator, "资产负债表", entity)
        self.assertLess(is_width, bs_width)
        # a title box between the two: the income statement's title fits with the entity and the balance sheet's does not
        slide, box = self.title_box(width_in=((is_width + bs_width) / 2 + 14.4) / 72.0, pt=24)
        generator._statement_slides = {"IS": [slide]}
        self.assertTrue(generator._titles_fit_with_entity([box], entity, True))
        generator._statement_slides = {"BS": [slide], "IS": [slide]}
        self.assertFalse(generator._titles_fit_with_entity([box], entity, True))

    @staticmethod
    def width(generator, statement, entity):
        from fdd_utils.text_metrics import get_measurer
        packing = (generator.pptx_settings or {}).get("commentary_packing") or {}
        measurer = get_measurer(H._measurer_family(True, packing), 24, is_cjk=True, metrics_path=H._resolve_font_metrics_path(True, packing))
        return measurer.text_width_pt(generator._statement_title(statement, entity, True))

    def test_a_cut_never_lands_inside_an_english_company_name_of_a_chinese_paragraph(self):
        generator = self.generator()
        text = ("2025年度管理费用为233.4万元，较上年增加264.3万元，主要系对其他应收款计提坏账准备，其中包括对Shanghai Shaoao Trading Co., Ltd.的全额坏账计提221.0万元。"
                "2024年度管理费用为负30.9万元，主要系坏账准备转回所致，其中冲回Suzhou Alpha Logistics Co., Ltd.的往来款坏账准备40.0万元。")
        logging.disable(logging.CRITICAL)
        try:
            for units in [x / 4 for x in range(2, 90)]:
                result = generator._split_commentary_at_boundary(text, units, slot_name="L", is_chinese=True)
                if result:
                    head, tail = result
                    self.assertFalse(tail.lstrip().startswith(("Ltd", "的")), (units, head[-12:], tail[:12]))
                    self.assertFalse(head.rstrip().endswith(("Co.,", "Co.", "Ltd.")), (units, head[-12:], tail[:12]))
        finally:
            logging.disable(logging.NOTSET)

    def test_the_fallback_summary_reads_account_by_account(self):
        generator = self.generator()
        text = ("目标公司营业收入主要来自租金。比例约为7:3。按直线法确认。\n\n"
                "目标公司营业成本为1032.9万元。其中折旧摊销为主要构成。年化后约为4131.7万元。")
        summary = generator._generate_page_summary(text, True)
        self.assertLess(summary.index("按直线法确认"), summary.index("营业成本为"))
        self.assertLess(summary.index("营业成本为"), summary.index("其中折旧摊销"))

    def test_the_fallback_summary_does_not_end_an_account_on_a_semicolon(self):
        """A paragraph is cut into sentences at its semicolons too, so the last one the budget let in can be a clause that ends on one: the band
        then closed on "；" with nothing after it (a review of 2026-12-11). The end of an account's part is a full stop, in either language."""
        generator = self.generator()
        zh = ("目标公司营业收入为1032.9万元。\n\n"
              "目标公司营业成本为516.4万元；主要为折旧摊销；")
        out = generator._generate_page_summary(zh, True)
        self.assertTrue(out.endswith("。"), out[-12:])
        self.assertNotIn("；。", out)
        self.assertIn("营业成本为516.4万元；主要为折旧摊销。", out)
        en = "Revenue was CNY10.3 million.\n\nCost of sales was CNY5.2 million; mainly depreciation;"
        out = generator._generate_page_summary(en, False)
        self.assertTrue(out.endswith("."), out[-12:])
        self.assertNotIn(";.", out)


class OverviewStaysWhileTheParagraphsDo(unittest.TestCase):
    """The executive summary written from the finished paragraphs was used only by the first export; a later one spliced the first sentence of each
    account instead, which read as sentences of different accounts taking turns. It is used again while every paragraph it was written from still reads
    the same, and not after one was edited, taken out of the deck or stopped validating, or an account it did not mention gained a line. A review of
    2026-12-11 found the first generation of a book (the path of the app's Make the deck, every time) never asked."""

    OVERVIEW = "截至2025年末，应收账款余额为70.0万元，占流动资产的比重较小，账龄主要在一年以内；货币资金余额为790.1万元，其中部分已受限；其他应付款余额为120.5万元，主要为押金和保证金。"

    def session(self, text="2025年末余额为70.0万元。", accepted=True, validated=True):
        from types import SimpleNamespace
        claims = [{"account": "AR", "kind": "amount", "text": text}]
        candidate = SimpleNamespace(claims=claims, accepted=accepted, validated=validated)
        return SimpleNamespace(candidates={"AR": candidate}, contracts={}, overview={"BS": self.OVERVIEW}, overview_basis={}, base_summaries={"BS": "旧摘要"},
                               language="Chi")

    def basis(self, session):
        from fdd_utils.agent.export import candidate_digest
        session.overview_basis = {"AR": candidate_digest(session.candidates["AR"])}
        return session

    def test_an_overview_is_current_until_a_paragraph_it_came_from_is_edited(self):
        from fdd_utils.agent.export import overview_is_current, overview_state
        session = self.session()
        self.assertEqual(overview_state(session), "unknown", "nothing recorded what it was written from")
        self.assertFalse(overview_is_current(session))
        self.basis(session)
        self.assertTrue(overview_is_current(session))
        session.candidates["AR"].claims[0]["text"] = "2025年末余额为71.0万元。"
        self.assertEqual(overview_state(session), "stale")

    def test_a_basis_saved_by_the_previous_commit_still_reads(self):
        from fdd_utils.agent.export import claims_digest, overview_state
        session = self.session()
        session.overview_basis = {"AR": claims_digest(session.candidates["AR"].claims)}
        self.assertEqual(overview_state(session), "current")
        session.candidates["AR"].claims[0]["text"] = "2025年末余额为71.0万元。"
        self.assertEqual(overview_state(session), "stale")

    def test_a_basis_saved_by_the_previous_commit_is_stale_once_its_account_is_out_of_the_deck(self):
        from fdd_utils.agent.export import claims_digest, overview_state
        session = self.session()
        session.overview_basis = {"AR": claims_digest(session.candidates["AR"].claims)}
        session.candidates["AR"].accepted = False
        self.assertEqual(overview_state(session), "stale")

    def test_an_account_that_is_gone_is_not_current(self):
        from fdd_utils.agent.export import overview_state
        session = self.basis(self.session())
        session.overview_basis["AP"] = "x"
        self.assertEqual(overview_state(session), "stale")

    def test_an_account_taken_out_of_the_deck_or_no_longer_validating_is_stale(self):
        from fdd_utils.agent.export import overview_state
        out = self.basis(self.session())
        out.candidates["AR"].accepted = False
        self.assertEqual(overview_state(out), "stale", "the overview still names an account that is not in the deck")
        invalid = self.basis(self.session())
        invalid.candidates["AR"].validated = False
        self.assertEqual(overview_state(invalid), "stale")

    def test_the_first_generation_does_not_use_an_overview_that_is_stale(self):
        """The app's Make the deck is a first generation every time (no base run), so it is the path an edit goes through."""
        from fdd_utils.agent.export import summary_source
        session = self.basis(self.session())
        self.assertEqual(summary_source(session, first_generation=True), {"BS": self.OVERVIEW})
        session.candidates["AR"].claims[0]["text"] = "2025年末余额为71.0万元。"
        self.assertIsNone(summary_source(session, first_generation=True), "the exporter splices from the paragraphs as they are now")
        self.assertEqual(summary_source(session, first_generation=False), {"BS": "旧摘要"})

    def test_a_session_saved_before_the_basis_was_kept_still_uses_its_overview_in_the_first_generation(self):
        from fdd_utils.agent.export import summary_source
        session = self.session()
        self.assertEqual(summary_source(session, first_generation=True), {"BS": self.OVERVIEW})
        self.assertEqual(summary_source(session, first_generation=False), {"BS": "旧摘要"}, "a later export needs to know it is current")

    def test_the_first_generation_says_so_when_it_cannot_tell_whether_the_overview_is_current(self):
        """A review of 1e0f2ca: an old session (no basis) edited since was used with no word in the delivery decision."""
        from unittest import mock
        from fdd_utils.agent import export as E
        for known, expected in ((False, True), (True, False)):
            session = self.session()
            session.selection, session.bs_is_results, session.contracts, session.base_run_check = None, {}, {}, {}
            if known:
                self.basis(session)
            seen = {}
            with mock.patch.object(E, "decide_delivery", side_effect=lambda **kw: seen.setdefault("codes", [f.code for f in kw["extra_findings"]])), \
                    mock.patch("fdd_utils.agent.tools.financials_pairing", return_value={"suspect": False}), mock.patch.object(E, "review_findings", return_value=[]):
                E.session_delivery(session, {}, first_generation=True)
            self.assertEqual("SUMMARY_NOT_REGENERATED" in seen["codes"], expected, (known, seen))

    def test_an_account_that_gained_a_line_after_the_overview_was_written_makes_it_stale(self):
        from types import SimpleNamespace
        from unittest import mock
        from fdd_utils.agent import export as E
        session = self.basis(self.session())
        session.candidates["AP"] = SimpleNamespace(claims=[{"text": "应付账款为10.0万元。"}], accepted=True, validated=True)
        with mock.patch("fdd_utils.agent.overview._account_line", side_effect=lambda s, k, labels: {"account": k} if k == "AP" else None):
            self.assertEqual(E.overview_state(session), "stale")
        with mock.patch("fdd_utils.agent.overview._account_line", return_value=None):
            self.assertEqual(E.overview_state(session), "current", "a paragraph the overview never mentions changes nothing for it")


class OverviewInputsAndFloor(unittest.TestCase):
    """A review of 1e0f2ca: a balance sheet's band was one 36-character sentence of a small account, because the large accounts carried one orange
    sentence each and an account was an input only when every sentence of it verified; and a band that short was put into the deck as it was."""

    def candidate(self, orange=0, red=0):
        from types import SimpleNamespace
        verdicts, claims, flags = [{"verdict": "verified", "claim_id": "c0", "text": "甲余额为70.0万元。", "findings": []}], [{"text": "甲余额为70.0万元。", "kind": "amount"}], []
        for n in range(orange):
            claims.append({"text": "原因不明。", "kind": "causal"})
            verdicts.append({"verdict": "unverified", "claim_id": f"o{n}", "text": "原因不明。", "findings": [{"code": "CAUSE_UNSUPPORTED", "severity": "review", "dimension": "causes", "message": "x"}]})
        for n in range(red):
            claims.append({"text": "2025年末余额为99.0万元。", "kind": "amount"})
            verdicts.append({"verdict": "failed", "claim_id": f"r{n}", "text": "2025年末余额为99.0万元。",
                             "findings": [{"code": "AMOUNT_UNMATCHED", "severity": "failed", "dimension": "amounts", "message": "x", "grade": "contradicts"}]})
        return SimpleNamespace(claims=claims, outcome={"verdicts": verdicts, "ok": not (orange or red)}, validated=not (orange or red), flags=flags, review={},
                               accepted=True)

    def test_an_orange_account_is_an_input_with_grade_on_and_a_red_one_is_not(self):
        from types import SimpleNamespace
        from fdd_utils.agent.overview import eligible
        grade, plain = SimpleNamespace(harness=["grade"]), SimpleNamespace(harness=[])
        self.assertTrue(eligible(plain, "A", self.candidate()))
        self.assertFalse(eligible(plain, "A", self.candidate(orange=1)), "without grade every refused sentence is a reason, as before")
        self.assertTrue(eligible(grade, "A", self.candidate(orange=1)))
        self.assertFalse(eligible(grade, "A", self.candidate(red=1)), "a sentence a figure of the databook contradicts is not summarised")
        self.assertFalse(eligible(grade, "A", None))

    def test_a_paragraph_the_sources_moved_away_from_is_not_an_input_and_every_name_of_chinese_is_read(self):
        from types import SimpleNamespace
        from fdd_utils.agent.overview import eligible, too_short
        grade = SimpleNamespace(harness=["grade"])
        stale = self.candidate(orange=1)
        stale.invalid_reason = "Cash 2026-01-31: 7,901,000 is now 1,000,000"
        self.assertFalse(eligible(grade, "A", stale))
        valid = self.candidate()
        valid.invalid_reason = "checked again against the new sources: SIGN_ERROR"
        self.assertFalse(eligible(grade, "A", valid))
        for name in ("Chi", "Chn", "Chinese", "chinese"):
            self.assertFalse(too_short("甲" * 260, name), name)
            self.assertTrue(too_short("甲" * 20, name), name)

    def test_a_written_overview_under_half_the_length_asked_for_is_left_to_the_splice(self):
        from types import SimpleNamespace
        from fdd_utils.agent.export import summary_source, short_overview_sections
        from fdd_utils.agent.overview import too_short
        self.assertTrue(too_short("其他流动资产余额为36.0万元。", "Chi"))
        self.assertFalse(too_short("甲" * 70, "Chi"))
        self.assertTrue(too_short("Other current assets were CNY0.36 million.", "Eng"))
        self.assertFalse(too_short("word " * 60, "Eng"))
        session = SimpleNamespace(language="Chi", overview={"BS": "其他流动资产余额为36.0万元。", "IS": "营业收入为" + "1" * 90 + "万元。"}, overview_basis={},
                                  candidates={}, base_summaries=None, contracts={})
        self.assertEqual(short_overview_sections(session), ["BS"])
        self.assertEqual(list(summary_source(session, first_generation=True)), ["IS"], "the exporter fills the statement that is missing")


class AKeptSentenceIsOrangeEverywhere(unittest.TestCase):
    """Keep anyway: orange in the deck (11723d8) and now orange where the person made the choice, and the paragraph survives the workbook being
    read again while what it cites has not moved."""

    def candidate(self, kept=True):
        from types import SimpleNamespace
        verdicts = [{"verdict": "verified", "text": "甲。", "claim_id": "c0", "findings": []},
                    {"verdict": "failed", "text": "乙。", "claim_id": "c1", "findings": [{"code": "SIGN_ERROR", "severity": "failed", "message": "x", "dimension": "amounts"}]}]
        review = {"status": "kept_by_person", "overruled": [{"claim": 1, "verifier": ["SIGN_ERROR"]}]} if kept else {}
        return SimpleNamespace(outcome={"verdicts": verdicts}, review=review, claims=[{"text": "甲。"}, {"text": "乙。"}], flags=[])

    def test_the_page_colours_a_kept_sentence_orange_and_a_refused_one_red(self):
        from fdd_utils.ui import review_flow as R
        self.assertEqual(R._coloured("甲。乙。", self.candidate(kept=True)), "甲。:orange[乙。]")
        self.assertEqual(R._coloured("甲。乙。", self.candidate(kept=False)), "甲。:red[乙。]")

    def test_the_trial_report_marks_a_kept_sentence_as_the_deck_does(self):
        import entity_trial
        self.assertEqual([m["colour"] for m in entity_trial.deck_marks("AR", self.candidate(kept=False), grade=True)], ["red"])
        self.assertEqual([m["colour"] for m in entity_trial.deck_marks("AR", self.candidate(kept=True), grade=True)], ["orange"])

    def test_only_what_was_kept_failing_again_is_the_state_it_was_kept_in(self):
        from fdd_utils.agent.workspace import WorkSession
        candidate = self.candidate(kept=True)
        same = {"ok": False, "verdicts": candidate.outcome["verdicts"]}
        self.assertTrue(WorkSession._only_what_was_kept_fails(candidate, same))
        other_claim = {"ok": False, "verdicts": [{"verdict": "failed", "findings": [{"code": "AMOUNT_UNMATCHED", "severity": "failed"}]}] + candidate.outcome["verdicts"][1:]}
        self.assertFalse(WorkSession._only_what_was_kept_fails(candidate, other_claim), "another sentence fails now")
        other_code = {"ok": False, "verdicts": [candidate.outcome["verdicts"][0], {"verdict": "failed", "findings": [{"code": "AMOUNT_UNMATCHED", "severity": "failed"}]}]}
        self.assertFalse(WorkSession._only_what_was_kept_fails(candidate, other_code), "the kept sentence fails for something it was not kept for")
        self.assertFalse(WorkSession._only_what_was_kept_fails(self.candidate(kept=False), same), "nobody kept anything")


class OverviewBandSaysEachThingOnce(unittest.TestCase):
    """Slide 4 of a client deck (2026-12-11): the summary band said the operating costs twice, "for the 1 month ended" and "for the 1 months ended",
    two sentences the exact-text check let both through; and the label that wording came from was wrong for one month."""

    def test_a_sentence_that_says_again_what_an_earlier_one_said_is_left_out(self):
        from fdd_utils.agent.overview import kept_sentences
        ok = {"verdict": "verified"}
        claims = [{"text": "Operating costs for the 1 month ended 31 January 2026 were 130.1万元, mainly building depreciation.", "cites": ["F1"]},
                  {"text": "Taxes and surcharges for the same period were 23.5万元.", "cites": ["F2"]},
                  {"text": "Operating costs for the 1 months ended 31 January 2026 were 130.1万元.", "cites": ["F1"]},
                  {"text": "The same 130.1万元 is also what the cost note names.", "cites": ["F1", "N1"]}]
        kept = kept_sentences(claims, [ok] * 4, budget=2000)
        self.assertEqual([" ".join(c["text"].split()[:2]) for c, _v in kept], ["Operating costs", "Taxes and", "The same"],
                         "the repeat of F1's amount is out; a sentence that cites more than the first one did is another statement")

    def test_the_same_ref_of_two_accounts_is_not_the_same_figure(self):
        """A ref is only meant inside its own account: F1 of the long-term loans and F1 of the loans due in a year are two figures (review of
        2026-12-11 reproduced the second account's whole sentence dropped)."""
        from fdd_utils.agent.overview import kept_sentences
        claims = [{"account": "Long-term loans", "text": "截至2026年1月31日，长期借款余额为1.90亿元，含一年内到期重分类调减876.1万元。", "cites": ["F1", "F2"]},
                  {"account": "NCL due within one year", "text": "截至2026年1月31日，一年内到期的非流动负债余额为876.1万元。", "cites": ["F1"]}]
        self.assertEqual(len(kept_sentences(claims, [{"verdict": "verified"}] * 2, budget=2000)), 2)

    def test_a_second_sentence_that_says_something_new_about_the_same_figure_stays(self):
        from fdd_utils.agent.overview import kept_sentences
        claims = [{"account": "A", "text": "截至2026年1月31日，长期借款余额为1.90亿元。", "cites": ["F1"]},
                  {"account": "A", "text": "上述1.90亿元长期借款以目标物业及土地使用权全额抵押，未见逾期。", "cites": ["F1"]}]
        self.assertEqual(len(kept_sentences(claims, [{"verdict": "verified"}] * 2, budget=2000)), 2)

    def test_a_short_new_fact_at_the_end_of_a_repeated_sentence_is_not_a_repeat(self):
        """A review of 1e0f2ca: the same cash balance with 'is frozen' added was dropped, 8 new pairs of letters of 39 under a 40% share."""
        from fdd_utils.agent.overview import kept_sentences
        ok = [{"verdict": "verified"}] * 2
        for first, second in (("Cash at bank and on hand of CNY7.90 million at 31 January 2026.", "Cash at bank and on hand of CNY7.90 million at 31 January 2026 is frozen."),
                              ("截至2026年1月31日，目标公司货币资金余额790.1万元。", "截至2026年1月31日，目标公司货币资金余额790.1万元已全部受限。")):
            claims = [{"account": "Cash", "text": first, "cites": ["F1"]}, {"account": "Cash", "text": second, "cites": ["F1"]}]
            self.assertEqual(len(kept_sentences(claims, ok, budget=2000)), 2, second)
        # a review of fc289d7: two characters or one word are a fact too (逾期, 受限, nil), and a plural or a reworded label is not
        for first, second in (("截至2026年1月31日，长期借款余额为1.90亿元。", "截至2026年1月31日，长期借款余额为1.90亿元，逾期。"),
                              ("截至2026年1月31日，货币资金余额为790.1万元。", "截至2026年1月31日，货币资金余额为790.1万元（受限）。"),
                              ("Cash was CNY7.90 million at 31 January 2026.", "Cash was CNY7.90 million at 31 January 2026, nil restricted.")):
            claims = [{"account": "A", "text": first, "cites": ["F1"]}, {"account": "A", "text": second, "cites": ["F1"]}]
            self.assertEqual(len(kept_sentences(claims, ok, budget=2000)), 2, second)
        again = [{"account": "A", "text": "Operating costs for the 1 month ended 31 January 2026 were CNY1.30 million.", "cites": ["F1"]},
                 {"account": "A", "text": "Operating costs for the 1 months ended 31 January 2026 were CNY1.30 million.", "cites": ["F1"]}]
        self.assertEqual(len(kept_sentences(again, ok, budget=2000)), 1, "a plural is not a new fact")

    def test_a_whole_number_before_a_unit_is_an_amount_too(self):
        from fdd_utils.agent.overview import kept_sentences
        claims = [{"account": "A", "text": "2024年度营业外收入为10万元。", "cites": ["F1"]}, {"account": "A", "text": "2024年营业外收入10万元。", "cites": ["F1"]}]
        self.assertEqual(len(kept_sentences(claims, [{"verdict": "verified"}] * 2, budget=2000)), 1)

    def test_a_refused_sentence_and_an_exact_repeat_are_still_left_out(self):
        from fdd_utils.agent.overview import kept_sentences
        claims = [{"text": "甲为10.5万元。", "cites": ["F1"]}, {"text": "甲为10.5万元。", "cites": ["F1"]}, {"text": "乙为20.5万元。", "cites": ["F2"]}]
        kept = kept_sentences(claims, [{"verdict": "verified"}, {"verdict": "verified"}, {"verdict": "failed"}], budget=2000)
        self.assertEqual(len(kept), 1)

    def test_a_sentence_is_a_repeat_only_when_it_is_nearly_the_same_words_and_adds_nothing(self):
        """Reviews of 59763de and 1f496ac: a set of characters (then pairs of them, negations, stop words) kept deleting a different fact, one pattern after
        another. The band loses a repeated line it shows twice, which a person sees; it must not lose a fact. So: nearly the same wording AND nothing new."""
        from fdd_utils.agent.overview import kept_sentences
        verified = [{"verdict": "verified"}, {"verdict": "verified"}]

        def kept(a, b):
            claims = [{"text": a, "account": "X", "cites": ["F1"]}, {"text": b, "account": "X", "cites": ["F1"]}]
            return len(kept_sentences(claims, verified, budget=10000))
        for first, second in (("截至2026年1月31日，未分配利润累计亏损4,509.8万元，目标公司已确认利润分配。", "截至2026年1月31日，目标公司未确认4,509.8万元利润分配。"),
                              ("Amounts due from related parties were CNY4.57 million.", "Amounts due to related parties were CNY4.57 million."),
                              ("长期应付款科目未确认融资费用4,509.8万元。", "长期应付款余额为4,509.8万元（未确认当期利息）。"),
                              ("2025年末应收关联方款项457.0万元，应付关联方款项已结清。", "2025年末应付关联方款项457.0万元。"),
                              ("Operating costs for the 1 month ended 31 January 2026 were CNY1.30 million.", "Operating costs for the 1 month ended 31 January 2026 were not CNY1.30 million."),
                              ("借款1.90亿元，较上年末持平。", "借款1.90亿元，较上年末持平，已全部受限。"),
                              # a review of e41892f: the words taken out are the negation, a figure that is not an amount, or the scope
                              ("Cash at bank and on hand of CNY7.90 million was not restricted.", "Cash at bank and on hand of CNY7.90 million was restricted."),
                              ("截至2026年1月31日，长期借款余额1.90亿元未逾期。", "截至2026年1月31日，长期借款余额1.90亿元逾期。"),
                              ("截至2026年1月31日，应收账款余额为23.8万元，坏账准备计提比例为50%。", "截至2026年1月31日，应收账款余额为23.8万元，坏账准备计提比例为100%。"),
                              ("2024年度营业收入为100.0万元。", "2025年度营业收入为100.0万元。"),
                              ("2025年末应收关联方款项及应付关联方款项合计457.0万元。", "2025年末应付关联方款项457.0万元。")):
            self.assertEqual(kept(first, second), 2, second)
        for first, second in (("Operating costs for the 1 month ended 31 January 2026 were CNY1.30 million.", "Operating costs for the 1 months ended 31 January 2026 were CNY1.30 million."),
                              ("2024年度营业外收入为10万元。", "2024年营业外收入10万元。"), ("甲为3千万元。", "甲为3千万元。")):
            self.assertEqual(kept(first, second), 1, second)

    def test_one_month_is_not_months(self):
        from types import SimpleNamespace
        from fdd_utils.agent.controller import AgentController
        for months, words in ((1, "the 1 month ended 31 January 2026"), (3, "the 3 months ended 31 March 2026")):
            end = {1: "2026-01-31", 3: "2026-03-31"}[months]
            me = SimpleNamespace(language="Eng", session=SimpleNamespace(contracts={"OC": SimpleNamespace(statement_type="IS")}))
            labels = AgentController._period_labels(me, "OC", {"periods": [end], "annualization": {"months": months}})
            self.assertEqual(labels[end], words)

    def test_one_month_in_chinese_is_not_1_1(self):
        """2026-12-11 (neon, on a Chinese deck): 税金及附加 and 财务费用 were written 2026年1-1月."""
        from types import SimpleNamespace
        from fdd_utils.agent.controller import AgentController
        for months, words in ((1, "2026年1月"), (3, "2026年1-3月")):
            end = {1: "2026-01-31", 3: "2026-03-31"}[months]
            me = SimpleNamespace(language="Chn", session=SimpleNamespace(contracts={"OC": SimpleNamespace(statement_type="IS")}))
            labels = AgentController._period_labels(me, "OC", {"periods": [end], "annualization": {"months": months}})
            self.assertEqual(labels[end], words)


class TableSizeIsTheNet(unittest.TestCase):
    """A table with no total of its own is sized as the account's balance is: its lines of one period with their signs, or the row the table calls
    the net. Added by absolute value, +100,000 three times against -90,000 three times read as 570,000 (a net of 30,000) and a cost / depreciation /
    net book value table as three times its net (reviews of 2026-12-10, 2026-12-11)."""

    def kept(self, rows, assets=10000000.0, key="AP"):
        kept, dropped = H._select_presentation_tables([({"mapping_key": key, "_statement_type": "BS"}, {"rows": rows})], None, {"liabilities": assets, "assets": assets})
        return kept, dropped

    def test_offsetting_lines_are_their_net(self):
        rows = [{"label": f"up{i}", "values": {"2025-12-31": 100000.0}} for i in range(3)] + [{"label": f"down{i}", "values": {"2025-12-31": -90000.0}} for i in range(3)]
        kept, dropped = self.kept(rows)
        self.assertEqual(kept, [], "a net of 30,000 is 0.3% of 10,000,000")
        self.assertIn("not material enough", dropped[0][1])

    def test_a_net_row_is_the_account_and_is_not_added_to_what_it_sums(self):
        rows = [{"label": "原值", "values": {"2025-12-31": 150000.0}}, {"label": "原值二", "values": {"2025-12-31": 150000.0}},
                {"label": "累计折旧", "values": {"2025-12-31": -50000.0}}, {"label": "累计折旧二", "values": {"2025-12-31": -50000.0}},
                {"label": "净值", "values": {"2025-12-31": 200000.0}}]
        kept, dropped = self.kept(rows)
        self.assertEqual(kept, [], "200,000 is 2%, not the 6% that adding the three sections made")
        self.assertIn("not material enough", dropped[0][1])

    def test_a_line_with_net_in_its_name_is_not_the_account(self):
        """2026-12-11 review: one 水电费净额 of 50,000 among four lines of 625,000 stood for the whole 2.55M account, which read 0.5%."""
        rows = [{"label": f"line{i}", "values": {"2025-12-31": 625000.0}} for i in range(4)] + [{"label": "水电费净额", "values": {"2025-12-31": 50000.0}}]
        kept, _dropped = self.kept(rows)
        self.assertEqual(len(kept), 1, "2,550,000 is 25.5% of 10,000,000")

    def test_a_line_that_only_mentions_the_net_is_not_the_account(self):
        """2026-12-11 review: 报废资产净值转销 of 50,000 among four lines of 625,000 (a 2.55M account) read 0.5% and the table was dropped."""
        for label in ("报废资产净值转销", "Net book value written off", "水电费净额"):
            rows = [{"label": f"line{i}", "values": {"2025-12-31": 625000.0}} for i in range(4)] + [{"label": label, "values": {"2025-12-31": 50000.0}}]
            kept, _dropped = self.kept(rows)
            self.assertEqual(len(kept), 1, label)
        rows = [{"label": "房屋-原值-一期", "values": {"2025-12-31": 150000.0}}, {"label": "房屋-净值-一期", "values": {"2025-12-31": 90000.0}}] \
            + [{"label": f"其他{i}", "values": {"2025-12-31": 0.0}} for i in range(3)]
        kept, dropped = self.kept(rows, assets=3000000.0)
        self.assertEqual(kept, [], "a part of the name that ends in 净值 makes it the net: 90,000 is 3%")

    def test_a_net_named_line_is_the_account_only_in_a_roll_of_cost_and_depreciation(self):
        """A review of fc289d7: 报废资产净值-转销 of 50,000 split at its dash into a part that ends in 净值 and stood for a 2.55M expense account; and a
        roll with a heading 净值（期末） was summed as cost + depreciation + net."""
        rows = [{"label": f"line{i}", "values": {"2025-12-31": 625000.0}} for i in range(4)] + [{"label": "报废资产净值-转销", "values": {"2025-12-31": 50000.0}}]
        kept, _dropped = self.kept(rows)
        self.assertEqual(len(kept), 1, "no cost or depreciation in the table: the line is a line")
        rows = [{"label": "原值", "is_header": True}, {"label": "房屋", "values": {"2025-12-31": 150000.0}},
                {"label": "累计折旧", "is_header": True}, {"label": "房屋", "values": {"2025-12-31": -50000.0}},
                {"label": "净值（期末）", "is_header": True}, {"label": "房屋", "values": {"2025-12-31": 100000.0}}] + \
               [{"label": f"其他{i}", "values": {"2025-12-31": 0.0}} for i in range(3)]
        kept, _dropped = self.kept(rows, assets=3000000.0)
        self.assertEqual(kept, [], "the net is 100,000, 3.3% of 3,000,000: a bracket after the heading does not make it a line of the account")

    def test_a_roll_whose_sections_are_called_cost_and_depreciation_is_a_roll(self):
        """A review of 59763de: sections headed 成本, 折旧 and 账面净值 (no 原值, no 累计) were summed with their signs, 600k - 360k + 240k = 480k, 6% and
        admitted; the net is 240k, 3% of 8,000,000."""
        rows = [{"label": "成本", "is_header": True}] + [{"label": f"成本{i}", "values": {"2025-12-31": 120000.0}} for i in range(5)] \
            + [{"label": "折旧", "is_header": True}] + [{"label": f"折旧{i}", "values": {"2025-12-31": -72000.0}} for i in range(5)] \
            + [{"label": "账面净值", "is_header": True}] + [{"label": f"净值{i}", "values": {"2025-12-31": 48000.0}} for i in range(5)]
        kept, dropped = self.kept(rows, assets=8000000.0)
        self.assertEqual(kept, [], dropped)
        self.assertIn("not material enough", dropped[0][1])

    def test_a_receivable_with_a_provision_and_one_net_line_is_not_a_roll_and_a_lease_roll_called_asset_cost_is(self):
        """A review of 1f496ac: 坏账减值准备 beside one 单项计提客户-账面净值 made a receivable of 2.55M read 50,000 (0.5%) and lose its table; 资产成本 /
        折旧及摊销 / 账面净值 sections were added with their signs (100万 instead of the net 50万) and a table of 3.3% stayed."""
        rows = [{"label": f"客户{i}", "values": {"2025-12-31": 1000000.0}} for i in range(3)] + [{"label": "坏账减值准备", "values": {"2025-12-31": -500000.0}},
                                                                                              {"label": "单项计提客户-账面净值", "values": {"2025-12-31": 50000.0}}]
        kept, dropped = self.kept(rows, assets=10000000.0)
        self.assertEqual(len(kept), 1, dropped)
        rows = [{"label": "资产成本", "is_header": True}] + [{"label": f"租赁{i}", "values": {"2025-12-31": 160000.0}} for i in range(5)] \
            + [{"label": "折旧及摊销", "is_header": True}] + [{"label": f"累计{i}", "values": {"2025-12-31": -60000.0}} for i in range(5)] \
            + [{"label": "账面净值", "is_header": True}] + [{"label": f"净额{i}", "values": {"2025-12-31": 100000.0}} for i in range(5)]
        kept, dropped = self.kept(rows, assets=15000000.0)
        self.assertEqual(kept, [], dropped)
        self.assertIn("not material enough", dropped[0][1])

    def test_an_expense_account_with_an_impairment_line_is_not_a_roll(self):
        """A review of 59763de: 存货减值准备 of 500,000 made a 2.55M expense account a roll of cost and depreciation, 报废资产净值 - 转销 of 50,000 became its
        net, and the account read 0.5% and lost its table."""
        rows = [{"label": f"费用{i}", "values": {"2025-12-31": 500000.0}} for i in range(3)] + [{"label": "存货减值准备", "values": {"2025-12-31": 500000.0}},
                                                                                              {"label": "报废资产净值 - 转销", "values": {"2025-12-31": 50000.0}}]
        kept, dropped = H._select_presentation_tables([({"mapping_key": "GA", "_statement_type": "IS"}, {"rows": rows})], None, {"revenue": 10000000.0, "cost": 10000000.0})
        self.assertEqual(len(kept), 1, dropped)
        a_roll = [{"label": "原值", "is_header": True}, {"label": "房屋", "values": {"2025-12-31": 150000.0}}, {"label": "减值准备", "is_header": True},
                  {"label": "房屋", "values": {"2025-12-31": -50000.0}}, {"label": "净值", "is_header": True}, {"label": "房屋", "values": {"2025-12-31": 100000.0}}] + \
                 [{"label": f"其他{i}", "values": {"2025-12-31": 0.0}} for i in range(3)]
        kept, dropped = self.kept(a_roll, assets=3000000.0)
        self.assertEqual(kept, [], "a balance-sheet roll that has an impairment section is still a roll: its net is 100,000, 3.3%")

    def test_several_net_book_values_are_added(self):
        rows = [{"label": f"项目{i}净值", "values": {"2025-12-31": 200000.0}} for i in range(5)]
        kept, _dropped = self.kept(rows)
        self.assertEqual(len(kept), 1, "five nets of 200,000 are 10% of 10,000,000, not the 2% of the largest")

    def test_the_lines_under_a_section_headed_net_are_the_net(self):
        rows = [{"label": "原值", "is_header": True}, {"label": "房屋", "values": {"2025-12-31": 150000.0}},
                {"label": "累计折旧", "is_header": True}, {"label": "房屋", "values": {"2025-12-31": -50000.0}},
                {"label": "净值", "is_header": True}, {"label": "房屋", "values": {"2025-12-31": 100000.0}}] + \
               [{"label": f"其他{i}", "values": {"2025-12-31": 0.0}} for i in range(3)]
        kept, dropped = self.kept(rows, assets=3000000.0)
        self.assertEqual(kept, [], "the net is 100,000, 3.3% of 3,000,000; cost, depreciation and net added made 200,000")

    def test_a_balance_that_is_material_stays_material(self):
        rows = [{"label": f"line{i}", "values": {"2025-12-31": 120000.0}} for i in range(5)]
        kept, _dropped = self.kept(rows)
        self.assertEqual(len(kept), 1, "600,000 is 6% of 10,000,000")

    def test_infinity_and_true_are_not_figures(self):
        rows = [{"label": "a", "values": {"2025-12-31": float("inf")}}, {"label": "b", "values": {"2025-12-31": True}}]
        rows += [{"label": f"line{i}", "values": {"2025-12-31": 99999.0}} for i in range(5)]
        kept, dropped = self.kept(rows, assets=1e12)
        self.assertEqual(kept, [], "an infinite cell must not make the account infinitely large")
        self.assertIn("not material enough", dropped[0][1])
        kept, _dropped = self.kept([{"label": f"l{i}", "values": {"2025-12-31": 99999.0}} for i in range(5)] + [{"label": "t", "values": {"2025-12-31": True}}],
                                   assets=9999910.0)
        self.assertEqual(kept, [], "499,995 against a 5% line of 499,995.5: a True is not one more")


class IncomeStatementHeadingsOnce(unittest.TestCase):
    """2026-12-11, the owner: the commentary follows the order of the Financials, and revenue / expense headings alternating down a column
    (费用, 营业收入, 费用, 营业收入, 费用) is not acceptable. The sheet's order interleaves the categories, so a heading is opened once."""

    ORDER = [("营业收入", "Revenue"), ("营业成本", "Expenses"), ("税金及附加", "Expenses"), ("其他利润", "Revenue"), ("销售费用", "Expenses"),
             ("管理费用", "Expenses"), ("财务费用", "Expenses"), ("营业外收入", "Revenue"), ("营业外支出", "Expenses"), ("所得税费用", "Expenses")]

    def headings(self, items):
        """What the commentary prints: a heading whenever the category changes (generation.py and gen_tables.py, both)."""
        printed, current = [], None
        for item in items:
            if item["category"] and item["category"] != current:
                printed.append(item["category"])
                current = item["category"]
        return printed

    def test_the_order_of_the_sheet_prints_each_heading_once(self):
        from fdd_utils.pptx.payloads import one_heading_per_category
        items = [{"mapping_key": k, "category": c} for k, c in self.ORDER]
        self.assertEqual(self.headings(items), ["Revenue", "Expenses", "Revenue", "Expenses", "Revenue", "Expenses"], "what it did")
        one_heading_per_category(items)
        self.assertEqual(self.headings(items), ["Revenue", "Expenses"])
        self.assertEqual([i["mapping_key"] for i in items], [k for k, _c in self.ORDER], "no account moves")

    def test_an_account_with_no_category_neither_prints_nor_breaks_the_run(self):
        from fdd_utils.pptx.payloads import one_heading_per_category
        items = [{"category": "Revenue"}, {"category": ""}, {"category": "Expenses"}, {"category": "Revenue"}]
        one_heading_per_category(items)
        self.assertEqual([i["category"] for i in items], ["Revenue", "", "Expenses", "Expenses"])

    def test_the_payload_of_a_statement_comes_out_that_way_and_a_balance_sheet_is_left_alone(self):
        mappings = {"OI": {"type": "IS", "category": "Revenue", "aliases": ["营业收入"]},
                    "COGS": {"type": "IS", "category": "Expenses", "aliases": ["营业成本"]},
                    "Other profit": {"type": "IS", "category": "Revenue", "aliases": ["其他利润"]},
                    "SE": {"type": "IS", "category": "Expenses", "aliases": ["销售费用"]},
                    "Cash": {"type": "BS", "category": "Current", "aliases": ["货币资金"]},
                    "AP": {"type": "BS", "category": "Current", "aliases": ["应付账款"]}}
        income = pd.DataFrame({"item": ["营业收入", "营业成本", "其他利润", "销售费用"], "2025": [4, 3, 2, 1]})
        balance = pd.DataFrame({"item": ["货币资金", "应付账款"], "2025": [2, 1]})
        results = {k: {"content": f"{k}的评述。"} for k in mappings}
        payloads = build_pptx_structured_payloads(results, mappings, {"income_statement": income, "balance_sheet": balance},
                                                  {k: _frame() for k in mappings})
        self.assertEqual([i["mapping_key"] for i in payloads["IS"]], ["OI", "COGS", "Other profit", "SE"], "the order of the sheet")
        self.assertEqual([i["category"] for i in payloads["IS"]], ["Revenue", "Expenses", "Expenses", "Expenses"])
        self.assertEqual([i["category"] for i in payloads["BS"]], ["Current", "Current"])


class EnglishDeckFromAChineseBook(unittest.TestCase):
    """2026-12-11, the owner: an English deck is English all through, the commentary, the executive summary and every table included, and a
    databook in the other language is handled with what the project remembers (mappings.yml) or by translation. Measured on a Chinese databook
    exported as an English deck: the headings and the frame were English, the rows of the tables (货币资金), the names in the bullets and the
    unit (人民币千元) were not, and the writer was told to write 万元 and 亿元 (an English summary read 1.90亿元)."""

    def test_an_account_has_one_english_name_and_the_chinese_label_finds_it(self):
        from fdd_utils.pptx.payloads import _translate_statement_row_label_to_english as to_en
        mappings = load_mappings()
        for label, name in (("货币资金", "Cash at bank and on hand"), ("应付账款", "Accounts payable"), ("营业收入", "Operating income"),
                            ("税金及附加", "Taxes and surcharges"), ("递延所得税资产", "Deferred tax assets"), ("其他应付款", "Other payables"),
                            ("流动资产合计", "Total current assets"), ("利润/（亏损）总额", "Profit before taxation"), ("Cash at bank", "Cash at bank")):
            self.assertEqual(to_en(label, mappings), name, label)

    def test_every_chinese_alias_the_project_remembers_comes_out_in_english(self):
        from fdd_utils.pptx.payloads import _translate_statement_row_label_to_english as to_en
        from fdd_utils.financial_common import contains_chinese_text
        mappings = load_mappings()
        left = [alias for key, conf in mappings.items() for alias in (conf.get("aliases") or [])
                if contains_chinese_text(alias) and key != "NCL" and contains_chinese_text(to_en(alias, mappings))]
        self.assertEqual(left, [], "an alias that no English name was found for")

    def test_the_statements_come_out_in_english_and_what_is_not_known_is_left_and_counted(self):
        from fdd_utils.pptx.payloads import english_statement_frames
        mappings = load_mappings()
        balance = pd.DataFrame({"项目": ["流动资产", "货币资金", "流动资产合计", "某某特殊科目"], "2025-12-31": [None, 100.0, 100.0, 5.0]})
        balance.attrs["note"] = "kept"
        out, left = english_statement_frames({"balance_sheet": balance, "income_statement": None, "other": 1}, mappings)
        self.assertEqual(out["balance_sheet"].iloc[:, 0].tolist()[1:3], ["Cash at bank and on hand", "Total current assets"])
        self.assertEqual(left[-1], "某某特殊科目")
        self.assertEqual(balance.iloc[1, 0], "货币资金", "the input is not changed")
        self.assertEqual(out["balance_sheet"].attrs.get("note"), "kept")
        self.assertEqual(out["other"], 1)

    def test_the_bullet_of_a_chinese_book_is_named_in_english_and_a_chinese_deck_keeps_the_chinese(self):
        mappings = {"AP": {"type": "BS", "category": "Current liabilities", "aliases": ["应付账款", "Accounts payable", "AP"]}}
        statement = pd.DataFrame({"item": ["应付账款"], "2025": [1.0]})
        payloads = build_pptx_structured_payloads({"应付账款": {"content": "text"}}, mappings, {"balance_sheet": statement}, {"应付账款": _frame()})
        item = payloads["BS"][0]
        self.assertEqual((item["display_name"], item["display_name_zh"]), ("Accounts payable", "应付账款"))

    def test_the_writer_of_an_english_report_is_told_english_amounts_and_a_chinese_one_is_not_changed(self):
        from fdd_utils.agent.controller import writer_system_prompt
        english, chinese = writer_system_prompt("Eng"), writer_system_prompt("Chn")
        self.assertIn("Amounts in CNY, never 万元 or 亿元", english)
        self.assertIn("no Chinese character in the text", english)
        self.assertNotIn("Amounts: 1亿元 or more as 亿元", english)
        self.assertIn("Amounts: 1亿元 or more as 亿元 with two decimals (6.65亿元)", chinese)
        self.assertNotIn("no Chinese character", chinese)

    def test_every_english_amount_the_writer_is_taught_reads_back_within_what_it_prints(self):
        """The evidence is 万元 with one decimal, a figure to 1,000 yuan; whatever form the writer is told to write it in, the verifier reads it back
        within the half-unit of what was printed (a billion was read as 1.9 yuan until 2026-12-11)."""
        from fdd_utils.agent.controller import english_amount
        from fdd_utils.ai.validator import display_half_ulp, extract_amount_spans
        values = [1000 * n for n in (10, 12, 59, 598, 999, 1000, 5981, 12345, 99949, 100000, 190109, 999000, 1000000, 1520000, 15200000)]
        values += [73, 3091, 9999]
        for v in values:
            text = f"The balance was {english_amount(v)} at 31 January 2026."
            found = [amount for amount, _s, _e in extract_amount_spans(text)]
            self.assertEqual(len(found), 1, text)
            written = english_amount(v)
            self.assertLessEqual(abs(found[0] - v), display_half_ulp(written) + 1e-6, f"{v} -> {written} read as {found[0]}")

    def test_a_billion_a_thousand_and_a_negative_are_read(self):
        from fdd_utils.ai.claims import _written_sign
        from fdd_utils.ai.validator import extract_amount_spans
        self.assertEqual([a for a, _s, _e in extract_amount_spans("Loans were CNY1.90 billion and CNY2bn.")], [1.9e9, 2e9])
        text = "The balance was negative CNY7.07 million."
        self.assertEqual(_written_sign(text, text.index("CNY")), "-")

    def test_the_refusal_for_a_missing_figure_names_it_in_the_language_of_the_report(self):
        from fdd_utils.agent.controller import required_figures
        view = {"totals": [{"ref": "F1", "yuan": 1300000.0}]}
        self.assertIn("CNY1.30 million", required_figures(["F1"], view, chinese=False))
        self.assertIn("130.0000万元", required_figures(["F1"], view))


class BreakdownTablesInTheLanguageOfTheReport(unittest.TestCase):
    """2026-12-11: a Chinese deck from an English databook printed 'Investment properties / Building / Cost' in its subtables, an English deck from a
    Chinese one the Chinese of the tab. The words the project knows are put in the report's language; a name stays; what is neither is counted."""

    def item(self, table):
        df = pd.DataFrame({"a": [1]})
        df.attrs["presentation_detail_table"] = table
        return {"mapping_key": "IP", "financial_data": df}

    TABLE = {"title": "Investment properties", "periods": ["2025-12-31"],
             "rows": [{"label": "Building", "values": {"2025-12-31": 5.0}, "children": [{"label": "Land use rights", "values": {}}]},
                      {"label": "Cost", "values": {"2025-12-31": 7.0}, "is_header": True},
                      {"label": "Shanghai Wanyuan Property Co., Ltd.", "values": {"2025-12-31": 1.0}},
                      {"label": "Parking licence fee rebates", "values": {"2025-12-31": 1.0}}],
             "total_row": {"label": "Net book value", "values": {"2025-12-31": 5.0}}}

    def test_an_english_tab_in_a_chinese_deck(self):
        from fdd_utils.pptx.localize import localize_payload_tables
        out, left = localize_payload_tables([self.item(self.TABLE)], load_mappings(), to_chinese=True)
        table = out[0]["financial_data"].attrs["presentation_detail_table"]
        self.assertEqual(table["title"], "投资性房地产")
        self.assertEqual([r["label"] for r in table["rows"]], ["房屋建筑物", "原值", "Shanghai Wanyuan Property Co., Ltd.", "Parking licence fee rebates"])
        self.assertEqual(table["rows"][0]["children"][0]["label"], "土地使用权")
        self.assertEqual(table["total_row"]["label"], "净值")
        self.assertEqual(left, ["Parking licence fee rebates"], "a name stays and is not counted; a phrase nobody told us is counted")
        self.assertEqual(self.TABLE["rows"][0]["label"], "Building", "the session's table is not changed")

    def test_the_two_labels_a_client_deck_still_showed_in_english_are_put_in_chinese(self):
        """The log of a real run: '2 breakdown-table label(s) left in the databook's language: Rental revenue, Management income' (2026-12-11)."""
        from fdd_utils.pptx.localize import localize_payload_tables, translate_label
        table = {"title": "Revenue", "rows": [{"label": "Rental revenue", "values": {}}, {"label": "Management income", "values": {}}], "total_row": {"label": "Total", "values": {}}}
        out, left = localize_payload_tables([self.item(table)], load_mappings(), to_chinese=True)
        got = out[0]["financial_data"].attrs["presentation_detail_table"]
        self.assertEqual([r["label"] for r in got["rows"]], ["租金收入", "管理费收入"])
        self.assertEqual(left, [])
        self.assertEqual(translate_label("租金收入", False, None), "Rental income", "the reverse keeps the first English wording of a Chinese one")
        self.assertEqual(translate_label("物业管理费收入", False, None), "Property management fee income")

    def test_a_chinese_tab_in_an_english_deck(self):
        from fdd_utils.pptx.localize import localize_payload_tables
        table = {"title": "投资性房地产", "rows": [{"label": "房屋建筑物", "values": {}}, {"label": "累计折旧", "values": {}}, {"label": "上海某某有限公司", "values": {}},
                                              {"label": "车位使用费返还", "values": {}}], "total_row": {"label": "净值", "values": {}}}
        out, left = localize_payload_tables([self.item(table)], load_mappings(), to_chinese=False)
        got = out[0]["financial_data"].attrs["presentation_detail_table"]
        self.assertEqual(got["title"], "Investment properties")
        self.assertEqual([r["label"] for r in got["rows"]], ["Building", "Accumulated depreciation", "上海某某有限公司", "车位使用费返还"])
        self.assertEqual(got["total_row"]["label"], "Net book value")
        self.assertEqual(left, ["车位使用费返还"])

    def test_the_column_headers_of_a_breakdown_table_are_in_the_language_of_the_report(self):
        """A Chinese deck had FY23..1M26 over three breakdown tables and 2023-12-31 over a fourth (a client deck, 2026-12-11)."""
        from fdd_utils.pptx.localize import localize_payload_tables
        table = {"title": "Cost", "periods": ["2023-12-31", "2025-12-31", "2026-01-31"], "period_labels": {"2023-12-31": "FY23", "2026-01-31": "1M26"},
                 "rows": [{"label": "Land", "values": {}}]}
        frame = self.item(table)
        frame["financial_data"].attrs["statement_type"] = "IS"
        out, _ = localize_payload_tables([frame], load_mappings(), to_chinese=True)
        got = out[0]["financial_data"].attrs["presentation_detail_table"]
        self.assertEqual(got["period_labels"], {"2023-12-31": "2023年", "2025-12-31": "2025年", "2026-01-31": "2026年1月"})
        self.assertEqual(got["rows"][0]["label"], "土地")
        self.assertEqual(table["period_labels"], {"2023-12-31": "FY23", "2026-01-31": "1M26"}, "the session's table is not changed")
        balance = self.item({"title": "Cost", "periods": ["2023-12-31"], "rows": [{"label": "Land", "values": {}}]})
        balance["financial_data"].attrs["statement_type"] = "BS"
        out, _ = localize_payload_tables([balance], load_mappings(), to_chinese=True)
        self.assertEqual(out[0]["financial_data"].attrs["presentation_detail_table"]["period_labels"], {"2023-12-31": "2023年12月31日"})
        chinese = self.item({"title": "成本", "periods": ["2023-12-31", "2026-03-31"], "period_labels": {"2023-12-31": "2023年", "2026-03-31": "2026年1-3月"},
                             "rows": [{"label": "土地", "values": {}}]})
        chinese["financial_data"].attrs["statement_type"] = "IS"
        out, _ = localize_payload_tables([chinese], load_mappings(), to_chinese=False)
        self.assertEqual(out[0]["financial_data"].attrs["presentation_detail_table"]["period_labels"], {"2023-12-31": "FY23", "2026-03-31": "3M26"})

    def test_a_name_made_of_glossary_words_is_told_part_by_part_and_a_heading_of_the_statement_is_known(self):
        from fdd_utils.pptx.localize import translate_label
        from fdd_utils.keyword_registry import translate_statement_line_to_english as heading
        self.assertEqual(translate_label("土地-一期", False, None), "Land - Phase I")
        self.assertEqual(translate_label("房屋-原值-一期", False, None), "Buildings - Cost - Phase I")
        self.assertEqual(translate_label("合计", False, None), "Total")
        self.assertEqual(translate_label("车位-一期", False, None), "车位-一期", "one part unknown: the name is left whole and counted")
        self.assertEqual([heading(x) for x in ("流动资产", "非流动负债：", "所有者权益", "收入", "费用")],
                         ["Current assets", "Non-current liabilities", "Owners' equity", "Revenue", "Expenses"])

    def test_a_table_already_in_the_right_language_is_the_same_object(self):
        from fdd_utils.pptx.localize import localize_payload_tables
        items = [self.item({"title": "Cost", "rows": [{"label": "Building", "values": {}}]}), {"mapping_key": "x", "financial_data": None}]
        out, left = localize_payload_tables(items, load_mappings(), to_chinese=False)
        self.assertTrue(all(a is b for a, b in zip(out, items)))
        self.assertEqual(left, [])


class TableSizeIsOnePeriod(unittest.TestCase):
    def test_lines_that_peak_in_different_periods_are_not_added_into_one_account(self):
        periods = ["2022-12-31", "2023-12-31", "2024-12-31", "2025-12-31", "2026-03-31"]
        rows = [{"label": f"line{i}", "values": {p: (60000.0 if j == i else 0.0) for j, p in enumerate(periods)}} for i in range(5)]
        kept, dropped = H._select_presentation_tables([({"mapping_key": "AR", "_statement_type": "BS"}, {"rows": rows})], None, {"assets": 4000000.0})
        self.assertEqual(kept, [], "60,000 of 4,000,000 is 1.5% of the assets in any period, under the 5% a receivable needs")
        self.assertIn("not material enough", dropped[0][1])
        rows = [{"label": f"line{i}", "values": {"2025-12-31": 60000.0}} for i in range(5)]
        kept, _dropped = H._select_presentation_tables([({"mapping_key": "AR", "_statement_type": "BS"}, {"rows": rows})], None, {"assets": 4000000.0})
        self.assertEqual(len(kept), 1, "the same five lines in one period are 300,000, 7.5%")


if __name__ == "__main__":
    unittest.main(verbosity=2)
