"""The QoE and NAV pages after the review of the team's own pages (2026-12-17, photos of the team's QoE and NAV pages beside ours). Free, no model, no workbook: the tables are built here
as `Bridge` objects row by row, so each case is one row and one formula.

    python ad-hoc/workbench/test_bridge_export.py

What this holds:
  * the box beside the table says why an item is there (the databook's remark, or a reason the writer found and the verifier passed) and does not copy the table's figures, quote
    "表中为[ - ]", say "以下项目仅列示，不计入上述合计。" or list the tax lines under the tax exposure again; an item with no reason is marked to be added and the delivery lists it;
  * a row the sheet hides that a total reads is drawn when it holds a zero, a dash, or a label and a note number over empty cells; a hidden row no total reads is not drawn and the
    delivery says which and why (the real NAV's 补计提总包工程质保金, whose cause is in the company's workbook and not here);
  * the layout: a label column wide enough for the long names, a gap under the blue bar, a round bullet and an underlined name for a line under an item, a long commentary that goes
    on to a second page with the title numbered, the table once, each note once and the lines under their item;
  * the NAV's adjusted net assets say that the agreed price of the target property is not in them, when the table lists its premium; "详见资产负债表概览" and "详见税务主要发现" are links
    only when the deck has those pages.

What it cannot show: how the pages look in real PowerPoint (a pass here is python-pptx reading its own file), the company's template (its footer, its stamp, its tabs), or why a row of the
company's workbook is missing from the page: that needs the workbook, and `probe_bridges.py <book> --layout` says it.
"""
from __future__ import annotations

import shutil
import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from pptx import Presentation  # noqa: E402
from pptx.util import Inches  # noqa: E402

from fdd_utils.agent import nav_qoe as NQ  # noqa: E402
from fdd_utils.pptx import bridge_slides as BS  # noqa: E402
from fdd_utils.workbook import bridges as B  # noqa: E402
from test_nav_qoe_pages import make_template, rows_of, table_of, texts_of, tmp  # noqa: E402

PENDING_ZH = "（待补充：调整原因、处理方式及影响）"
PENDING_EN = "(to be added: why it was adjusted, how it was treated and its effect)"


def row(n, label, values=None, *, note="", kind="line", hidden=False, formulas=None, texts=None, remark="", style=None):
    return B.BridgeRow(n, label, note, dict(values or {}), dict(formulas or {}), {}, dict(texts or {}), [], kind, hidden, dict(style or {}), remark)


def nav(rows, unit="人民币千元"):
    return B.Bridge("NAV", "Tab D", "B", "C", ["D"], {"D": "2025年7月31日"}, rows, [], True, [], [], unit, "注释")


def qoe(rows, unit="人民币千元", cols=("D", "E", "F")):
    periods = dict(zip(cols, ("2023年", "2024年", "2025年1-7月")))
    return B.Bridge("QoE", "Tab C", "B", "C", list(cols), periods, rows, [], True, [], [], unit, "注释")


def nav_rows(case_row=None, first_formula="=SUM(D7:D9)", extra=()):
    """A NAV table whose third adjustment row, 8, is `case_row` (a row built by the test), read or not by the subtotal at row 10 through `first_formula`."""
    rows = [
        row(5, "净资产，管理层报表口径", {"D": 313468.0}),
        row(6, "示意性调整", kind="header"),
        row(7, "计提应收账款坏账减值", {"D": -4118.0}, note=""),
        case_row or row(8, "补计提总包工程质保金", {"D": 0.0}, note="1"),
        row(9, "财务尽调费调整", {"D": -5.0}),
        row(10, "示意性调整小计", {"D": -4123.0}, kind="subtotal", formulas={"D": first_formula}),
        row(11, "净资产，示意性会计调整后", {"D": 309345.0}, kind="subtotal", formulas={"D": "=D5+D10"}),
        row(12, "其他考虑事项", kind="header"),
        row(13, "目标物业的溢价", {"D": 278278.0}, note="1"),
    ]
    return rows + list(extra)


class Rows(unittest.TestCase):
    """A row of the sheet that carries a note number and a zero, a dash or nothing: when the page draws it, and when it says why not (2026-12-17)."""

    def drawn(self, case_row, formula="=SUM(D7:D9)"):
        bridge = nav(nav_rows(case_row, formula))
        return [r.label for r in BS.display_rows(bridge)], bridge

    def test_a_visible_zero_with_a_note_number_is_drawn_as_a_dash(self):
        labels, bridge = self.drawn(row(8, "补计提总包工程质保金", {"D": 0.0}, note="1"))
        self.assertIn("补计提总包工程质保金", labels)
        by = {r.label: r for r in bridge.rows}
        self.assertEqual(BS.format_value(by["补计提总包工程质保金"], "D"), "-")
        self.assertEqual(BS.rows_not_drawn(bridge), [])

    def test_a_hidden_zero_that_the_subtotal_reads_is_drawn_and_one_it_does_not_read_is_not_and_is_said(self):
        read, _ = self.drawn(row(8, "补计提总包工程质保金", {"D": 0.0}, note="1", hidden=True))
        self.assertIn("补计提总包工程质保金", read, "=SUM(D7:D9) reads row 8")
        unread, bridge = self.drawn(row(8, "补计提总包工程质保金", {"D": 0.0}, note="1", hidden=True), formula="=D7+D9")
        self.assertNotIn("补计提总包工程质保金", unread, "=D7+D9 does not read row 8")
        self.assertEqual([(n, label, note) for n, label, note, _w in BS.rows_not_drawn(bridge)], [(8, "补计提总包工程质保金", "1")])
        self.assertIn("hides the row", BS.rows_not_drawn(bridge)[0][3])
        self.assertIn("a zero", BS.rows_not_drawn(bridge)[0][3])
        self.assertIn("no total", BS.rows_not_drawn(bridge)[0][3])

    def test_a_hidden_dash_the_subtotal_reads_is_drawn_and_one_it_does_not_is_said(self):
        for dash in ("-", "[ - ]", "–"):
            with self.subTest(dash=dash):
                case = row(8, "补计提总包工程质保金", {"D": None}, note="1", hidden=True, texts={"D": dash})
                read, bridge = self.drawn(case)
                self.assertIn("补计提总包工程质保金", read, "the formula reads the row and the cell says nothing is in it: a dash is shown")
                self.assertEqual(BS.format_value({r.label: r for r in bridge.rows}["补计提总包工程质保金"], "D"), dash)
                unread, bridge = self.drawn(case, formula="=D7+D9")
                self.assertNotIn("补计提总包工程质保金", unread)
                self.assertIn("a dash", BS.rows_not_drawn(bridge)[0][3])

    def test_a_visible_dash_is_drawn_as_it_is(self):
        labels, bridge = self.drawn(row(8, "补计提总包工程质保金", {"D": None}, note="1", texts={"D": "-"}))
        self.assertIn("补计提总包工程质保金", labels)
        self.assertEqual(BS.format_value({r.label: r for r in bridge.rows}["补计提总包工程质保金"], "D"), "-")

    def test_a_hidden_row_with_a_label_and_a_note_over_empty_cells_is_drawn_when_a_subtotal_reads_it_and_said_when_none_does(self):
        case = row(8, "补计提总包工程质保金", {"D": None}, note="1", hidden=True, kind="header")
        read, _ = self.drawn(case)
        self.assertIn("补计提总包工程质保金", read, "a formula that reads the row is the evidence that it is one of the total's lines")
        unread, bridge = self.drawn(case, formula="=D7+D9")
        self.assertNotIn("补计提总包工程质保金", unread)
        self.assertIn("empty value cells", BS.rows_not_drawn(bridge)[0][3])

    def test_a_hidden_spacer_and_a_hidden_heading_with_no_note_are_not_rows_of_the_table_and_are_not_said(self):
        spacer = row(8, "", {"D": None}, hidden=True, kind="blank")
        read, bridge = self.drawn(spacer)
        self.assertNotIn("", read)
        self.assertEqual(BS.rows_not_drawn(bridge), [])
        heading, bridge = self.drawn(row(8, "Detail", {"D": None}, hidden=True, kind="header"))
        self.assertNotIn("Detail", heading, "a hidden heading no figure sits under is not drawn")
        self.assertEqual(BS.rows_not_drawn(bridge), [], "and it carries no note number or figure, so there is nothing to say")

    def test_a_hidden_row_with_a_figure_no_total_reads_is_left_to_the_finding_that_already_lists_it(self):
        labels, bridge = self.drawn(row(8, "Hidden detail", {"D": 5.0}, note="1", hidden=True), formula="=D7+D9")
        self.assertNotIn("Hidden detail", labels)
        self.assertEqual(BS.rows_not_drawn(bridge), [])
        self.assertEqual([r.label for r in bridge.hidden_with_values()], ["Hidden detail"])

    def test_the_row_is_in_the_table_the_page_draws_with_its_note_and_a_dash(self):
        directory = tmp()
        template = make_template(str(Path(directory) / "template.pptx"))
        deck = str(Path(directory) / "deck.pptx")
        shutil.copy(template, deck)
        bridge = nav(nav_rows(row(8, "补计提总包工程质保金", {"D": None}, note="1", hidden=True, texts={"D": "-"})))
        added = BS.append_bridge_slides(deck, template, {"NAV": bridge}, language="chinese")
        table = rows_of(table_of(Presentation(deck).slides[1]))
        self.assertIn(["补计提总包工程质保金", "1", "-"], table)
        self.assertEqual(added[0]["hidden_drawn"], ["补计提总包工程质保金"])
        self.assertEqual(added[0]["rows_not_drawn"], [])

    def test_the_delivery_says_which_rows_are_not_drawn_and_why(self):
        directory = tmp()
        template = make_template(str(Path(directory) / "template.pptx"))
        deck = str(Path(directory) / "deck.pptx")
        shutil.copy(template, deck)
        bridge = nav(nav_rows(row(8, "补计提总包工程质保金", {"D": 0.0}, note="1", hidden=True), "=D7+D9"))
        added = BS.append_bridge_slides(deck, template, {"NAV": bridge}, language="chinese")
        found = {c: (sev, msg) for c, sev, msg in NQ.findings_for(type("L", (), {"ambiguous": {}, "bridges": {"NAV": bridge, "QoE": bridge}, "candidates": []})(), added, "")}
        severity, message = found["BRIDGE_ROWS_NOT_DRAWN"]
        self.assertEqual(severity, "info", "a row the team has and the sheet hides is something to look at, not a reason to hold the deck")
        self.assertIn("row 8 (补计提总包工程质保金, note 1)", message)
        self.assertIn("hides the row", message)


class RightBox(unittest.TestCase):
    """What the box beside the table says (2026-12-17): why an item is there, from the databook; what is missing where it says nothing; no copy of the table's figures."""

    def setUp(self):
        self.dir = tmp()
        self.template = make_template(str(Path(self.dir) / "template.pptx"))
        self.deck = str(Path(self.dir) / "deck.pptx")

    def box(self, bridge, language="chinese", kind=None, **kwargs):
        shutil.copy(self.template, self.deck)
        added = BS.append_bridge_slides(self.deck, self.template, {bridge.kind: bridge}, language=language, **kwargs)
        slides = list(Presentation(self.deck).slides)
        return added[0], [texts_of(s)["textMainBullets"] for s in slides[1:]]

    def qoe_rows(self, **second):
        return [
            row(4, "EBITDA，审定数/管理层数", {"D": 28456.0, "E": 21604.0, "F": 11117.0}),
            row(5, "示意性会计调整", kind="header"),
            row(6, "计提应收账款坏账减值", {"D": 0.0, "E": 0.0, "F": -4118.0}, note="1", remark="该笔应收账款账龄已超过2年，管理层预计无法收回，已全额计提坏账准备。"),
            row(7, "成本费用截止性调整", {"D": -293.0, "E": -317.0, "F": 442.0}, note="2", kind="subtotal", formulas={"D": "=SUM(D8:D9)"}),
            row(8, "税金及附加截止性调整及补计提", {"D": -622.0, "E": -648.0, "F": 432.0}, remark=second.get("child", "")),
            row(9, "外包服务费截止性调整", {"D": 254.0, "E": None, "F": None}),
            row(10, "财务尽调费调整", {"D": 81.0, "E": -86.0, "F": 0.0}, note="3"),
            row(11, "EBITDA，示意性会计调整后", {"D": 28244.0, "E": 21201.0, "F": 7441.0}, kind="subtotal", formulas={"D": "=D4+D6+D7+D10"}),
            row(12, "其他考虑事项", kind="header"),
            row(13, "租赁佣金摊销影响", {"D": None, "E": None, "F": None}, note="5", texts={"D": "[ - ]", "E": "[ - ]", "F": "[ - ]"}),
        ]

    def test_an_item_says_the_databooks_remark_and_nothing_of_the_tables_figures(self):
        added, boxes = self.box(qoe(self.qoe_rows()))
        text = "\n".join(boxes)
        self.assertIn("1. 计提应收账款坏账减值：该笔应收账款账龄已超过2年，管理层预计无法收回，已全额计提坏账准备。", text)
        for figure in ("-411.8", "411.8万元", "-29.3万元", "2023年为", "2025年1-7月为", "为-"):
            self.assertNotIn(figure, text, "the table beside the box already shows it")
        self.assertEqual(added["remark_items"], 1)

    def test_no_line_says_the_table_has_a_dash_or_that_the_items_are_not_in_the_total(self):
        for language in ("chinese", "english"):
            with self.subTest(language=language):
                added, boxes = self.box(qoe(self.qoe_rows()), language)
                text = "\n".join(boxes)
                for phrase in ("表中为", "the table has", "以下项目仅列示", "listed only", "不计入上述合计", "not included in the total"):
                    self.assertNotIn(phrase, text)
                self.assertIn("5. ", text, "the item is still there, numbered as the table numbers it")

    def test_an_item_with_no_remark_is_marked_to_be_added_in_either_language(self):
        _added, zh = self.box(qoe(self.qoe_rows()), "chinese")
        self.assertIn("2. 成本费用截止性调整：" + PENDING_ZH, "\n".join(zh))
        self.assertIn("5. 租赁佣金摊销影响：" + PENDING_ZH, "\n".join(zh))
        _added, en = self.box(qoe(self.qoe_rows(), unit="RMB'000"), "english")
        self.assertIn("2. 成本费用截止性调整: " + PENDING_EN, "\n".join(en))

    def test_the_delivery_lists_the_items_that_wait_for_a_reason_and_it_does_not_hold_the_deck(self):
        added, _boxes = self.box(qoe(self.qoe_rows()))
        self.assertEqual(added["reasons_missing"], ["成本费用截止性调整", "财务尽调费调整", "租赁佣金摊销影响"])
        bridge = qoe(self.qoe_rows())
        found = {c: (sev, msg) for c, sev, msg in NQ.findings_for(type("L", (), {"ambiguous": {}, "bridges": {"QoE": bridge, "NAV": bridge}, "candidates": []})(), [added], "")}
        severity, message = found["BRIDGE_ITEM_CAUSES_NOT_WRITTEN"]
        self.assertEqual(severity, "info")
        self.assertIn("3 of them have no reason", message)
        for name in ("成本费用截止性调整", "财务尽调费调整", "租赁佣金摊销影响"):
            self.assertIn(name, message)
        self.assertNotIn("计提应收账款坏账减值", message, "an item with a remark is not on the list")

    def test_a_line_under_an_item_is_there_only_with_a_reason_of_its_own_as_a_round_bullet_with_an_underlined_name(self):
        _added, none = self.box(qoe(self.qoe_rows()))
        self.assertNotIn("税金及附加截止性调整及补计提", "\n".join(none), "a line with no reason of its own is in the table and not again in the box")
        self.assertNotIn("外包服务费截止性调整", "\n".join(none))
        shutil.copy(self.template, self.deck)
        BS.append_bridge_slides(self.deck, self.template, {"QoE": qoe(self.qoe_rows(child="按季度计提房产税和土地使用税，尽调期间存在截止性差异，已做补计提。"))}, language="chinese")
        box = next(s for s in Presentation(self.deck).slides[1].shapes if s.name == "textMainBullets")
        paragraph = next(p for p in box.text_frame.paragraphs if "税金及附加截止性调整及补计提" in p.text)
        self.assertEqual([r.text for r in paragraph.runs], ["• ", "税金及附加截止性调整及补计提", "：按季度计提房产税和土地使用税，尽调期间存在截止性差异，已做补计提。"])
        self.assertEqual([bool(r.font.underline) for r in paragraph.runs], [False, True, False], "the name is underlined, the bullet and the reason are not")
        parent = next(i for i, p in enumerate(box.text_frame.paragraphs) if p.text.startswith("2. 成本费用截止性调整"))
        self.assertTrue(box.text_frame.paragraphs[parent + 1].text.startswith("• 税金及附加"), "it follows its item")

    def test_the_tax_lines_under_the_tax_exposure_are_not_listed_again_and_the_fixed_sentence_names_them(self):
        tax = [
            row(5, "净资产，管理层报表口径", {"D": 313468.0}),
            row(6, "净资产，示意性会计调整后", {"D": 313468.0}, kind="subtotal", formulas={"D": "=D5"}),
            row(7, "其他考虑事项", kind="header"),
            row(8, "税务风险敞口", {"D": -175059.0}, note="6", kind="subtotal", formulas={"D": "=SUM(D9:D12)"}),
            row(9, "房产税", {"D": -2993.0}), row(10, "增值税", {"D": -1061.0}),
            row(11, "印花税", {"D": -49.0}), row(12, "所得税", {"D": -170956.0}),
        ]
        schedule = BS.item_schedule(nav(tax), "chinese")
        self.assertEqual([p["type"] for p in schedule], ["heading", "item"], "no child, so no four lines of amounts the table has")
        self.assertEqual(schedule[1]["why"], "尽调期间，目标公司主要存在房产税、增值税、印花税以及所得税的税务风险敞口，详见税务主要发现。")

    def test_the_default_export_asks_no_model_for_anything(self):
        """The pages are written from the cells (agent.nav_qoe_band python): item_schedule, _plan and append_bridge_slides take no model, no client and no config."""
        import inspect
        for function in (BS.item_schedule, BS._plan, BS.append_bridge_slides, BS.rows_not_drawn):
            self.assertNotIn("client", " ".join(inspect.signature(function).parameters), function.__name__)
        source = Path(BS.__file__).read_text(encoding="utf-8")
        for word in ("AIClient", "call_model", "from ..ai", "from fdd_utils.ai.client"):
            self.assertNotIn(word, source)


class Layout(unittest.TestCase):
    def setUp(self):
        self.dir = tmp()
        self.template = make_template(str(Path(self.dir) / "template.pptx"))
        self.deck = str(Path(self.dir) / "deck.pptx")

    def add(self, bridge, language="chinese", **kwargs):
        shutil.copy(self.template, self.deck)
        added = BS.append_bridge_slides(self.deck, self.template, {bridge.kind: bridge}, language=language, **kwargs)
        return added[0], list(Presentation(self.deck).slides)[1:]

    def test_the_longest_names_of_a_qoe_are_on_one_line_in_the_wide_table(self):
        """The two longest names of the team's QoE wrapped to two lines in ours and sit on one in theirs (photos of each, 2026-12-17): the figure columns are as wide as they need to be
        and the label column has the rest. The names here are of the same length (16 and 17 characters) and the same indent."""
        long_a, long_b = "还原无法收回的租户租金及物管费用", "关联方往来款及其他应付款截止性调整"      # 16 and 17 characters
        rows = [
            row(4, "EBITDA，审定数/管理层数", {"D": 28456.0, "E": 21604.0, "F": 11117.0}),
            row(5, "示意性会计调整", kind="header"),
            row(6, long_a, {"D": 76.0, "E": 332.0, "F": 9.0}, note="2", style={"indent": 2, "italic": True}),
            row(7, long_b, {"D": -3783.0, "E": None, "F": 4118.0}, note="4", style={"indent": 1}),
            row(8, "EBITDA，正常化调整后", {"D": 24460.0, "E": 21201.0, "F": 11559.0}, kind="subtotal", formulas={"D": "=D4+D6+D7"}, style={"bold": True, "filled": True}),
        ]
        _added, slides = self.add(qoe(rows))
        table = table_of(slides[0])
        label_width = int(table.columns[0].width) / 914400
        for label, indent in ((long_a, 2), (long_b, 1)):
            usable = label_width - 0.04 - (0.04 + 0.12 * indent)
            self.assertEqual(BS._lines_of(label, usable, 8.0, True), 1, f"{label}: {usable:.2f} in of room")
        heights = {int(r.height) for r in table.rows}
        self.assertEqual(len(heights), 1, "no row is taller than the others: none wraps")
        self.assertEqual(sum(int(c.width) for c in table.columns), int(table.columns[0].width) + sum(int(c.width) for c in list(table.columns)[1:]))
        for j in range(2, 5):
            self.assertGreaterEqual(int(table.columns[j].width) / 914400, 0.62, "a period header and a figure still fit their column")

    def test_the_figure_columns_are_as_wide_as_the_widest_thing_in_them(self):
        rows = [row(4, "净资产", {"D": 1234567890.0}), row(5, "总计", {"D": 2.0}, kind="subtotal", formulas={"D": "=D4"})]
        _added, slides = self.add(nav(rows))
        table = table_of(slides[0])
        self.assertGreater(int(table.columns[1].width), int(Inches(0.9)), "a ten-digit figure is not cut to a narrow column")

    def test_the_text_starts_below_the_blue_bar_with_a_gap(self):
        _added, slides = self.add(qoe([row(4, "EBITDA", {"D": 1.0, "E": 2.0, "F": 3.0}), row(5, "小计", {"D": 1.0, "E": 2.0, "F": 3.0}, kind="subtotal", formulas={"D": "=D4"})]))
        shapes = {s.name: s for s in slides[0].shapes}
        bar, box = shapes["Text-commentary"], shapes["textMainBullets"]
        self.assertGreaterEqual(int(box.top) - (int(bar.top) + int(bar.height)), BS.BODY_GAP, "the first line is not at the bar's edge")
        self.assertEqual(BS.BODY_GAP, 91_440)

    def long_remarks(self, n=6):
        text = "管理层表示该事项系因历史期间的会计处理不一致所致，我方已按权责发生制对相关期间进行了截止性调整，并对后续期间的影响进行了复核，相关调整已反映在上表中。" * 2
        rows = [row(4, "EBITDA，审定数/管理层数", {"D": 28456.0, "E": 21604.0, "F": 11117.0}), row(5, "示意性会计调整", kind="header")]
        n_row = 6
        for k in range(1, n + 1):
            parent_row = n_row
            rows.append(row(n_row, f"调整项目{k}", {"D": 10.0 * k, "E": 5.0, "F": 1.0}, note=str(k), kind="subtotal", formulas={"D": f"=SUM(D{n_row + 1}:D{n_row + 2})"}, remark=f"第{k}项：{text}"))
            rows.append(row(n_row + 1, f"调整项目{k}的明细甲", {"D": 6.0 * k, "E": 3.0, "F": 1.0}, remark=f"明细甲{k}的说明：{text[:40]}"))
            rows.append(row(n_row + 2, f"调整项目{k}的明细乙", {"D": 4.0 * k, "E": 2.0, "F": 0.0}))
            n_row += 3
        rows.append(row(n_row, "EBITDA，示意性会计调整后", {"D": 1.0, "E": 1.0, "F": 1.0}, kind="subtotal", formulas={"D": "=D4"}))
        return qoe(rows)

    def test_a_long_commentary_goes_on_to_a_second_page_with_the_title_numbered_the_table_once_and_each_note_once(self):
        added, slides = self.add(self.long_remarks())
        self.assertEqual(added["pages"], 2, "six long remarks with a line under each do not fit one page and fit two")
        titles = [texts_of(s)["projTitle"] for s in slides]
        self.assertEqual(titles, [f"盈利质量分析（{i}/{added['pages']}）" for i in range(1, added["pages"] + 1)])
        self.assertEqual([any(getattr(s, "has_table", False) for s in slide.shapes) for slide in slides], [True] + [False] * (added["pages"] - 1), "the table is on the first page only")
        for slide in slides[1:]:
            self.assertEqual(texts_of(slide)["Text-commentary"], "盈利质量分析（续）")
        every = [p for slide in slides for p in next(s for s in slide.shapes if s.name == "textMainBullets").text_frame.paragraphs]
        numbers = [p.text.split(".")[0] for p in every if p.text[:1].isdigit()]
        self.assertEqual(numbers, [str(k) for k in range(1, 7)], "each note number once, in order, none lost across the pages")
        text = "\n".join(p.text for p in every)
        for k in range(1, 7):
            self.assertEqual(text.count(f"第{k}项："), 1, "a remark is written once")
            self.assertEqual(text.count(f"明细甲{k}的说明："), 1)

    def test_a_line_under_an_item_is_never_the_first_line_of_a_page_and_stays_under_its_item(self):
        added, slides = self.add(self.long_remarks())
        seen = 0
        for slide in slides:
            paragraphs = next(s for s in slide.shapes if s.name == "textMainBullets").text_frame.paragraphs
            self.assertFalse(paragraphs[0].text.startswith("• "), "a bullet line starts no page")
            for i, p in enumerate(paragraphs):
                if p.text.startswith("• "):
                    k = p.text.split("调整项目")[1].split("的明细甲")[0]
                    self.assertTrue(paragraphs[i - 1].text.startswith(f"{k}. 调整项目{k}"), f"the line before '{p.text[:12]}' is its item")
                    seen += 1
        self.assertEqual(seen, 6, "every line under an item is on a page, once")
        self.assertEqual(added["left_out"], [], "nothing is lost on the way")

    def test_the_second_page_has_the_gap_under_its_bar_too(self):
        _added, slides = self.add(self.long_remarks())
        shapes = {s.name: s for s in slides[1].shapes}
        self.assertGreaterEqual(int(shapes["textMainBullets"].top) - (int(shapes["Text-commentary"].top) + int(shapes["Text-commentary"].height)), BS.BODY_GAP)

    def test_a_short_commentary_stays_on_one_page_with_the_title_as_it_is(self):
        added, slides = self.add(qoe([row(4, "EBITDA", {"D": 1.0, "E": 2.0, "F": 3.0}), row(5, "示意性会计调整", kind="header"),
                                       row(6, "调整", {"D": 1.0, "E": 2.0, "F": 3.0}, note="1", remark="一句说明。")]))
        self.assertEqual((added["pages"], len(slides), texts_of(slides[0])["projTitle"]), (1, 1, "盈利质量分析"))


class Links(unittest.TestCase):
    """"详见资产负债表概览" and "详见税务主要发现" are links to the pages of the deck, and exist only where the deck has those pages."""

    def setUp(self):
        self.dir = tmp()
        self.template = make_template(str(Path(self.dir) / "template.pptx"))
        self.deck = str(Path(self.dir) / "deck.pptx")

    def deck_with(self, *titles):
        prs = Presentation(self.template)
        for title in titles:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(0.5))
            box.name = "Text-commentary"
            box.text_frame.text = title
        prs.save(self.deck)

    def nav_bridge(self):
        rows = nav_rows(extra=[row(14, "税务风险敞口", {"D": -175059.0}, note="6", kind="subtotal", formulas={"D": "=SUM(D15:D16)"}),
                               row(15, "房产税", {"D": -2993.0}, hidden=True), row(16, "增值税", {"D": -1061.0}, hidden=True)])
        return nav(rows)

    def paragraphs(self):
        slide = list(Presentation(self.deck).slides)[-1]
        return slide, next(s for s in slide.shapes if s.name == "textMainBullets").text_frame.paragraphs

    def hyperlinks(self, paragraph):
        return [(r.text, r._r.rPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkClick")) for r in paragraph.runs]

    def test_with_a_balance_sheet_page_in_the_deck_the_adjustments_paragraph_ends_with_a_link_to_it(self):
        self.deck_with("资产负债表概览")
        BS.append_bridge_slides(self.deck, self.template, {"NAV": self.nav_bridge()}, language="chinese")
        slide, paragraphs = self.paragraphs()
        paragraph = next(p for p in paragraphs if p.text.startswith("截至"))
        self.assertTrue(paragraph.text.endswith("，详见资产负债表概览。"))
        linked = [(text, link) for text, link in self.hyperlinks(paragraph) if link is not None]
        self.assertEqual([text for text, _l in linked], ["详见资产负债表概览"])
        link = linked[0][1]
        self.assertEqual(link.get("action"), "ppaction://hlinksldjump")
        target = slide.part.related_part(link.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"))
        self.assertEqual(target.partname, list(Presentation(self.deck).slides)[1].part.partname, "it goes to the deck's balance sheet page")
        self.assertTrue(linked and next(r for r in paragraph.runs if r.text == "详见资产负债表概览").font.underline)

    def test_without_that_page_the_paragraph_does_not_send_the_reader_there(self):
        self.deck_with("财务概览")
        BS.append_bridge_slides(self.deck, self.template, {"NAV": self.nav_bridge()}, language="chinese")
        _slide, paragraphs = self.paragraphs()
        paragraph = next(p for p in paragraphs if p.text.startswith("截至"))
        self.assertNotIn("资产负债表概览", paragraph.text)
        self.assertTrue(paragraph.text.endswith("净资产的示意性调整包括：1）计提应收账款坏账减值；2）财务尽调费调整。") or "详见" not in paragraph.text)
        self.assertTrue(all(link is None for p in paragraphs for _t, link in self.hyperlinks(p)), "no link anywhere")

    def test_the_tax_sentence_links_to_the_tax_findings_only_when_the_deck_has_them(self):
        self.deck_with("税务主要发现")
        BS.append_bridge_slides(self.deck, self.template, {"NAV": self.nav_bridge()}, language="chinese")
        _slide, paragraphs = self.paragraphs()
        paragraph = next(p for p in paragraphs if p.text.startswith("6. 税务风险敞口"))
        self.assertEqual([t for t, link in self.hyperlinks(paragraph) if link is not None], ["详见税务主要发现"])
        shutil.copy(self.template, self.deck)
        BS.append_bridge_slides(self.deck, self.template, {"NAV": self.nav_bridge()}, language="chinese")
        _slide, paragraphs = self.paragraphs()
        paragraph = next(p for p in paragraphs if p.text.startswith("6. 税务风险敞口"))
        self.assertIn("详见税务主要发现", paragraph.text, "the sentence is the team's and stays")
        self.assertTrue(all(link is None for _t, link in self.hyperlinks(paragraph)))

    def test_the_english_words_are_linked_the_same_way(self):
        self.deck_with("Balance sheet overview")
        BS.append_bridge_slides(self.deck, self.template, {"NAV": self.nav_bridge()}, language="english")
        _slide, paragraphs = self.paragraphs()
        paragraph = next(p for p in paragraphs if p.text.startswith("As at"))
        self.assertEqual([t for t, link in self.hyperlinks(paragraph) if link is not None], ["see the balance sheet overview"])


class Band(unittest.TestCase):
    def test_the_agreed_price_is_said_to_be_left_out_when_the_table_lists_the_premium_of_the_target_property_and_not_otherwise(self):
        with_premium = BS.python_band(nav(nav_rows()), "NAV", "chinese", 1e8)
        self.assertTrue(any("（未考虑目标物业的商定资产价格）" in s for s in with_premium), with_premium)
        english = BS.python_band(nav(nav_rows(), unit="RMB'000"), "NAV", "english", 1e8)
        self.assertTrue(any("before the agreed asset price of the target property" in s for s in english), english)
        without = [r for r in nav_rows() if r.label != "目标物业的溢价"]
        for sentence in BS.python_band(nav(without), "NAV", "chinese", 1e8):
            self.assertNotIn("商定资产价格", sentence, "the table lists no premium, so nothing supports the bracket")


if __name__ == "__main__":
    unittest.main(verbosity=2)
