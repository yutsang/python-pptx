"""The buyer's-adviser writer (agent.buyside): its rule and its cause sentence in the writer's prompt, and the team's own sentences as the form
to follow. The prompt of the writer without the flag is the prompt it always was. Free.
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path
from types import SimpleNamespace

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parents[1]))

from fdd_utils.agent import controller as C  # noqa: E402
from fdd_utils.agent import flag as F  # noqa: E402
from fdd_utils.workbook.mapping import load_mappings  # noqa: E402


class Buyside(unittest.TestCase):
    def test_without_the_flag_the_prompt_is_the_one_it_always_was(self):
        plain = C.writer_system_prompt("Chi")
        self.assertEqual(plain, C.writer_system_prompt("Chi", False))
        self.assertNotIn("buyer's adviser", plain)
        self.assertIn(C._NO_CAUSE_WITHOUT_NOTE, plain)

    def test_with_it_the_writer_is_the_buyers_adviser_and_may_offer_a_cause_as_an_inference(self):
        adviser = C.writer_system_prompt("Chi", True)
        self.assertIn("8. You are the buyer's adviser", adviser)
        self.assertIn("HOUSE STYLE", adviser)
        self.assertNotIn(C._NO_CAUSE_WITHOUT_NOTE, adviser, "the sentence that forbade a cause without a note is replaced")
        self.assertIn("inference (inference=true", adviser)
        self.assertIn('"inference": false}', adviser, "the claim schema is still there")
        self.assertTrue(adviser.rstrip().endswith("Keep a sentence to one period or one line and at most six figures; a longer list is two sentences."))

    def test_the_adviser_writes_one_paragraph_and_not_a_list_of_dated_figures(self):
        # 2026-12-07, the owner: the comments read as a template, restate the figures and are worded stiffly
        adviser, plain = C.writer_system_prompt("Chi", True), C.writer_system_prompt("Chi")
        self.assertIn("9. ONE PARAGRAPH, AS A PERSON WRITES IT", adviser)
        self.assertIn("do not open every sentence with a date", adviser)
        self.assertLess(adviser.index("8. You are the buyer's adviser"), adviser.index("9. ONE PARAGRAPH"))
        self.assertNotIn("ONE PARAGRAPH", plain, "without agent.buyside the writer's prompt is unchanged")

    def test_book_buyside_turns_the_adviser_on_for_the_run_and_paragraphs_writes_each_accounts_text(self):
        import contextlib
        import io
        import fdd_agent
        from unittest import mock
        seen = {}

        def open_book(*a, **kw):
            seen["config"] = kw.get("config")
            raise SystemExit(0)
        with mock.patch("fdd_utils.agent.book.open_book", open_book), contextlib.redirect_stdout(io.StringIO()):
            with self.assertRaises(SystemExit):
                fdd_agent.main(["book", "x.xlsx", "--buyside", "--no-deck", "--model", "local"])
        self.assertTrue(F.buyside(seen["config"]))
        with mock.patch("fdd_utils.agent.book.open_book", open_book), contextlib.redirect_stdout(io.StringIO()):
            with self.assertRaises(SystemExit):
                fdd_agent.main(["book", "x.xlsx", "--no-deck", "--model", "local"])
        self.assertIsNone(seen["config"], "without the flag config.yml decides, as before")
        cand = SimpleNamespace(claims=[{"text": "货币资金余额648.7万元，"}, {"text": "均为银行存款。"}],
                               outcome={"verdicts": [{"verdict": "verified"}, {"verdict": "inference"}]})
        work = SimpleNamespace(source=SimpleNamespace(candidates={"Cash": cand}))
        text = fdd_agent._paragraphs(work, ["Cash", "AR"])
        self.assertIn("== Cash (verified 1, inference 1)\n货币资金余额648.7万元，均为银行存款。", text)
        self.assertIn("== AR: no paragraph", text)

    def test_the_teams_sentences_for_an_account_are_picked_by_the_alias_and_the_language_of_the_report(self):
        session = SimpleNamespace(mappings=load_mappings())
        chinese = C.style_examples(session, "货币资金", "Chi")
        english = C.style_examples(session, "Cash", "Eng")
        self.assertTrue(chinese and all("存款" in x or "银行" in x or "货币" in x or "<AMT>" in x for x in chinese), chinese)
        self.assertTrue(english and not any("存款" in x for x in english), english)
        self.assertEqual(C.style_examples(session, "no such account", "Chi"), [])
        self.assertLessEqual(len(C.style_examples(session, "AR", "Chi", limit=1)), 1)

    def test_what_the_survey_understood_about_the_account_is_shown_to_the_buyside_writer_as_a_note_that_is_not_evidence(self):
        from unittest import mock
        for buyside, shown in ((True, True), (False, False)):
            ctl = mock.MagicMock()
            ctl.buyside, ctl.language, ctl.research, ctl.issues = buyside, "Eng", False, {}
            ctl._researching.return_value = False          # what an account that is not researching answers (agent.research off, not a page)
            ctl.session = SimpleNamespace(survey_insights={"OP": ["92% of liabilities, so the funding of the entity"]}, mappings={})
            ctl._earlier_answer.return_value = ""
            ctl._must, ctl._plan = [], {}
            with mock.patch.object(C, "_compact", return_value="{}"), mock.patch.object(C, "length_line", return_value="LEN"), mock.patch.object(C, "style_examples", return_value=[]):
                prompt = C.AgentController._writer_user(ctl, "write it", "OP", {}, [], [], {}, [])
            self.assertEqual("THE ADVISER'S NOTE" in prompt, shown)
            if shown:
                self.assertIn("it is not evidence", prompt)
                self.assertIn("92% of liabilities, so the funding of the entity", prompt)
            with mock.patch.object(C, "_compact", return_value="{}"), mock.patch.object(C, "length_line", return_value="LEN"), mock.patch.object(C, "style_examples", return_value=[]):
                self.assertNotIn("THE ADVISER'S NOTE", C.AgentController._writer_user(ctl, "write it", "OTHER", {}, [], [], {}, []), "only the account it is about")

    def test_the_rules_of_proportion_working_notes_negatives_what_moved_it_and_the_table_are_the_advisers_only(self):
        adviser, plain = C.writer_system_prompt("Chi", True), C.writer_system_prompt("Chi")
        for rule in ("10. PROPORTION", "11. THE PREPARER'S WORKING NOTES", "12. ONE SENTENCE FOR THE SAME REASON", "13. NEGATIVES AND FLOWS",
                     "14. WHAT MOVED IT", "15. TABLE"):
            self.assertIn(rule, adviser)
            self.assertNotIn(rule, plain)
        self.assertLess(adviser.index("9. ONE PARAGRAPH"), adviser.index("10. PROPORTION"))
        self.assertIn("累计亏损X万元, 较上年末扩大/收窄Y万元", adviser)
        self.assertIn("Borrow its terms", adviser, "the house style is borrowed from, not followed")
        self.assertNotIn("Follow its order", adviser)

    def test_phrasing_comes_before_patterns_and_a_loss_is_written_as_a_loss(self):
        session = SimpleNamespace(mappings=load_mappings())
        chinese = C.style_examples(session, "未分配利润", "Chi")
        self.assertTrue(chinese and "累计亏损" in chinese[0], chinese)
        self.assertFalse([x for x in chinese if "N/A" in x], "an N/A is not a sentence")
        self.assertTrue(C.style_examples(session, "CIP", "Chi"), "an account that had only English wording has Chinese now")

    def test_a_fixed_asset_account_that_is_land_and_buildings_borrows_the_investment_propertys_wording(self):
        mappings = load_mappings()
        land = SimpleNamespace(facts=[{"role": "component", "line": "土地使用权"}, {"role": "component", "line": "仓库"}])
        furniture = SimpleNamespace(facts=[{"role": "component", "line": "办公家具"}, {"role": "component", "line": "电子设备"}])
        borrowed = C.style_examples(SimpleNamespace(mappings=mappings, contracts={"固定资产": land}), "固定资产", "Chi", limit=6)
        own = C.style_examples(SimpleNamespace(mappings=mappings, contracts={"固定资产": furniture}), "固定资产", "Chi", limit=6)
        self.assertTrue(any(x.startswith("[IP ") for x in borrowed), borrowed)
        self.assertFalse(any(x.startswith("[IP ") for x in own), own)
        self.assertTrue(C.style_examples(SimpleNamespace(mappings=mappings), "固定资产", "Chi"), "no contract to look at: the account's own wording stands")

    def test_the_lenses_of_an_account_are_offered_to_the_buyside_writer_and_never_to_the_plain_one(self):
        from unittest import mock
        session = SimpleNamespace(mappings=load_mappings())
        lenses = C.account_lenses(session, "Fin Exp")
        self.assertTrue(any("汇兑损益" in x for x in lenses), lenses)
        self.assertEqual(C.account_lenses(session, "no such account"), [])
        for buyside in (True, False):
            ctl = mock.MagicMock()
            ctl.buyside, ctl.language, ctl.research, ctl.issues = buyside, "Chi", False, {}
            ctl._researching.return_value = False          # what an account that is not researching answers (agent.research off, not a page)
            ctl.session = SimpleNamespace(survey_insights={}, mappings=load_mappings())
            ctl._earlier_answer.return_value = ""
            ctl._must, ctl._plan = [], {}
            with mock.patch.object(C, "_compact", return_value="{}"), mock.patch.object(C, "length_line", return_value="LEN"), \
                    mock.patch.object(C, "style_examples", return_value=[]), mock.patch.object(C, "table_planned", return_value=True):
                prompt = C.AgentController._writer_user(ctl, "write it", "Fin Exp", {}, [], [], {}, [])
            self.assertEqual("BUYER'S LENSES" in prompt, buyside)
            self.assertEqual("TABLE: the deck draws a table" in prompt, buyside, "the plain writer is told nothing of a table")

    def test_a_table_is_planned_by_the_decks_own_rule_and_not_when_the_deck_draws_none(self):
        from unittest import mock
        import pandas as pd
        from fdd_utils.pptx import helpers as H

        def frame(*amounts):
            df = pd.DataFrame({"x": [1]})
            df.attrs["presentation_detail_table"] = {"periods": ["2025-12-31"], "rows": [{"label": f"l{i}", "values": {"2025-12-31": a}} for i, a in enumerate(amounts)],
                                                     "total_row": {"values": {"2025-12-31": sum(amounts)}}}
            return df
        contracts = {"营业收入": SimpleNamespace(statement_type="IS"), "管理费用": SimpleNamespace(statement_type="IS")}
        session = SimpleNamespace(mappings=load_mappings(), contracts=contracts, in_scope=lambda k: True, bs_is_results=None,
                                  dfs={"营业收入": frame(400000.0, 400000.0, 400000.0), "管理费用": frame(*([18000.0] * 11))})
        with mock.patch("fdd_utils.pptx.payloads._load_pptx_settings", return_value={}):
            self.assertTrue(C.table_planned(session, "营业收入"))
            self.assertFalse(C.table_planned(session, "管理费用"), "eleven lines of a few thousand yuan are not a table")
            self.assertFalse(C.table_planned(session, "no such account"))
        with mock.patch("fdd_utils.pptx.payloads._load_pptx_settings", return_value={"presentation_tables": {"enabled": False}}):
            self.assertFalse(C.table_planned(session, "营业收入"), "a deck that draws no table")
        with mock.patch("fdd_utils.pptx.payloads._load_pptx_settings", return_value={"presentation_tables": {"style": "sublist"}}):
            self.assertFalse(C.table_planned(session, "营业收入"), "the sublist style folds the lines into the paragraph")
        self.assertFalse(C.table_planned(SimpleNamespace(), "营业收入"), "not knowing changes nothing in what the writer is told")
        self.assertTrue(H.presentation_tables_in_force({}))

    def test_the_flag_is_on_unless_the_config_says_false(self):
        self.assertTrue(F.buyside({}), "since 2026-12-16 the code's default is on")
        self.assertTrue(F.buyside({"agent": {"buyside": ""}}))
        self.assertFalse(F.buyside({"agent": {"buyside": False}}))
        self.assertTrue(F.buyside({"agent": {"buyside": True}}))


if __name__ == "__main__":
    unittest.main()
