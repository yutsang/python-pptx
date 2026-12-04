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

    def test_the_flag_is_off_unless_the_config_says_so(self):
        self.assertFalse(F.buyside({}))
        self.assertFalse(F.buyside({"agent": {"buyside": False}}))
        self.assertTrue(F.buyside({"agent": {"buyside": True}}))


if __name__ == "__main__":
    unittest.main()
