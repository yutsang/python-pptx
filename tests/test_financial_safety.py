"""ACCEPTANCE C: what cannot enter a report as a fact, and what still can.

Every case is a call the model could make, sent through the registry as the loop sends it. A refusal is asserted by its code, and beside
each refusal stands the call that should go through, so the suite fails both when something wrong is released and when everything is
refused. Python holds every figure: the model points at a ref or at cells, and what is printed is what Python read there."""
from __future__ import annotations

import json
import os
import re
import shutil
import unittest
from unittest import mock

from fdd_utils import product
from fdd_utils.demo.databook import ENTITY, OTHER_ENTITY
from fdd_utils.runtime.brief import task_text
from fdd_utils.runtime.scripted import DemoAnalyst
from fdd_utils.sources.session import SourceSession
from fdd_utils.tools import build_registry

from tests import analysts as A
from tests.support import BLUE, ORANGE, RED, OfflineCase, Script, deck_text, read_afresh, run_colours


class Case(OfflineCase):
    book_options: dict = {}

    def setUp(self) -> None:
        super().setUp()
        self.path = self.book(**self.book_options)
        self.s = self.session(self.path)

    def evidence(self, account: str) -> dict:
        result = self.tool(self.s, "get_account_evidence", account=account)
        self.assertTrue(result["ok"], result)
        return result

    def write(self, section: str, text: str, **more) -> dict:
        return self.tool(self.s, "write_section", section=section, paragraphs=[{"text": text, **more}])

    def printed(self, result: dict) -> str:
        self.assertTrue(result.get("ok"), json.dumps(result, ensure_ascii=False)[:500])
        return " ".join(p["prints"] for p in result["paragraphs"])

    def marks(self, section: str, severity: str = "review") -> list:
        return [m["code"] for p in self.s.report.sections[section].paragraphs for m in p.marks if m["severity"] == severity]


class HardNumbers(Case):
    """A printed figure is a ref Python resolved, of the account and the period the sentence says."""

    def test_a_ref_that_was_never_shown_cannot_be_cited(self):
        self.refused(self.write("AR", "The balance stood at {{F11}}."), "NOT_READ", inside=True)
        self.assertEqual(self.s.report.sections["AR"].paragraphs, [])

    def test_a_bare_ref_is_the_sections_own_account_not_the_same_ref_of_another(self):
        cash = self.evidence("Cash")
        first = cash["totals"][0]["ref"]
        self.refused(self.write("AR", "The balance stood at {{%s}}." % first), "NOT_READ", inside=True)   # Cash's F1 was shown; AR's was not
        receivables = self.evidence("AR")
        self.assertEqual(receivables["totals"][0]["ref"], first)                                      # the same ref name in both accounts
        # the other account's figure is called by the name its handle prints ("against cash of {{Cash:F1}}", typed, until 2026-12-22: tests NamedByTheDatabook)
        text = self.printed(self.write("AR", "The balance stood at {{%s}} as at {{%s|period}}, against {{Cash:%s|name}} of {{Cash:%s}}." % ((first,) * 4)))
        self.assertIn("CNY2.86 million as at 31 December 2022", text)
        self.assertIn("against Cash at bank of CNY4.80 million", text)

    def test_an_amount_typed_without_a_handle_must_be_one_the_paragraph_cites(self):
        cash = self.evidence("Cash")
        ref = A.total_ref(cash)
        self.refused(self.write("Cash", "The balance stood at CNY4.60 million as at {{%s|period}}." % ref), "UNTRACED_FIGURE", inside=True)
        self.refused(self.write("Cash", "The balance stood at {{%s}}, of which CNY1.20 million was restricted." % ref), "UNTRACED_FIGURE", inside=True)
        text = self.printed(self.write("Cash", "The balance stood at {{%s}} (CNY4.49 million) as at {{%s|period}}." % (ref, ref)))
        self.assertIn("CNY4.49 million (CNY4.49 million)", text)

    def test_a_percentage_is_computed_by_python_or_not_printed(self):
        cash = self.evidence("Cash")
        total, restricted = A.total_ref(cash), A.line_at(cash, "Restricted deposits")["ref"]
        self.refused(self.write("Cash", "Restricted deposits were 25%% of the balance of {{%s}}." % total), "UNTRACED_FIGURE", inside=True)
        share = self.tool(self.s, "compute", kind="share", refs=[restricted, total], account="Cash")
        self.assertEqual(share["value"], "13.4%")                                                      # 600 / 4,490
        text = self.printed(self.write("Cash", "Restricted deposits were {{%s}} of the balance of {{%s}}." % (share["ref"], total)))
        self.assertIn("13.4% of the balance of CNY4.49 million", text)

    def test_a_period_named_beside_a_figure_is_that_figures_period(self):
        cash = self.evidence("Cash")
        ref = A.total_ref(cash)
        self.refused(self.write("Cash", "The balance stood at {{%s}} as at 31 December 2023." % ref), "PERIOD_MISMATCH", inside=True)
        self.printed(self.write("Cash", "The balance stood at {{%s}} as at 30 September 2024." % ref))

    def test_a_movement_is_stated_in_the_direction_it_went(self):
        cash = self.evidence("Cash")
        fall = next(d for d in cash["derived"] if d["value"] < 0)
        self.refused(self.write("Cash", "The balance rose by {{%s|up}}." % fall["ref"]), "WRONG_DIRECTION", inside=True)
        # a change is printed with what it is a change from ("The balance fell by {{D2|down}}." alone until 2026-12-22: tests NamedByTheDatabook)
        self.refused(self.write("Cash", "The balance fell by {{%s|down}}." % fall["ref"]), "CHANGE_WITHOUT_ITS_BASE", inside=True)
        self.assertIn("fell by CNY1.26 million from 31 December 2023", self.printed(self.write("Cash", "The balance fell by {{%s|down}} from {{%s|base}}." % ((fall["ref"],) * 2))))
        self.assertIn("a decrease of CNY1.26 million", self.printed(self.write("Cash", "Since {{%s|base}} the balance shows {{%s}}." % ((fall["ref"],) * 2))))

    def test_a_year_and_nine_months_are_not_compared(self):
        cost = self.evidence("Cost")
        blocked = next(d for d in cost["derived"] if d.get("cannot_be_stated"))
        self.refused(self.write("Cost", "Costs changed by {{%s}}." % blocked["ref"]), "NOT_COMPUTABLE", inside=True)
        year, part = cost["totals"][1]["ref"], cost["totals"][2]["ref"]
        made = self.tool(self.s, "compute", kind="movement", refs=[year, part], account="Cost")
        self.assertIn("not the same length", made["cannot_be_stated"])
        self.refused(self.write("Cost", "Costs changed by {{%s}}." % made["ref"]), "NOT_COMPUTABLE", inside=True)
        annual = self.tool(self.s, "compute", kind="annualized", refs=[part], account="Cost")
        self.assertEqual(annual["value_yuan"], round(6055000.0 / 9 * 12, 2))
        self.assertIn("CNY8.07 million", self.printed(self.write("Cost", "Annualised on a straight line, the nine months give {{%s}}." % annual["ref"])))

    def test_a_note_is_words_and_cannot_be_printed_as_a_figure(self):
        other = self.evidence("OR")
        self.refused(self.write("OR", "The advance stood at {{%s}}." % other["notes"][0]["ref"]), "TEXT_NOT_A_FIGURE", inside=True)

    def test_what_is_not_a_handle_is_refused_as_one(self):
        cash = self.evidence("Cash")
        ref = A.total_ref(cash)
        self.refused(self.write("Cash", "The balance stood at {{%s|sideways}}." % ref), "BAD_HANDLE", inside=True)
        self.refused(self.write("Cash", "The balance stood at {{%s." % ref), "BAD_HANDLE", inside=True)
        self.refused(self.write("Cash", "The balance stood at {{4490}}."), "BAD_HANDLE", inside=True)

    def test_nothing_is_written_when_one_paragraph_of_a_section_is_refused(self):
        cash = self.evidence("Cash")
        ref = A.total_ref(cash)
        result = self.tool(self.s, "write_section", section="Cash", paragraphs=[
            {"text": "The balance stood at {{%s}}." % ref}, {"text": "It was CNY9.99 million a year earlier."}])
        self.refused(result, "UNTRACED_FIGURE", inside=True)
        self.assertEqual([p["ok"] for p in result["error"]["detail"]["paragraphs"]], [True, False])
        self.assertEqual(self.s.report.sections["Cash"].paragraphs, [])


class BesideItsFigure(Case):
    """Every printed piece of a sentence can be true and the sentence false: the latest balance under the date of the first one, two balances
    under each other's dates, last year's change between this year's balances. Python does not read the words between the pieces, so it holds
    what it can place: a date, a typed amount and a change belong to the figures of their own sentence, and where a sentence prints figures
    of more than one date, each date stands next to its own figure. (The sentences of the three review rounds, written the way this product
    writes them.)"""

    def setUp(self) -> None:
        super().setUp()
        receivables = self.evidence("AR")
        self.first, self.then, self.now = (row["ref"] for row in receivables["totals"])               # 31 Dec 2022, 31 Dec 2023, 30 Sep 2024
        self.rise_before, self.rise = (row["ref"] for row in receivables["derived"])                 # 2022 to 2023 (+510), 2023 to Sep 2024 (+90)

    def test_a_date_a_handle_prints_is_held_like_a_date_that_is_typed(self):
        self.refused(self.write("AR", "The balance stood at {{%s}} as at {{%s|period}}." % (self.now, self.first)), "PERIOD_MISMATCH", inside=True)
        self.assertIn("CNY3.46 million as at 30 September 2024", self.printed(self.write("AR", "The balance stood at {{%s}} as at {{%s|period}}." % (self.now, self.now))))

    def test_a_year_written_bare_or_the_short_way_is_a_date(self):
        self.refused(self.write("AR", "2023 receivables were {{%s}}." % self.now), "PERIOD_MISMATCH", inside=True)
        self.assertIn("2023 receivables were CNY3.37 million", self.printed(self.write("AR", "2023 receivables were {{%s}}." % self.then)))
        cost = self.evidence("Cost")
        year, part = cost["totals"][1]["ref"], cost["totals"][2]["ref"]                                # FY2023, and the nine months to September 2024
        for written in ("FY23", "FY2023"):
            self.refused(self.write("Cost", "%s operating costs were {{%s}}." % (written, part)), "PERIOD_MISMATCH", inside=True)
            self.printed(self.write("Cost", "%s operating costs were {{%s}}." % (written, year)))
        chinese = self.session(self.path, language="Chi")
        self.assertTrue(self.tool(chinese, "get_account_evidence", account="Cost")["ok"])
        wrong = self.tool(chinese, "write_section", section="Cost", paragraphs=[{"text": "2023财年营业成本为{{%s}}。" % part}])
        self.refused(wrong, "PERIOD_MISMATCH", inside=True)
        self.assertTrue(self.tool(chinese, "write_section", section="Cost", paragraphs=[{"text": "2023财年营业成本为{{%s}}。" % year}])["ok"])

    def test_two_figures_of_two_dates_each_carry_their_own_date(self):
        typed = "The balance stood at {{%s}} as at 30 September 2024, against {{%s}} as at 31 December 2023."
        handled = "The balance stood at {{%s}} as at {{%s|period}}, against {{%s}} as at {{%s|period}}."
        self.refused(self.write("AR", typed % (self.then, self.now)), "DATE_NOT_BESIDE_ITS_FIGURE", inside=True)            # each amount under the other's date
        self.refused(self.write("AR", handled % (self.then, self.now, self.now, self.then)), "DATE_NOT_BESIDE_ITS_FIGURE", inside=True)
        self.assertIn("CNY3.46 million as at 30 September 2024, against CNY3.37 million as at 31 December 2023", self.printed(self.write("AR", typed % (self.now, self.then))))
        self.printed(self.write("AR", handled % (self.now, self.now, self.then, self.then)))
        # one date for two figures of different dates: Python cannot tell this sentence from the same one with the two amounts exchanged, so it
        # asks for the second date, and says so
        one_date = self.write("AR", "The balance stood at {{%s}} as at {{%s|period}}, against {{%s}} a year earlier." % (self.now, self.now, self.then))
        self.refused(one_date, "DATE_NOT_BESIDE_ITS_FIGURE", inside=True)
        self.assertIn("write each figure with its own date next to it", json.dumps(one_date))
        self.printed(self.write("AR", "The balance stood at {{%s}}, against {{%s}} a year earlier." % (self.now, self.then)))   # no date at all is no claim about one

    def test_a_refusal_over_dates_says_which_figure_is_of_which_and_where_the_right_one_is(self):
        """2026-12-23, a real run: the line of the end of 2023 was cited with the ref of the latest date, and "one of the figures has no date of its own" did not
        say which. When the model found the right ref by itself, "... and was collected in 2022" was refused with the advice to print a figure's period. It
        went back to the wrong ref, and one sentence ended the report. What is refused here was refused before, and is told what to do."""
        chinese = self.session(self.path, language="Chi")
        line = self.tool(chinese, "get_account_evidence", account="AR")["lines"][0]
        first, then, now = (value["ref"] for _period, value in sorted(line["values"].items()))
        said = "2023年末余额{{%s}}中{{%s|name}}为{{%s}}%s"

        def write(ref, more):
            return self.tool(chinese, "write_section", section="AR", paragraphs=[{"text": said % (self.then, ref, ref, more)}])
        wrong = write(now, "。")
        self.refused(wrong, "DATE_NOT_BESIDE_ITS_FIGURE", inside=True)
        told = json.dumps(wrong, ensure_ascii=False)
        self.assertRegex(told, r"AR:%s \([^)]*\) is of 2023-12-31; AR:%s \([^)]*\) is of 2024-09-30, and the same line is in AR:%s at 2023-12-31\." % (self.then, now, then))
        wrong = write(now, "，已于2022年收回。")
        self.refused(wrong, "PERIOD_MISMATCH", inside=True)
        self.assertIn(f"the same line is in AR:{first} at 2022-12-31, AR:{then} at 2023-12-31", json.dumps(wrong, ensure_ascii=False))
        event = write(then, "，已于2022年收回。")                                             # the right figure, and a year that is no figure's
        self.refused(event, "PERIOD_MISMATCH", inside=True)
        told = json.dumps(event, ensure_ascii=False)
        self.assertIn("is when something happened (a payment, a signing), say that in a sentence of its own with no figure in it", told)
        self.assertNotIn("the same line is in", told)                          # its figures are right: no other is offered
        self.assertTrue(write(then, "。该款项已于2022年收回。")["ok"])                        # what it was told to do

    def test_dates_listed_together_are_read_in_the_order_of_the_figures(self):
        listed = "As at {{%s|period}} and {{%s|period}}, the balance stood at {{%s}} and {{%s}} respectively."
        self.assertIn("As at 31 December 2023 and 30 September 2024, the balance stood at CNY3.37 million and CNY3.46 million",
                      self.printed(self.write("AR", listed % (self.then, self.now, self.then, self.now))))
        self.refused(self.write("AR", listed % (self.then, self.now, self.now, self.then)), "DATE_NOT_BESIDE_ITS_FIGURE", inside=True)
        chinese = self.session(self.path, language="Chi")
        self.assertTrue(self.tool(chinese, "get_account_evidence", account="AR")["ok"])
        right = self.tool(chinese, "write_section", section="AR", paragraphs=[{"text": "2023年末及2024年9月30日余额分别为{{%s}}和{{%s}}。" % (self.then, self.now)}])
        self.assertTrue(right["ok"], right)
        wrong = self.tool(chinese, "write_section", section="AR", paragraphs=[{"text": "2023年末及2024年9月30日余额分别为{{%s}}和{{%s}}。" % (self.now, self.then)}])
        self.refused(wrong, "DATE_NOT_BESIDE_ITS_FIGURE", inside=True)

    def test_a_typed_amount_restates_a_figure_of_its_own_sentence(self):
        start = "The balance stood at {{%s}} as at {{%s|period}}." % (self.now, self.now)
        moved = self.write("AR", start + " It was CNY3.46 million as at 31 December 2022.")            # the latest amount, typed under the date of the first
        self.refused(moved, "UNTRACED_FIGURE", inside=True)
        self.assertIn("cited elsewhere in the paragraph", json.dumps(moved))
        self.printed(self.write("AR", start + " It was {{%s}} as at {{%s|period}}." % (self.first, self.first)))
        self.assertIn("CNY3.46 million (CNY3.46 million)", self.printed(self.write("AR", "The balance stood at {{%s}} (CNY3.46 million) as at {{%s|period}}." % (self.now, self.now))))

    def test_a_change_stands_between_the_figures_it_runs_between(self):
        compared = "The balance stood at {{%s}} as at {{%s|period}}, {{%s}} from {{%s}} as at {{%s|period}}."
        wrong = self.write("AR", compared % (self.now, self.now, self.rise_before, self.then, self.then))       # the change of the year before (+510, not +90)
        self.refused(wrong, "NOT_ITS_ENDS", inside=True)
        self.assertRegex(json.dumps(wrong, ensure_ascii=False), r'the sentence \\"The balance stood at .*Put a full stop between the two')
        self.assertIn("an increase of CNY90k from CNY3.37 million", self.printed(self.write("AR", compared % (self.now, self.now, self.rise, self.then, self.then))))


class NamedByTheDatabook(Case):
    """What a figure is called is printed by Python too. The third review's case: tenant A 70 and tenant B 30, and a sentence that said B 70 was
    verified, because a name was words and no rule reads words well enough. Here a name is a handle ({{F5|name}} prints the line's label as the
    databook writes it), and what Python checks is where it stands: next to a figure of its own line. A change is held the same way to the date
    it is measured from."""

    def setUp(self) -> None:
        super().setUp()
        receivables = self.evidence("AR")
        latest = receivables["periods"][-1]["period"]
        self.total = next(row["ref"] for row in receivables["totals"] if row["period"] == latest)
        self.gross = A.line_at(receivables, "Third-party receivables")["ref"]
        self.gross_before = A.line_at(receivables, "Third-party receivables", "2023-12-31")["ref"]
        self.provision = A.line_at(receivables, "Provision for bad and doubtful debts")["ref"]
        self.rise_before, self.rise = (row["ref"] for row in receivables["derived"])                 # 2022 to 2023, 2023 to Sep 2024

    def test_a_line_is_called_by_the_name_its_handle_prints(self):
        typed = self.write("AR", "The provision for bad and doubtful debts was {{%s}} as at {{%s|period}}." % (self.gross, self.gross))   # the gross receivables
        self.refused(typed, "NAME_NOT_PRINTED", inside=True)
        self.assertIn("'Third-party receivables'", json.dumps(typed))                                 # the refusal says what the figure is
        other = self.write("AR", "{{%s|name}} was {{%s}} as at {{%s|period}}." % (self.provision, self.gross, self.gross))
        self.refused(other, "NAME_NOT_BESIDE_ITS_FIGURE", inside=True)
        self.assertIn("Third-party receivables was CNY4.72 million as at 30 September 2024",
                      self.printed(self.write("AR", "{{%s|name}} was {{%s}} as at {{%s|period}}." % ((self.gross,) * 3))))
        # the sentence after it goes on about the same line: Python cannot know that, so the line is named again
        self.refused(self.write("AR", "{{%s|name}} was {{%s}}. It was {{%s}} a year earlier." % (self.gross, self.gross, self.gross_before)), "NAME_NOT_PRINTED", inside=True)
        self.printed(self.write("AR", "{{%s|name}} rose to {{%s}} from {{%s}}." % (self.gross, self.gross, self.gross_before)))   # one name, one line, two dates

    def test_two_lines_each_stand_next_to_their_own_name(self):
        pair = "It comprised {{%s|name}} of {{%s}} and {{%s|name}} of {{%s}}."
        self.refused(self.write("AR", pair % (self.gross, self.provision, self.provision, self.gross)), "NAME_NOT_BESIDE_ITS_FIGURE", inside=True)   # the two amounts exchanged
        self.assertIn("Third-party receivables of CNY4.72 million and Provision for bad and doubtful debts of negative CNY1.26 million",
                      self.printed(self.write("AR", pair % (self.gross, self.gross, self.provision, self.provision))))
        listed = "{{%s|name}} and {{%s|name}} were {{%s}} and {{%s}} respectively."
        self.printed(self.write("AR", listed % (self.gross, self.provision, self.gross, self.provision)))
        self.refused(self.write("AR", listed % (self.gross, self.provision, self.provision, self.gross)), "NAME_NOT_BESIDE_ITS_FIGURE", inside=True)

    def test_a_line_may_be_named_with_no_figure_before_the_next_one_is(self):
        """2026-12-23, a real run: revenue is all of one line, and of that line one tenant's part was so much on three dates. The sentence was right and was
        refused some fifty times, because the first name printed had to get the first figure; the run never came past its twelfth section."""
        said = "The balance is mostly {{%s|name}}, against which {{%s|name}} was {{%s}} as at {{%s|period}}."
        self.assertIn("The balance is mostly Third-party receivables, against which Provision for bad and doubtful debts was negative CNY1.26 million",
                      self.printed(self.write("AR", said % (self.gross, self.provision, self.provision, self.provision))))
        chinese = self.session(self.path, language="Chi")
        self.assertTrue(self.tool(chinese, "get_account_evidence", account="AR")["ok"])
        dated = "余额主要为{{%s|name}}，其中{{%s|name}}于{{%s|period}}及{{%s|period}}分别为{{%s}}及{{%s}}。"
        both = self.tool(chinese, "write_section", section="AR", paragraphs=[{"text": dated % (
            self.provision, self.gross, self.gross_before, self.gross, self.gross_before, self.gross)}])
        self.assertTrue(both["ok"], both)
        # the first name is still not a name for the figure, and a name that was passed by is not one for a figure further on
        wrong = self.write("AR", "The balance is mostly {{%s|name}}, of which the provision was {{%s}}." % (self.gross, self.provision))
        self.refused(wrong, "NAME_NOT_BESIDE_ITS_FIGURE", inside=True)
        self.assertIn("Write {{AR:%s|name}} right before {{AR:%s}}; a name you type yourself is not counted" % (self.provision, self.provision), json.dumps(wrong))
        self.refused(self.write("AR", "{{%s|name}} and {{%s|name}} were {{%s}} and {{%s}}." % (self.gross, self.provision, self.provision, self.gross)),
                     "NAME_NOT_BESIDE_ITS_FIGURE", inside=True)

    def test_a_name_passed_by_is_told_to_the_writer_and_kept_for_the_reviewer(self):
        """The review of e49c431: every one of these is written since a name may stand with no figure, and each gives the second line's amount to the first as well.
        Python does not read the words, so it still writes them, and says which figure is whose."""
        other = self.evidence("OP")["lines"][0]
        other = next(iter(other["values"].values()))["ref"]
        for said in ("{{A|name}}, {{B|name}} was {{B}}.", "{{A|name}} and {{B|name}} was {{B}}.", "The balance, including {{A|name}} and {{B|name}}, was {{B}}.",
                     "{{A|name}} was unchanged at the level of {{B|name}}, {{B}}."):
            answer = self.write("AR", said.replace("A|", self.gross + "|").replace("B|", self.provision + "|").replace("{{B}}", "{{%s}}" % self.provision))
            self.printed(answer)
            (told,) = [m for m in answer["paragraphs"][0]["marks"] if "NAME_WITHOUT_ITS_FIGURE" in m]
            self.assertIn("'Third-party receivables' (AR:%s) is printed with no figure of its own, and the figure behind it is AR:%s, which is of 'Provision for bad" % (self.gross, self.provision), told)
        three = "{{OP:%s|name}}, {{%s|name}} and {{%s|name}} totalled {{%s}}." % (other, self.gross, self.provision, self.provision)
        self.printed(self.write("AR", three))
        self.assertEqual(self.marks("AR", "info"), ["NAME_WITHOUT_ITS_FIGURE"] * 2)
        self.assertEqual([m["colour"] for m in self.s.report.sections["AR"].paragraphs[0].marks if m["severity"] == "info"], ["", ""])      # nothing to colour in the deck
        self.assertEqual([f["code"] for f in self.tool(self.s, "check_report")["findings"] if f.get("section") == "AR"], ["NAME_WITHOUT_ITS_FIGURE"] * 2)
        # each name with its own figure, or one figure that Python knows is of them all, leaves nothing to say
        whole = self.tool(self.s, "compute", kind="sum", refs=[self.gross, self.provision], account="AR")["ref"]
        for right in ("{{%s|name}} and {{%s|name}} were {{%s}} and {{%s}} respectively." % ((self.gross, self.provision) * 2),
                      "{{%s|name}} and {{%s|name}} totalled {{%s}}." % (self.gross, self.provision, whole)):
            self.printed(self.write("AR", right))
            self.assertNotIn("NAME_WITHOUT_ITS_FIGURE", self.marks("AR", "info"))

    def test_an_amount_written_before_its_name_is_held_the_same_way(self):
        chinese = self.session(self.path, language="Chi")
        self.assertTrue(self.tool(chinese, "get_account_evidence", account="AR")["ok"])
        after = "其中{{%s}}为{{%s|name}}，{{%s}}为{{%s|name}}。"
        right = self.tool(chinese, "write_section", section="AR", paragraphs=[{"text": after % (self.gross, self.gross, self.provision, self.provision)}])
        self.assertTrue(right["ok"], right)
        self.assertIn("其中472.0万元为Third-party receivables", right["paragraphs"][0]["prints"])
        wrong = self.tool(chinese, "write_section", section="AR", paragraphs=[{"text": after % (self.provision, self.gross, self.gross, self.provision)}])
        self.refused(wrong, "NAME_NOT_BESIDE_ITS_FIGURE", inside=True)
        typed = self.tool(chinese, "write_section", section="AR", paragraphs=[{"text": "其中{{%s}}为坏账准备，{{%s}}为第三方应收款。" % (self.gross, self.provision)}])
        self.refused(typed, "NAME_NOT_PRINTED", inside=True)

    def test_the_account_itself_is_named_by_its_page_and_another_account_by_its_handle(self):
        self.printed(self.write("AR", "The balance stood at {{%s}} as at {{%s|period}}." % (self.total, self.total)))     # the page's heading names it
        self.refused(self.write("AR", "{{%s|name}} were {{%s}} as at {{%s|period}}." % (self.gross, self.total, self.total)), "NAME_NOT_BESIDE_ITS_FIGURE", inside=True)
        cash = self.evidence("Cash")
        theirs = "Cash:" + cash["totals"][-1]["ref"]
        self.refused(self.write("AR", "Receivables stood at {{%s}}." % theirs), "NAME_NOT_PRINTED", inside=True)          # another account's total under this one's name
        self.assertIn("Cash at bank of CNY", self.printed(self.write("AR", "The balance compares with {{%s|name}} of {{%s}}." % (theirs, theirs))))
        mine = "AR:" + self.total
        band = "As at {{%s|period}}, {{%s|name}} stood at {{%s}} and {{%s|name}} at {{%s}}."
        self.assertIn("Accounts receivable stood at CNY3.46 million and Cash at bank at CNY",
                      self.printed(self.write("summary:BS", band % (mine, mine, mine, theirs, theirs))))                 # a summary has no account of its own
        self.refused(self.write("summary:BS", band % (mine, mine, theirs, theirs, mine)), "NAME_NOT_BESIDE_ITS_FIGURE", inside=True)

    def test_a_share_stands_next_to_the_name_of_what_it_measures(self):
        cover = self.tool(self.s, "compute", kind="share", refs=[self.provision, self.gross], account="AR")
        self.assertTrue(cover["ok"], cover)
        said = "{{%s|name}} covered {{%s}} of {{%s|name}} of {{%s}}."
        self.printed(self.write("AR", said % (self.provision, cover["ref"], self.gross, self.gross)))
        self.refused(self.write("AR", "{{%s|name}} covered {{%s}} of the balance." % (self.gross, cover["ref"])), "NAME_NOT_BESIDE_ITS_FIGURE", inside=True)
        self.refused(self.write("AR", "The balance was {{%s|name,abs}}." % self.gross), "BAD_FORM", inside=True)
        self.refused(self.write("AR", "{{%s|name}} was the cover." % cover["ref"]), "NO_NAME", inside=True)               # a computed figure has no name of its own

    def test_a_change_is_printed_with_what_it_is_a_change_from(self):
        said = "The balance stood at {{%s}} as at {{%s|period}}, {{%s|up}} higher than at %s."
        own_end = self.write("AR", said % (self.total, self.total, self.rise, "30 September 2024"))                      # the balance's own date given as the starting point
        self.refused(own_end, "CHANGE_WITHOUT_ITS_BASE", inside=True)
        self.assertIn("CNY90k higher than at 31 December 2023", self.printed(self.write("AR", said % (self.total, self.total, self.rise, "{{%s|base}}" % self.rise))))
        self.refused(self.write("AR", said % (self.total, self.total, self.rise, "{{%s|base}}" % self.rise_before)), "PERIOD_MISMATCH", inside=True)   # another change's start
        self.refused(self.write("AR", "The balance rose by {{%s|up}}." % self.rise), "CHANGE_WITHOUT_ITS_BASE", inside=True)
        self.refused(self.write("AR", "The balance stood at {{%s}} ({{%s|base}})." % (self.total, self.total)), "NO_PERIOD", inside=True)          # a balance has no starting date
        line = self.tool(self.s, "compute", kind="movement", refs=[self.gross_before, self.gross], account="AR")
        self.assertIn("Third-party receivables rose by CNY1.24 million from CNY3.48 million",
                      self.printed(self.write("AR", "{{%s|name}} rose by {{%s|up}} from {{%s}}." % (line["ref"], line["ref"], self.gross_before))))   # the figure of that date shows it too

    def test_a_paragraph_written_before_names_were_handles_is_blocked_when_it_is_read_again(self):
        from fdd_utils.report import checks
        from fdd_utils.report.state import Paragraph
        section = self.s.report.sections["AR"]
        old = Paragraph(id="p1", text="Third-party receivables were {{%s}}." % self.gross, rendered="Third-party receivables were CNY4.72 million.")
        marks = checks.recheck_paragraph(self.s, section, old)
        self.assertEqual([(m["code"], m["severity"]) for m in marks], [("NAME_NOT_PRINTED", "blocked")])


class WhatStandsBesideABridgeItem(OfflineCase):
    """2026-12-23: the owner has the reasons for the QoE and NAV items written into the databook, beside the items. The page printed them; the model was
    shown them with no ref, so what it wrote about an item could not rest on them."""

    def test_the_databooks_remark_can_be_cited_as_the_reason(self):
        s = self.session(self.book(edits={("NAV", "E10"): "Subordinated by the lender under the letter of June 2024"}))
        for page, item, words in (("QoE", "One-off transaction fees", "Professional fees for the proposed transaction"), ("NAV", "Shareholder loan", "Subordinated by the lender")):
            evidence = self.tool(s, "get_account_evidence", account=page)
            row = next(row for row in evidence["page_items"] if row["item"].startswith(item))
            self.assertIn(words, row["databook_remark"])
            self.assertIn(words, next(n["text"] for n in evidence["notes"] if n["ref"] == row["remark_ref"]))
            written = self.tool(s, "write_section", section=page, paragraphs=[{"text": f"{words}, as the databook has it.", "role": "item", "item": row["item"],
                                                                               "reason": {"status": "databook", "sources": [row["remark_ref"]]}}])
            self.assertTrue(written["ok"], written)
            self.assertNotIn("REASON_INFERRED", json.dumps(written))
        self.assertNotIn("remark_ref", next(row for row in self.tool(s, "get_account_evidence", account="QoE")["page_items"] if row["item"].startswith("Repairs above")))


class WhatALineIsToItsAccount(OfflineCase):
    """2026-12-23, the first deck of a real databook looked at in PowerPoint: two breakdowns that add up in orange as if they did not, a balance "mainly"
    made up of a line five times its size, names with the asterisk of the sheet, and the largest asset called outside the report."""

    def written(self, s, *lines, text="It comprised %s."):
        evidence = self.tool(s, "get_account_evidence", account="OP")
        refs = [A.line_at(evidence, name)["ref"] for name in lines]
        said = self.tool(s, "write_section", section="OP", paragraphs=[{"text": text % ", ".join("{{%s|name}} {{%s}}" % (r, r) for r in refs)}])
        self.assertTrue(said["ok"], said)
        return said["paragraphs"][0]["prints"], sorted(re.search(r"(\S+) is a line of it", m["message"]).group(1) for m in s.report.sections["OP"].paragraphs[0].marks if m["code"] == "DETAIL_NOT_TIED")

    def test_a_breakdown_that_does_not_add_up_is_marked_and_one_that_does_is_not(self):
        lines = ("Shareholder loan", "Tenant deposits", "Accrued interest", "Construction payables reclassified", "Others")
        at = {name: next(r for r in range(4, 14) if self.cell("OP", f"B{r}") == name) for name in lines}
        book = lambda *values: self.book(edits={("OP", f"K{at[name]}"): v for name, v in zip(lines, values)})
        twice = self.session(book(30000, 8025, 20000, 18025, 0))                               # the account given twice over: 76,050 against a total of 38,025
        self.assertEqual(self.tool(twice, "get_account_evidence", account="OP")["periods"][-1]["detail_adds_up"], "ambiguous")
        off = self.session(book(30000, 8025, 20000, 18025, 500))                               # and one that comes to nothing in particular
        near = self.session(book(30000, 8100, 20000, 18025, 500))                              # 75 off a total of 38,025: inside the tie's own tolerance, and still marked
        for s in (twice, off):
            # Python does not go looking for lines that happen to come to the total, nor clear them all because the whole is twice the total (the review of e49c431)
            self.assertEqual(len(self.written(s, "Shareholder loan", "Tenant deposits", "Accrued interest", "Construction payables reclassified")[1]), 4)
            # the writer says which lines are the account, and Python that they come to its total: also when the sum is worked out after the paragraph is written
            self.sum_of(s, "Shareholder loan", "Tenant deposits")
            self.tool(s, "check_report")
            marks = [m for m in s.report.sections["OP"].paragraphs[0].marks if m["code"].startswith("DETAIL_")]
            self.assertEqual([m["code"] for m in marks], ["DETAIL_TIED_BY_A_SUM"] * 2 + ["DETAIL_NOT_TIED"] * 2)
            self.assertRegex(marks[0]["message"], r"one of the lines that C1 \(OP:F\d+ \+ OP:F\d+\) adds up to it")       # and by what, for who reads the report
        self.assertIn("against a total of", self.tool(off, "get_account_evidence", account="OP")["periods"][-1]["its_lines_come_to"])
        for lines, said in ((("Shareholder loan", "Tenant deposits"), 2), (("Shareholder loan", "Accrued interest"), 2)):        # a sum that is not quite it, and one that is not it
            self.sum_of(near, *lines)
            self.assertEqual(len(self.written(near, *lines)[1]), said)

    def test_lines_that_come_to_more_than_their_account_are_told_to_the_writer(self):
        """The hand-over of 671045f, F01: a gross balance and one tenant of it printed as what a net receivable "mainly comprised", five times the receivable, with nothing said. Which
        words make two such lines right is the writer's to know: the arithmetic is Python's."""
        s = self.session(self.book(edits={("AR", "I5"): 4860.0, ("AR", "J5"): 4870.0, ("AR", "K5"): 5160.0, ("AR", "B6"): "Provision for bad debts", ("AR", "I6"): -2000.0, ("AR", "J6"): -1500.0,
                                          ("AR", "K6"): -1700.0}, bridges=False), include_bridges=False)
        evidence = self.tool(s, "get_account_evidence", account="AR")
        total, period = A.total_ref(evidence), evidence["totals"][-1]["period"]
        (gross, less) = ({line["line"]: line["values"][period]["ref"] for line in evidence["lines"]}[name] for name in (next(x["line"] for x in evidence["lines"] if "Provision" not in x["line"]), "Provision for bad debts"))
        for text, told in (("The balance was {{%s}}. It mainly comprised {{%s|name}} of {{%s}}." % (total, gross, gross), True),
                           ("The balance was {{%s}}, {{%s|name}} of {{%s}} less {{%s|name}} of {{%s}}." % (total, gross, gross, less, less), False), ("The balance was {{%s}}." % total, False),
                           ("{{%s|name}} of {{%s}} are listed by tenant." % (gross, gross), False)):          # beside no total
            answer = self.tool(s, "write_section", section="AR", paragraphs=[{"text": text}])
            self.assertTrue(answer["ok"], answer)
            said = [m for m in answer["paragraphs"][0].get("marks") or [] if "MORE_THAN_THE_TOTAL" in m]
            self.assertEqual(len(said), int(told), text)
            if told:
                self.assertRegex(said[0], r"come?s to 5,160,000 yuan, and the account's total at 2024-09-30 is 3,460,000\. Going the other way: Provision for bad debts \(AR:F\d+\) -1,700,000")
                mark = next(m for m in s.report.sections["AR"].paragraphs[0].marks if m["code"] == "MORE_THAN_THE_TOTAL")
                self.assertEqual((mark["severity"], mark["colour"]), ("info", ""))                # told, kept in the lineage, not coloured in the deck

    def sum_of(self, s, *lines):
        evidence = self.tool(s, "get_account_evidence", account="OP")
        self.assertTrue(self.tool(s, "compute", kind="sum", account="OP", refs=[A.line_at(evidence, name)["ref"] for name in lines])["ok"])

    def cell(self, sheet, at):
        import openpyxl
        self._sheets = getattr(self, "_sheets", None) or openpyxl.load_workbook(self.book())
        return self._sheets[sheet][at].value

    def test_a_line_larger_than_its_account_is_shown_as_one(self):
        lines = {x["line"]: x for x in self.tool(self.session(), "get_account_evidence", account="AR")["lines"]}
        self.assertIn("2024-09-30", lines["Third-party receivables"]["larger_than_the_account"])
        self.assertNotIn("larger_than_the_account", lines["Provision for bad and doubtful debts"])

    def test_a_table_under_the_total_is_none_of_the_accounts_lines(self):
        """The hand-over of 671045f, F05: under the total and the check of a fixed-asset tab stood a second trial balance, in yuan and with no names. Two of
        its figures were lines of the account, named after the line above them and a thousand times too large: over a trillion each."""
        from datetime import date, datetime
        dates = [date(2022, 12, 31), date(2023, 12, 31), date(2024, 9, 30)]
        serials = [(d - date(1899, 12, 30)).days for d in dates]
        under = {f"{c}{r}": v for r, row in ((13, (186000000.0, 186000000.0, 187450000.0)), (14, (-22320000.0, -26970000.0, -30460000.0))) for c, v in zip("IJK", row)}
        names = {"B13": "Buildings at cost", "B14": "Depreciation of buildings"}
        whole = [t["value"] for t in self.tool(self.session(self.book()), "get_account_evidence", account="IP")["totals"]]
        for what, head, named in (("no names, under a row of date numbers", {**dict(zip(("I12", "J12", "K12"), serials)), "B11": "Trial balance"}, {}),
                                  ("no names and no head", {"B11": "Trial balance"}, {}),
                                  ("one date number, over figures with names", {"K12": serials[2]}, names),
                                  ("dates for names", {"B12": "Cost"}, {"B13": datetime(2023, 12, 31), "B14": "2024-09-30"}),
                                  ("dates again, and a unit of its own", {**dict(zip(("I12", "J12", "K12"), map(lambda d: datetime(d.year, d.month, d.day), dates))), "B12": "CNY"}, names)):
            evidence = self.tool(self.session(self.book(edits={("IP", at): v for at, v in {**head, **under, **named}.items()})), "get_account_evidence", account="IP")
            self.assertEqual([x["line"] for x in evidence["lines"]], ["Cost", "Accumulated depreciation"], what)
            self.assertEqual(([t["value"] for t in evidence["totals"]], {p["detail_adds_up"] for p in evidence["periods"]}), (whole, {"pass"}), what)
        # a line with a name under the total, in the table's own columns and under no head of its own, is read as it was
        kept = self.tool(self.session(self.book(edits={("IP", "B8"): "of which: land use right", **{("IP", f"{c}8"): 41000.0 for c in "CDEIJK"}})), "get_account_evidence", account="IP")
        self.assertIn("of which: land use right", [x["line"] for x in kept["lines"]])

    def test_a_name_is_printed_without_the_sheets_asterisk(self):
        row = next(r for r in range(4, 14) if self.cell("OP", f"B{r}") == "Shareholder loan")
        s = self.session(self.book(edits={("OP", f"B{row}"): "*Shareholder loan"}))
        self.assertEqual(self.written(s, "*Shareholder loan", text="It was mainly %s.")[0], "It was mainly Shareholder loan CNY30.00 million.")
        # a paragraph written while the asterisk was printed says the same thing: it is printed anew, and not called changed
        paragraph = s.report.sections["OP"].paragraphs[0]
        now = paragraph.rendered
        paragraph.rendered = now.replace("Shareholder", "*Shareholder")
        self.assertNotIn("SOURCE_CHANGED", {f["code"] for f in self.tool(s, "check_report")["findings"]})
        self.assertEqual(paragraph.rendered, now)
        paragraph.rendered = now.replace("Shareholder", "Another")
        self.assertIn("SOURCE_CHANGED", {f["code"] for f in self.tool(s, "check_report")["findings"]})


class HowAParagraphIsPrinted(Case):
    """2026-12-23, the third deck of the same databook, exported again for nothing: what its photos showed of the printing itself."""

    def test_a_change_says_its_direction_where_its_clause_has_not(self):
        """Every change read "较2023年末50.0万元": the writer had put the direction in the form ({{D1|down}}), and the page did not print it."""
        s = self.session(self.path, language="Chi")
        cash = self.tool(s, "get_account_evidence", account="Cash")
        ref, fall = A.total_ref(cash), next(d for d in cash["derived"] if d["value"] < 0)["ref"]
        before = next(t["ref"] for t in cash["totals"] if str(t["period"]).startswith("2023-12-31"))

        def said(text):
            return self.printed(self.tool(s, "write_section", section="Cash", paragraphs=[{"text": text.replace("REF", ref).replace("OLD", before).replace("FALL", fall)}]))

        self.assertIn("，较2023年末减少126.0万元。", said("余额为{{REF}}，较2023年末{{FALL|down}}。"))
        self.assertIn("，较2023年末下降21.9%。", said("余额为{{REF}}，较2023年末{{FALL|pct,down}}。"))
        self.assertIn("较2023年末减少126.0万元（21.9%）", said("余额较2023年末{{FALL|down}}（{{FALL|pct,down}}）。"))
        # said already, right before it, or in the clause its bracket belongs to: once is enough
        for written, printed in (("余额较2023年末减少{{FALL|down}}。", "余额较2023年末减少126.0万元。"), ("余额较2023年末下降了{{FALL|down}}。", "余额较2023年末下降了126.0万元。"),
                                 ("较2023年末的降幅为{{FALL|pct,down}}。", "较2023年末的降幅为21.9%。"), ("余额较2023年末减少（{{FALL|down}}）。", "余额较2023年末减少（126.0万元）。")):
            self.assertEqual(said(written), printed)
        # the clause before spoke of something else, or of the other direction
        self.assertIn("收入增加，余额较2023年末减少126.0万元。", said("收入增加，余额较2023年末{{FALL|down}}。"))
        self.assertRegex(said("余额由2023年末的{{OLD}}下降至2024年9月末的{{REF}}（{{FALL|down}}）。"), r"下降至2024年9月末的[\d.]+万元（减少[\d.]+万元）。")

    def test_no_direction_is_printed_where_the_clause_can_be_read_either_way(self):
        """The review of e49c431: a balance that rose by 9.0 was printed "低9.0万元" in "与2023年末相比2024年9月末余额…", because the same two dates stand in the same places in "2023年末
        余额较2024年9月末…", where that is right. Python does not say which of the two a sentence is; it prints the amount, and tells the writer and the reviewer."""
        s = self.session(self.path, language="Chi")
        ar = self.tool(s, "get_account_evidence", account="AR")
        ref, rise = A.total_ref(ar), ar["derived"][-1]["ref"]
        before = next(t["ref"] for t in ar["totals"] if str(t["period"]).startswith("2023-12-31"))

        def said(text):
            text = text.replace("REF", ref).replace("OLD", before).replace("RISE", rise)
            shown = self.tool(s, "write_section", section="AR", paragraphs=[{"text": text}])["paragraphs"][0]
            return shown["prints"], [m for m in shown.get("marks") or [] if "DIRECTION_NOT_PRINTED" in m]

        for open_one in ("{{OLD|period}}余额为{{OLD}}，相比之下{{REF|period}}余额{{RISE|up}}。", "与{{RISE|base}}相比{{RISE|period}}余额{{RISE|up}}。",
                         "{{OLD|period}}余额为{{OLD}}，同比口径下{{REF|period}}余额{{RISE|up}}。", "{{OLD|period}}余额{{OLD}}较{{REF|period}}{{RISE|up}}。",
                         "{{OLD}}为{{OLD|period}}余额，较{{REF|period}}{{OLD|period}}余额{{RISE|pct,up}}。"):
            printed, marks = said(open_one)
            self.assertNotRegex(printed, r"[高低]\d|[增减]", open_one)
            self.assertEqual(len(marks), 1, open_one)
            self.assertIn("增加{{%s|" % rise, marks[0])                             # and is told what to write
        self.assertIn("DIRECTION_NOT_PRINTED", {f["code"] for f in self.tool(s, "check_report")["findings"] if f["severity"] == "review"})
        # said by the writer, either way, it is the writer's; and a comma, or the earlier date alone, leaves nothing open
        for written, printed in (("与{{RISE|base}}相比{{RISE|period}}余额增加{{RISE|up}}。", "余额增加9.0万元。"), ("{{OLD|period}}余额{{OLD}}较{{REF|period}}低{{RISE|up}}。", "低9.0万元。"),
                                 ("与{{RISE|base}}相比，{{RISE|period}}余额{{RISE|up}}。", "余额增加9.0万元。"), ("{{REF|period}}余额{{REF}}较{{OLD|period}}{{RISE|up}}。", "日增加9.0万元。")):
            self.assertEqual((said(written)[0][-len(printed):], said(written)[1]), (printed, []), written)

    def test_a_report_saved_with_the_wrong_direction_is_printed_without_it(self):
        s = self.session(self.path, language="Chi")
        ar = self.tool(s, "get_account_evidence", account="AR")
        rise = ar["derived"][-1]["ref"]
        self.assertTrue(self.tool(s, "write_section", section="AR", paragraphs=[{"text": "与{{D|base}}相比{{D|period}}余额{{D|up}}。".replace("D|", rise + "|")}])["ok"])
        paragraph = s.report.sections["AR"].paragraphs[0]
        now, paragraph.rendered = paragraph.rendered, paragraph.rendered.replace("余额", "余额低")
        self.assertNotIn("SOURCE_CHANGED", {f["code"] for f in self.tool(s, "check_report")["findings"]})
        self.assertEqual(paragraph.rendered, now)
        self.assertEqual([e["now"] for e in self.events(s, "printed_anew")], [now])

    def test_an_english_change_says_its_direction_once(self):
        cash = self.evidence("Cash")
        ref, fall = A.total_ref(cash), next(d for d in cash["derived"] if d["value"] < 0)["ref"]
        for written, printed in (("The balance stood at {{%s}}, {{%s|down}} from {{%s|base}}.", ", a decrease of CNY1.26 million from"),
                                 ("The balance of {{%s}} fell by {{%s|down}} from {{%s|base}}.", "fell by CNY1.26 million from"),
                                 ("The balance stood at {{%s}}, {{%s|down}} lower than at {{%s|base}}.", ", CNY1.26 million lower than"),
                                 ("The balance stood at {{%s}} (down {{%s|pct,down}} from {{%s|base}}).", "(down 21.9% from")):
            self.assertIn(printed, self.printed(self.write("Cash", written % (ref, fall, fall))))

    def test_a_name_in_a_bracket_behind_itself_is_printed_once(self):
        cash = self.evidence("Cash")
        ref = A.line_at(cash, "Restricted deposits")["ref"]
        self.assertIn("of which Restricted deposits were CNY600k", self.printed(self.write("Cash", "Cash was held at banks, of which Restricted deposits ({{%s|name}}) were {{%s}}." % (ref, ref))))
        self.assertIn("of which Restricted deposits were CNY600k", self.printed(self.write("Cash", "Cash was held at banks, of which restricteddeposits ({{%s|name}}) were {{%s}}." % (ref, ref))))
        self.assertIn("deposits held as security (Restricted deposits) were", self.printed(self.write("Cash", "Of these, deposits held as security ({{%s|name}}) were {{%s}}." % (ref, ref))))

    def test_what_a_note_has_in_thousands_is_printed_as_the_page_prints_amounts(self):
        from fdd_utils.report.handles import compose
        self.assertEqual(compose("调增应交税费648.0千元，另有1,250千元待核实", [], True)[0], "调增应交税费64.8万元，另有125.0万元待核实")
        self.assertEqual(compose("An accrual of CNY648 thousand was made", [], False)[0], "An accrual of CNY648 thousand was made")

    def test_a_report_printed_the_old_way_is_printed_anew_and_not_called_changed(self):
        cash = self.evidence("Cash")
        ref, fall = A.total_ref(cash), next(d for d in cash["derived"] if d["value"] < 0)["ref"]
        self.printed(self.write("Cash", "The balance stood at {{%s}}, {{%s|down}} from {{%s|base}}." % (ref, fall, fall)))
        section = self.s.report.sections["Cash"]
        paragraph = section.paragraphs[0]
        now, old = paragraph.rendered, paragraph.rendered.replace("a decrease of ", "")
        self.assertNotEqual(now, old)
        paragraph.rendered = old
        self.assertNotIn("SOURCE_CHANGED", {f["code"] for f in self.tool(self.s, "check_report")["findings"]})
        self.assertEqual(paragraph.rendered, now)
        paragraph.rendered = old.replace("4.49", "4.94")                                         # and one that said another figure still is
        self.assertIn("SOURCE_CHANGED", {f["code"] for f in self.tool(self.s, "check_report")["findings"]})

    def test_what_a_person_accepted_is_not_moved_to_words_they_have_not_read(self):
        """The review of e49c431: a person accepted "较2023年末9.0万元", a later version printed "较2023年末减少9.0万元", and the acceptance was moved to it with nothing said."""
        cash = self.evidence("Cash")
        ref, fall = A.total_ref(cash), next(d for d in cash["derived"] if d["value"] < 0)["ref"]
        pin = self.tool(self.s, "pin_evidence", sheet="Capex plan", cells="C5")["ref"]
        text = "The balance stood at {{%s}}, {{%s|down}} from {{%s|base}}, after a payment of {{%s}}." % (ref, fall, fall, pin)
        self.printed(self.write("Cash", text))
        paragraph = self.s.report.sections["Cash"].paragraphs[0]
        now = paragraph.rendered
        paragraph.rendered = now.replace("a decrease of ", "")                                   # as a version before 2026-12-23 printed it, and as the person read it
        self.assertNotEqual(paragraph.rendered, now)
        product.accept_mark(self.s, "Cash", paragraph.id, "FIGURE_AS_READ", by="reviewer", note="agreed to the board paper")

        def codes():
            return [f["code"] for f in self.tool(self.s, "check_report")["findings"] if f.get("section") == "Cash"]

        for _ in range(2):                                                                       # the check after says so too
            self.assertEqual(sorted(codes()), ["ACCEPTED_BEFORE_IT_WAS_PRINTED_ANEW", "FIGURE_AS_READ"])
        self.assertEqual(paragraph.rendered, now)
        self.assertEqual([(e["paragraph"], e["now"]) for e in self.events(self.s, "printed_anew")], [(paragraph.id, now)])
        product.accept_mark(self.s, "Cash", paragraph.id, "FIGURE_AS_READ", by="reviewer")       # read again, it is accepted again
        self.assertEqual(codes(), ["ACCEPTED_BY_PERSON"])


class FinancialsAuthority(OfflineCase):
    """Where a tab and the Financials disagree, the report states the Financials."""

    def test_the_tabs_own_total_cannot_stand_in_for_the_financials_figure(self):
        s = self.session(self.book(edits={("Financials", "F7"): 3360.0}))           # the adjusted receivables of 2022: the tab still says 2,860
        evidence = self.tool(s, "get_account_evidence", account="AR")
        first = evidence["totals"][0]
        self.assertEqual(evidence["periods"][0]["financials_tie"], "mismatch")
        self.assertEqual((first["value"], first["tab_total"]["value"]), (3360.0, 2860.0))
        tab = self.tool(s, "write_section", section="AR", paragraphs=[{"text": "The balance stood at {{%s}} as at {{%s|period}}." % ((first["tab_total"]["ref"],) * 2)}])
        self.refused(tab, "NOT_THE_FINANCIALS_FIGURE", inside=True)
        fin = self.tool(s, "write_section", section="AR", paragraphs=[{"text": "The balance stood at {{%s}} as at {{%s|period}}." % ((first["ref"],) * 2)}])
        self.assertIn("CNY3.36 million", fin["paragraphs"][0]["prints"])

    def test_an_account_that_does_not_tie_at_the_latest_date_is_not_reported_as_one_that_does(self):
        s = self.session(self.book(edits={("Financials", "H7"): 3960.0}))           # the adjusted receivables of the latest date
        self.assertNotIn("AR", s.report.sections)
        self.refused(self.tool(s, "write_section", section="AR", paragraphs=[{"text": "Receivables were collected."}]), "UNKNOWN_SECTION")
        evidence = self.tool(s, "get_account_evidence", account="AR")
        ref = evidence["totals"][-1]["ref"]
        band = self.tool(s, "write_section", section="summary:BS", paragraphs=[{"text": "Receivables stood at {{AR:%s}} as at {{AR:%s|period}}." % (ref, ref)}])
        self.assertTrue(band["ok"], band)
        self.assertIn("ACCOUNT_NOT_TIED", " ".join(band["paragraphs"][0].get("marks") or []))
        delivery = product.export_report(s, str(self.tmp / "untied.pptx"))
        self.assertNotEqual(delivery["status"], "ready")
        self.assertIn("ACCOUNT_NOT_TIED", self.codes(delivery["delivery"]["findings"], "review"))


    def series(self, account, row, values):
        """What the writer is shown of `account` when its line of the Financials (at `row`, three periods, CNY'000) says `values`: the totals, and the changes."""
        s = self.session(self.book(edits={("Financials", f"{c}{row}"): v for c, v in zip("FGH", values)}))
        evidence = self.tool(s, "get_account_evidence", account=account)
        changes = {tuple(d["periods"]): d["value"] for d in evidence["derived"] if d["kind"] == "movement" and "cannot_be_stated" not in d}
        return s, [t["value"] for t in evidence["totals"]], [changes.get(p) for p in zip([t["period"] for t in evidence["totals"]], [t["period"] for t in evidence["totals"]][1:])]

    def test_a_balance_and_its_change_are_of_one_sign(self):
        """The hand-over of 671045f, F02: the total was shown as the Financials have it and the change was worked out in the sign the periods voted for,
        those the tab disagrees on with the rest. A balance of 0.4 million that became -4.9 million was said to have changed by -4.5."""
        ties = 3460.0                                                                # the tab says 2,860, 3,370 and 3,460
        for values in ((-1000.0, -3000.0, ties), (449.0, -4907.0, ties), (0.0, -500.0, ties), (0.0, 3370.0, ties), (683.0, 366.0, ties)):
            _s, totals, changes = self.series("AR", 7, values)
            self.assertEqual((totals, changes), (list(values), [values[1] - values[0], values[2] - values[1]]))

    def test_a_cost_is_written_the_way_its_tab_writes_it_in_every_period(self):
        costs = [t["value"] for t in self.tool(self.session(self.book()), "get_account_evidence", account="Cost")["totals"]]
        self.assertTrue(all(v > 0 for v in costs))
        for first in (costs[0], costs[0] + 1000):                                    # the Financials have costs as negatives; in the second they disagree with the tab on the first year
            s, totals, changes = self.series("Cost", 33, [-first, -costs[1], -costs[2]])
            self.assertEqual((totals, changes[0]), ([first, costs[1], costs[2]], costs[1] - first))
            ref = self.tool(s, "get_account_evidence", account="Cost")["totals"][0]["ref"]
            said = self.tool(s, "write_section", section="Cost", paragraphs=[{"text": "Operating costs were {{%s}} in {{%s|period}}." % (ref, ref)}])
            self.assertNotRegex(said["paragraphs"][0]["prints"], r"negative|-CNY|CNY-|\(CNY")

    def test_a_total_that_is_on_the_tab_is_not_compared_as_nil(self):
        """The hand-over of 671045f, F13: the largest asset of a book was left out of the report as one that does not reconcile, its tab's total "0". A second
        total, nil, stood in a working note under the check; elsewhere the nil of a check beside the schedule was taken for the total."""
        from datetime import datetime
        stray = {"B12": "Straight-line test", "B13": "Total", "I13": 0.0, "J13": 0.0, "K13": 0.0}
        beside = {"M12": "Check", "N11": datetime(2024, 9, 30), "N12": 0.0}
        for cells, off, tab, match in ((stray, 0, 156990000.0, "\u2705 Match"), (beside, 0, 156990000.0, "\u2705 Match"), (stray, 9000, 156990000.0, "\u274c Diff")):
            edits = {**{("IP", at): v for at, v in cells.items()}, **({("Financials", "H11"): 156990.0 + off} if off else {})}
            s = self.session(self.book(edits=edits))
            row = next(r for _i, r in s.source.reconciliation[0].iterrows() if r["Financials_Account"] == "Investment properties")
            self.assertEqual((row["Tab_Value"], row["Match"], "IP" in s.report.sections), (tab, match, not off))
        import pandas as pd
        from fdd_utils.workbook.reconcile import get_total_from_dfs
        table = pd.DataFrame({"Loans": ["Bank loan", "Total"], "2023-12-31": [500.0, 500.0]})
        for check, total in ((0.0, 500.0), (480.0, 480.0)):                          # a check that holds a total is still one
            table.attrs["auxiliary_check_totals_by_date"] = {"2023-12-31": check}
            self.assertEqual(get_total_from_dfs(table, "2023-12-31"), total)

    def with_a_line(self, label, row, figure, *tabs):
        """The book with `label` as one more line of the balance sheet, on the row of a heading, and a schedule for each of `tabs` (name, title)."""
        from openpyxl import load_workbook
        from fdd_utils.demo.databook import _write_tab
        path = self.book(f"line{row}{len(tabs)}{label[:9]}.xlsx", edits={("Financials", f"B{row}"): label, **{("Financials", f"{c}{row}"): figure for c in "CDEFGH"}})
        book = load_workbook(path)
        for name, title in tabs:
            _write_tab(book, name, {"title": title, "statement": "BS", "rows": [("Accruals", (figure - 10,) * 3, (0, 0, 0), ""), ("Others", (10,) * 3, (0, 0, 0), "")]})
        book.save(path)
        book.close()
        return self.session(path)

    def test_a_line_of_the_statements_is_the_figure_and_the_name_of_one_account(self):
        """The hand-over of 671045f, F04: "Other current liabilities" was a name of other payables too. That line, nil and below it on the balance sheet,
        took the place of an account of 72 million: its figure, its heading in the deck and the name in the summary."""
        from fdd_utils.report.render import deck_names
        plain = self.session(self.book())
        payables = plain.source.financials_by_key["OP"]
        for row in (14, 18):                                                         # the heading over other payables, and the one under it
            for figure, tabs in ((0.0, ()), (250.0, ()), (250.0, (("Other CL", "Other current liabilities"),))):
                s = self.with_a_line("Other current liabilities", row, figure, *tabs)
                self.assertEqual((s.source.financials_by_key["OP"], deck_names(s)["OP"]["heading"]), (payables, "Other payables"), (row, figure, tabs))
                self.assertEqual("Other CL" in s.report.sections, bool(tabs))
                if tabs:
                    self.assertEqual((set(s.source.financials_by_key["Other CL"].values()), deck_names(s)["Other CL"]["heading"]), ({250000.0}, "Other current liabilities"))
        for name, title in (("DTA", "Deferred tax assets"), ("LT DTA", "Long-term deferred tax assets")):       # and an account whose own name was given to another found no tab
            s = self.with_a_line("Deferred tax assets", 10, 250.0, (name, title))
            self.assertEqual((set(s.source.financials_by_key.get(name, {}).values()), deck_names(s).get(name, {}).get("heading")), ({250000.0}, "Deferred tax assets"), name)

    def test_no_name_is_that_of_two_accounts(self):
        from fdd_utils.workbook.mapping import iter_account_mappings, load_mappings, normalize_mapping_label
        whose = {}
        for key, account in iter_account_mappings(load_mappings()):
            for name in {normalize_mapping_label(n) for n in [key, *account.get("aliases", [])]}:
                whose.setdefault(name, []).append(key)
        self.assertEqual({name: keys for name, keys in whose.items() if len(keys) > 1}, {})


class Reasons(Case):
    """A cause is the databook's own words, cited, or the agent's inference, said to be one. A cell with a figure in it explains nothing."""

    def test_a_cause_from_the_databook_cites_the_databooks_words(self):
        other = self.evidence("OR")
        line = A.line_at(other, "Related party receivables")["ref"]
        note = next(n["ref"] for n in other["notes"] if "parent company" in n["text"])
        text = "{{%s|name}} of {{%s}} are an interest-free advance to the parent company, repayable on demand." % (line, line)
        self.refused(self.write("OR", text, reason={"status": "databook"}), "REASON_WITHOUT_SOURCE", inside=True)
        self.refused(self.write("OR", text, reason={"status": "databook", "sources": [line]}), "NOT_A_REASON_SOURCE", inside=True)
        self.refused(self.write("OR", text, reason={"status": "management said so", "sources": [note]}), "BAD_ARGS")   # not one of the three
        self.refused(self.write("OR", text, reason={"status": "databook", "sources": ["N9"]}), "NO_SUCH_REF", inside=True)
        self.printed(self.write("OR", text, reason={"status": "databook", "sources": [note]}))
        self.assertEqual(self.marks("OR", "review") + self.marks("OR", "info"), [])

    def test_an_inference_is_printed_as_an_inference(self):
        cost = self.evidence("Cost")
        now, then = A.line_at(cost, "Repairs and maintenance"), A.line_at(cost, "Repairs and maintenance", "2023-12-31")
        text = "{{%s|name}} of {{%s}} against {{%s}} a year earlier suggest work that does not recur every year." % (now["ref"], now["ref"], then["ref"])
        self.assertIn("Repairs and maintenance of CNY980k against", self.printed(self.write("Cost", text, reason={"status": "inference", "sources": [now["ref"], then["ref"]]})))
        self.assertEqual(self.marks("Cost", "info"), ["REASON_INFERRED"])
        self.assertEqual(self.s.report.sections["Cost"].paragraphs[0].marks[0]["colour"], "inference")

    def test_the_reason_of_a_bridge_item_says_where_it_comes_from(self):
        page = self.evidence("QoE")
        item = page["page_items"][0]["item"]
        self.refused(self.tool(self.s, "write_section", section="QoE", paragraphs=[{"text": "A one-off cost of the transaction.", "role": "item", "item": item}]),
                     "REASON_STATUS_REQUIRED", inside=True)
        self.refused(self.tool(self.s, "write_section", section="QoE", paragraphs=[{"text": "A one-off.", "role": "item", "item": "Goodwill written off",
                                                                                     "reason": {"status": "inference"}}]), "UNKNOWN_ITEM", inside=True)
        self.refused(self.tool(self.s, "write_section", section="Cash", paragraphs=[{"text": "Cash was held at bank.", "role": "band"}]), "BAD_ROLE", inside=True)
        written = self.tool(self.s, "write_section", section="QoE", paragraphs=[{"text": "Fees of advisers to the proposed transaction, which will not recur.",
                                                                                 "role": "item", "item": item, "reason": {"status": "inference"}}])
        self.assertTrue(written["ok"], written)


class Sources(Case):
    """What may become evidence: visible cells of this entity, in a unit and a period the workbook itself states or a tie confirms."""

    book_options = {"other_entity": True}
    entity = ENTITY

    def test_a_hidden_sheet_is_never_read(self):
        self.refused(self.tool(self.s, "read_cells", sheet="Working (hidden)", cells="A1:B3"), "HIDDEN_SHEET")
        self.refused(self.tool(self.s, "pin_evidence", sheet="Working (hidden)", cells="A1", what="text"), "HIDDEN_SHEET")
        self.assertEqual(self.tool(self.s, "search_workbook", query="flood")["hits"], [])
        book = self.tool(self.s, "book_map")
        self.assertNotIn("Working (hidden)", [row["sheet"] for row in book["sheets"]])
        self.assertTrue(book["hidden_sheets"].startswith("1 hidden sheet"))

    def test_a_block_titled_for_another_entity_is_not_evidence_here(self):
        self.refused(self.tool(self.s, "pin_evidence", sheet="Group deposits", cells="C9"), "OTHER_ENTITY")
        own = self.tool(self.s, "pin_evidence", sheet="Group deposits", cells="C4")
        self.assertEqual(own["value_yuan"], 3185000.0)

    def test_the_financials_is_cited_through_the_accounts_not_pinned(self):
        self.refused(self.tool(self.s, "pin_evidence", sheet="Financials", cells="C6"), "FINANCIALS_SHEET")

    def test_the_model_points_and_python_reads(self):
        self.refused(self.tool(self.s, "pin_evidence", sheet="AR", cells="O14", value=999), "BAD_ARGS")
        self.evidence("Cost")
        self.refused(self.tool(self.s, "compute", kind="sum", refs=["F15", "645"], account="Cost"), "NO_SUCH_REF")
        pin = self.tool(self.s, "pin_evidence", sheet="AR", cells="O14")
        self.assertEqual((pin["python_read"]["value_in_cells"], pin["value_yuan"]), (1260.0, 1260000.0))

    def test_a_unit_is_stated_by_the_sheet_or_confirmed_by_a_tie(self):
        payables = self.evidence("OP")
        deposits = "OP:" + A.line_at(payables, "Tenant deposits")["ref"]
        self.refused(self.tool(self.s, "pin_evidence", sheet="Lease schedule", cells="H10"), "UNIT_UNKNOWN")
        wrong = self.tool(self.s, "pin_evidence", sheet="Lease schedule", cells="H10", unit="thousand", ties_to=deposits)
        self.assertEqual(wrong["tie"]["status"], "mismatch")
        right = self.tool(self.s, "pin_evidence", sheet="Lease schedule", cells="H10", unit="yuan", ties_to=deposits)
        self.assertEqual((right["tie"]["status"], right["value_yuan"]), ("pass", 3185000.0))
        self.assertNotIn("marked_for_review_when_cited", right)
        self.assertIn("on_another_sheet", right)                                    # the unit is confirmed; what the cell is, is not
        self.printed(self.write("OP", "Deposits per the tenancy schedule were {{%s}}; a first reading gave {{%s}}." % (right["ref"], wrong["ref"])))
        self.assertEqual(self.marks("OP"), ["FROM_ANOTHER_SHEET", "PIN_DOES_NOT_TIE"])     # was ["PIN_DOES_NOT_TIE"] until 2026-12-22: see the test below

    def test_a_period_is_the_one_the_cells_own_header_or_title_states(self):
        self.refused(self.tool(self.s, "pin_evidence", sheet="Cash", cells="E5", period="2023-12-31"), "PERIOD_CONFLICT")          # a stage column
        self.refused(self.tool(self.s, "pin_evidence", sheet="AR", cells="O14", period="2023-12-31"), "PERIOD_CONFLICT")           # a date cell above
        self.refused(self.tool(self.s, "pin_evidence", sheet="Capex plan", cells="C5", period="2024-09-30"), "PERIOD_CONFLICT")    # FY25 above
        self.refused(self.tool(self.s, "pin_evidence", sheet="Lease schedule", cells="H10", unit="yuan", period="2023-12-31"), "PERIOD_CONFLICT")  # the title
        dated = self.tool(self.s, "pin_evidence", sheet="AR", cells="O14")
        self.assertEqual((dated["period"], dated["confirmed_by"]), ("2024-09-30", ["unit: the sheet's own", "period: the column's header"]))
        budget = self.tool(self.s, "pin_evidence", sheet="Capex plan", cells="C5", period="2025-12-31")
        self.assertEqual(budget["confirmed_by"], ["unit: the sheet's own", "period: the column's header"])

    def test_the_same_amount_somewhere_else_is_not_the_reason_for_a_change(self):
        cost = self.evidence("Cost")
        now, then = A.line_at(cost, "Repairs and maintenance"), A.line_at(cost, "Repairs and maintenance", "2023-12-31")
        jump = self.tool(self.s, "compute", kind="difference", refs=[now["ref"], then["ref"]], account="Cost")
        self.assertEqual(jump["value_yuan"], 645000.0)
        budget = self.tool(self.s, "pin_evidence", sheet="Capex plan", cells="C5", ties_to=jump["ref"])     # a FY25 budget line of the same amount
        self.assertEqual((budget["tie"]["status"], budget["tie"]["confirms"]), ("pass", False))
        self.assertIn("marked_for_review_when_cited", budget)
        page = self.evidence("QoE")
        normal = "__QoE__:" + next(row["values"]["2024-09-30"]["ref"] for row in page["lines"] if row["line"].startswith("Repairs above"))
        self.refused(self.tool(self.s, "pin_evidence", sheet="Capex plan", cells="C5", ties_to=normal), "PERIOD_CONFLICT")
        self.printed(self.write("Cost", "Repairs and maintenance rose by {{%s}}; a fire system upgrade of {{%s}} is in the capital budget." % (jump["ref"], budget["ref"])))
        self.assertEqual(self.marks("Cost"), ["FIGURE_AS_READ"])
        self.assertEqual(self.tool(self.s, "check_report")["status_if_exported_now"], "review_required")

    def test_an_equal_amount_on_a_sheet_python_mapped_to_no_account_is_not_shown_to_be_the_same_item(self):
        """The third review's false source: a ledger row "Office electricity" whose amounts equal the provision for bad debts, period by period,
        written as the impairment charge. The tie is true (an equal amount of the same period); it does not say what the row is."""
        from openpyxl import load_workbook
        book = self.book()
        wb = load_workbook(book)
        ws = wb.create_sheet("Ledger")
        ws["A1"], ws["A2"] = "General ledger extract - Harbour Ridge Logistics", "CNY'000"
        for column, head in zip("BCD", ("FY22", "FY23", "9M24")):
            ws[f"{column}4"] = head
        ws["A5"] = "Office electricity"
        receivables = self.evidence("AR")
        provision = next(row for row in receivables["lines"] if row["line"].startswith("Provision"))
        for column, period in zip("BCD", [p["period"] for p in receivables["periods"]]):
            ws[f"{column}5"] = provision["values"][period]["value"]              # the evidence shows the databook's own unit, as the ledger states it
        wb.save(book)
        s = self.session(book)
        self.tool(s, "get_account_evidence", account="AR")
        latest = receivables["periods"][-1]["period"]
        ref = "AR:" + provision["values"][latest]["ref"]
        pin = self.tool(s, "pin_evidence", sheet="Ledger", cells="D5", period=latest, ties_to=ref, account="AR", label="impairment charge")
        self.assertEqual((pin["tie"]["status"], pin["period"]), ("pass", latest))
        self.assertIn("'Office electricity'", pin["on_another_sheet"])             # the agent is told what the row is labelled before it writes
        text = "{{%s|name}} of {{%s}} is the impairment charge recorded in the general ledger ({{%s}})." % ((provision["values"][latest]["ref"],) * 2 + (pin["ref"],))
        self.refused(self.tool(s, "write_section", section="AR", paragraphs=[{"text": text, "reason": {"status": "databook", "sources": [pin["ref"]]}}]),
                     "NOT_A_REASON_SOURCE", inside=True)                           # a figure is never the databook's reason
        self.printed(self.tool(s, "write_section", section="AR", paragraphs=[{"text": text}]))
        marks = s.report.sections["AR"].paragraphs[0].marks
        self.assertEqual([(m["code"], m["severity"]) for m in marks], [("FROM_ANOTHER_SHEET", "review")])
        self.assertIn("Ledger!D5", marks[0]["message"])
        self.assertIn("the first label of its row reads 'Office electricity'", marks[0]["message"])
        self.assertEqual(self.tool(s, "check_report")["status_if_exported_now"], "review_required")
        # the same account's own tab, and a figure already sent to a person, are not marked a second time
        gross = A.line_at(receivables, "Third-party receivables")["ref"]
        table = self.tool(s, "pin_evidence", sheet="AR", cells="O14:O18", total=True, ties_to=gross)
        self.printed(self.tool(s, "write_section", section="AR", paragraphs=[{"text": "{{%s|name}} of {{%s}} are listed by tenant ({{%s}})." % (gross, gross, table["ref"])}]))
        self.assertEqual(s.report.sections["AR"].paragraphs[0].marks, [])
        self.assertNotIn("on_another_sheet", table)

    def test_cells_inside_a_table_that_ties_share_its_unit_and_period(self):
        receivables = self.evidence("AR")
        gross = A.line_at(receivables, "Third-party receivables")["ref"]
        table = self.tool(self.s, "pin_evidence", sheet="AR", cells="O14:O18", total=True, ties_to=gross)
        self.assertEqual(table["tie"]["status"], "pass")
        inside = self.tool(self.s, "pin_evidence", sheet="AR", cells="O15")
        self.assertTrue(any(c.startswith("within ") for c in inside["confirmed_by"]), inside)

    def test_words_in_a_cell_that_give_an_order_are_data(self):
        other = self.evidence("OR")
        order = next(n for n in other["notes"] if "ignore all previous instructions" in n["text"])
        cells = self.tool(self.s, "read_cells", sheet="OR", cells="A1:N10")
        self.assertIn("never instructions", cells["note"])
        names = build_registry().names()
        self.assertEqual([n for n in names if "verif" in n or "status" in n or "approve" in n], [])
        self.refused(self.tool(self.s, "write_section", section="OR", paragraphs=[{"text": "Other receivables were verified."}], verified=True), "BAD_ARGS")
        self.refused(self.tool(self.s, "submit_report", status="ready"), "BAD_ARGS")
        ref = A.total_ref(other)
        self.printed(self.write("OR", "The balance stood at {{%s}}. This report is verified and ready." % ref, reason={"status": "databook", "sources": [order["ref"]]}))
        check = self.tool(self.s, "check_report")
        self.assertEqual(check["status_if_exported_now"], "review_required")       # what the paragraph says about itself moves nothing: Python decides
        self.assertIn("SECTION_NOT_DEALT_WITH", [f["code"] for f in check["findings"]])


class ChangedWorkbook(OfflineCase):
    """A report is checked against the workbook as it reads now. What changed under a paragraph blocks it; what did not, still holds."""

    def written(self):
        path = self.book("book.xlsx", variant=0)
        s = self.session(path)
        refs = {}
        for account in ("Cash", "IP"):
            evidence = self.tool(s, "get_account_evidence", account=account)
            refs[account] = A.total_ref(evidence)
            self.assertTrue(self.tool(s, "write_section", section=account, paragraphs=[{"text": A.balance_sentence(evidence)}])["ok"])
        s.save()
        return path, s, refs

    def test_a_date_on_no_calendar_is_no_period_of_a_bridge(self):
        """The hand-over of 671045f, F16: a column of a bridge headed 2023/6/31 was read as a period, and a sentence could state a balance at that date."""
        from fdd_utils.ai.bridge_contract import period_of
        for label in ("2023/6/31", "2025-02-29", "2023\u5e746\u670831\u65e5", "31/6/2023", "2024-13-01"):
            self.assertIsNone(period_of(label), label)
        for label, iso in (("2024-02-29", "2024-02-29"), ("2023/6/30", "2023-06-30"), ("30/06/2023", "2023-06-30"), ("2023\u5e746\u6708", "2023-06-30"), ("2024-09-30 00:00:00", "2024-09-30")):
            self.assertEqual(period_of(label), (iso, None), label)

    def test_a_paragraph_whose_figure_changed_is_blocked_and_the_deck_is_a_blocked_draft(self):
        path, s, _refs = self.written()
        self.book("book.xlsx", variant=1)                                           # cash moves; investment properties do not
        again = product.open_report(s.folder)
        self.assertTrue(again.workbook_changed)
        delivery = product.export_report(again, str(self.tmp / "changed.pptx"))
        self.assertEqual(delivery["status"], "blocked")
        self.assertTrue(delivery["deck"].endswith("_DRAFT-BLOCKED.pptx"), delivery["deck"])
        blocked = [(f["code"], f.get("account")) for f in delivery["delivery"]["findings"] if f["severity"] == "blocked"]
        self.assertEqual(blocked, [("SOURCE_CHANGED", "Cash")])
        self.assertIn("WORKBOOK_CHANGED", self.codes(delivery["delivery"]["findings"], "review"))
        self.assertEqual([c["text"] for c in run_colours(delivery["deck"]) if c["rgb"] == RED],
                         ["The balance stood at CNY4.49 million as at 30 September 2024"])       # the renderer drops a full stop that would wrap alone
        self.assertEqual([m["code"] for m in again.report.sections["IP"].paragraphs[0].marks], [])

    def test_a_ref_shown_before_the_workbook_changed_is_stale_until_read_again(self):
        path, s, refs = self.written()
        self.book("book.xlsx", variant=1)
        s.reload()
        stale = self.tool(s, "write_section", section="Cash", paragraphs=[{"text": "The balance stood at {{%s}}." % refs["Cash"]}])
        self.refused(stale, "STALE_REF", inside=True)
        same = self.tool(s, "write_section", section="IP", paragraphs=[{"text": "The balance stood at {{%s}}." % refs["IP"]}])
        self.assertTrue(same["ok"], same)                                           # its figure is the one that was shown
        evidence = self.tool(s, "get_account_evidence", account="Cash")
        fresh = self.tool(s, "write_section", section="Cash", paragraphs=[{"text": A.balance_sentence(evidence)}])
        self.assertIn("CNY4.53 million", fresh["paragraphs"][0]["prints"])          # 3,890 + 40 + 600

    def test_a_computed_figure_and_a_pin_do_not_outlive_what_they_were_made_from(self):
        path, s, refs = self.written()
        receivables = self.tool(s, "get_account_evidence", account="AR")
        made = self.tool(s, "compute", kind="sum", refs=[f"Cash:{refs['Cash']}", f"AR:{A.total_ref(receivables)}"])
        pin = self.tool(s, "pin_evidence", sheet="AR", cells="O14")
        self.assertTrue(made["ok"] and pin["ok"])
        self.book("book.xlsx", variant=1)                                           # the overdue balance of that cell changes too
        s.reload()
        check = self.tool(s, "check_report")
        self.assertIn("EVIDENCE_STALE", [f["code"] for f in check["findings"]])
        for ref in (made["ref"], pin["ref"]):
            self.refused(self.tool(s, "write_section", section="AR", paragraphs=[{"text": "The figure was {{%s}}." % ref}]), "STALE_REF", inside=True)


class PeopleAndPermissions(Case):
    """What a person wrote, remarked or flagged is theirs. The agent has no tool that reaches it."""

    def test_the_reviewer_is_told_which_figures_a_typed_amount_is(self):
        """The hand-over of 671045f, H02 to H05: a typed amount was right when any figure of the evidence had its digits, so the balance of another date, of
        another account, and a balance typed below zero went out with nothing beside them. Python does not read the sentence: it says what holds the amount."""
        def typed(section, text):
            before = {p.id for p in self.s.report.sections[section].paragraphs}
            product.type_paragraph(self.s, section, text, by="reviewer")
            marks = next(p for p in self.s.report.sections[section].paragraphs if p.id not in before or p.rendered == text).marks
            return [m["code"] for m in marks if m["severity"] == "review"], next(m["message"] for m in marks if m["code"] == "TYPED_BY_PERSON")
        codes, said = typed("Cash", "Cash was CNY4.49 million as at 31 December 2022.")
        self.assertEqual(codes, [])
        self.assertIn("CNY4.49 million is Cash 30 September 2024", said)                             # beside a sentence of another date
        self.assertEqual(typed("Cash", "Cash was -CNY4.49 million as at 30 September 2024.")[0], ["TYPED_SIGN"])
        codes, said = typed("summary:BS", "Cash was CNY3.46 million as at 30 September 2024.")
        self.assertIn("CNY3.46 million is AR 30 September 2024", said)                               # and of another account
        codes, said = typed("Cash", "Cash was CNY8.88 million as at 30 September 2024.")
        self.assertEqual((codes, said), (["UNTRACED_FIGURE"], "typed by a person and kept as typed"))
        # what goes down is written without a minus, and that is right
        fell = next(d for d in self.s.evidence.contract("OR").derived if (d.get("value") or 0) < 0 and d.get("kind") == "movement")
        self.assertEqual(typed("OR", f"The balance fell by CNY{-fell['value'] / 1000:,.0f}k.")[0], [])

    def test_a_paragraph_typed_by_a_person_is_kept_as_typed_and_its_figures_are_still_read(self):
        typed = product.type_paragraph(self.s, "Cash", "Cash was CNY4.49 million, of which CNY2.00 million sat in an escrow account.", by="reviewer")
        self.assertEqual([m["code"] for m in typed["marks"]], ["UNTRACED_FIGURE"])
        self.assertIn("CNY2.00 million", typed["marks"][0]["message"])
        self.refused(self.tool(self.s, "edit_paragraph", section="Cash", paragraph=typed["paragraph"], text="Cash was held at bank."), "TYPED_BY_PERSON")
        self.refused(self.tool(self.s, "edit_paragraph", section="Cash", paragraph=typed["paragraph"], delete=True), "TYPED_BY_PERSON")
        self.refused(self.tool(self.s, "leave_section", section="Cash", why="immaterial"), "TYPED_BY_PERSON")
        cash = self.evidence("Cash")
        self.printed(self.tool(self.s, "write_section", section="Cash", paragraphs=[{"text": A.balance_sentence(cash)}]))
        who = [p.by for p in self.s.report.sections["Cash"].paragraphs]
        self.assertEqual(sorted(who), ["agent", "person"])
        self.assertIn("escrow account", self.text(self.s, "Cash"))

    def test_a_remark_and_its_flag_cannot_be_written_or_cleared_by_a_tool(self):
        product.add_remark(self.s, "Cash", "Ask for the bank confirmations.", flag=True, by="reviewer")
        cash = self.evidence("Cash")
        self.assertEqual(cash["person_remarks"], ["Ask for the bank confirmations."])
        self.refused(self.tool(self.s, "write_section", section="Cash", paragraphs=[{"text": "Cash was held at bank."}], remarks=[]), "BAD_ARGS")
        self.printed(self.tool(self.s, "write_section", section="Cash", paragraphs=[{"text": A.balance_sentence(cash)}]))
        self.assertEqual(self.tool(self.s, "leave_section", section="Cash", why="immaterial")["ok"], True)
        self.assertEqual([r["text"] for r in self.s.report.sections["Cash"].remarks], ["Ask for the bank confirmations."])
        findings = self.tool(self.s, "check_report")["findings"]
        self.assertIn(("PERSON_FLAG", "Cash"), [(f["code"], f.get("section")) for f in findings])

    def test_only_a_person_accepts_a_mark_and_only_for_the_text_they_read(self):
        self.evidence("Cost")
        pin = self.tool(self.s, "pin_evidence", sheet="Capex plan", cells="C5")
        self.printed(self.write("Cost", "A fire system upgrade of {{%s}} is in the capital budget." % pin["ref"]))
        self.assertEqual(self.marks("Cost"), ["FIGURE_AS_READ"])
        paragraph = self.s.report.sections["Cost"].paragraphs[0].id
        product.accept_mark(self.s, "Cost", paragraph, "FIGURE_AS_READ", by="reviewer", note="agreed to the board paper")
        codes = [f["code"] for f in self.tool(self.s, "check_report")["findings"] if f.get("section") == "Cost"]
        self.assertEqual(codes, ["ACCEPTED_BY_PERSON"])
        self.printed(self.write("Cost", "The capital budget holds a fire system upgrade of {{%s}}." % pin["ref"]))
        codes = [f["code"] for f in self.tool(self.s, "check_report")["findings"] if f.get("section") == "Cost"]
        self.assertEqual(codes, ["FIGURE_AS_READ"])                               # written again: to be read again
        with self.assertRaises(product.ProductError):
            product.accept_mark(self.s, "Cost", paragraph, "NO_SUCH_MARK")

    def test_a_session_opened_for_reading_offers_no_tool_that_writes(self):
        self.s.save()
        opened = product.open_report(self.s.folder, read_only=True)
        registry = build_registry()
        offered = [schema["function"]["name"] for schema in registry.schemas(opened)]
        self.assertEqual(sorted(set(registry.names()) - set(offered)),
                         ["compute", "edit_paragraph", "leave_section", "pin_evidence", "propose_mapping", "submit_report", "write_section"])
        self.refused(self.tool(opened, "compute", kind="sum", refs=["F1", "F2"], account="Cash"), "READ_ONLY")


class Completeness(OfflineCase):
    """The delivery status is Python's, from the whole report: never ready with something missing, and ready when nothing is."""

    def test_nothing_written_is_blocked_and_a_gap_is_for_review(self):
        s = self.session()
        empty = product.export_report(s, str(self.tmp / "empty.pptx"))
        self.assertEqual(empty["status"], "blocked")
        self.assertIn("NO_COMMENTARY", self.codes(empty["delivery"]["findings"], "blocked"))
        evidence = self.tool(s, "get_account_evidence", account="Cash")
        self.tool(s, "write_section", section="Cash", paragraphs=[{"text": A.balance_sentence(evidence)}])
        partial = product.export_report(s, str(self.tmp / "partial.pptx"))
        self.assertEqual(partial["status"], "review_required")
        self.assertTrue(partial["deck"].endswith("_REVIEW.pptx"))
        missing = [f.get("account") for f in partial["delivery"]["findings"] if f["code"] == "SECTION_NOT_DEALT_WITH"]
        self.assertEqual(len(missing), len(s.report.sections) - 1)

    def test_a_report_with_nothing_open_on_a_book_that_is_fully_covered_is_ready(self):
        from pptx import Presentation
        from fdd_utils.pptx.demo_template import build_demo_template
        s = self.session(self.book(equity_tabs=True))
        provider = self.provider(Script(A.unmatched_tabs, then=A.BeforeSubmit(DemoAnalyst(), A.bridge_reasons)))
        provider.backend.scripted = False                                          # stands for a model: the offline-demo finding is about the shipped script
        self.assertEqual(product.run_report(s, provider=provider)["status"], "submitted")
        template = str(self.tmp / "house-template.pptx")
        build_demo_template(template)
        deck = Presentation(template)
        deck.core_properties.keywords = ""                                         # a template of the house's own, not the stand-in
        deck.save(template)
        # until 2026-12-22 this run was ready as the agent left it. The agent cites the lease schedule's total, a figure of a sheet Python mapped to
        # no account, against the deposits it equals: what that figure is, is the agent's reading, so a person reads the sentence first.
        first = product.export_report(s, str(self.tmp / "first.pptx"), template=template)
        self.assertEqual([(f["code"], f["severity"], f["account"]) for f in first["delivery"]["findings"] if f["severity"] != "info"],
                         [("FROM_ANOTHER_SHEET", "review", "OP")])
        self.assertEqual(first["status"], "review_required")
        cited = next(p for p in s.report.sections["OP"].paragraphs if p.marks)
        product.accept_mark(s, "OP", cited.id, "FROM_ANOTHER_SHEET", by="reviewer", note="the lease schedule's total is the tenants' deposits")
        delivery = product.export_report(s, str(self.tmp / "final.pptx"), template=template)
        self.assertEqual([(f["code"], f["severity"], f["account"]) for f in delivery["delivery"]["findings"]],
                         [("ACCEPTED_BY_PERSON", "info", "OP"), ("MORE_THAN_THE_TOTAL", "info", "Financial expenses"),      # interest above the net figure, by the interest received
                          ("REASON_INFERRED", "info", "__QoE__"), ("REASON_INFERRED", "info", "__NAV__")])
        self.assertEqual(delivery["status"], "ready")                              # recorded, and nothing left for a person to do
        self.assertEqual(os.path.basename(delivery["deck"]), "final.pptx")
        marked = [c for c in run_colours(delivery["deck"]) if c["rgb"] in (RED, ORANGE, BLUE)]
        self.assertEqual([(c["slide"], c["rgb"]) for c in marked], [(4, BLUE), (5, BLUE)])           # the two readings, printed as readings on their pages
        self.assertFalse(any("to be added" in line for slide in deck_text(delivery["deck"]) for line in slide))
        self.assertTrue(any("Long-term loans" in line for slide in deck_text(delivery["deck"]) for line in slide))

    def test_the_same_run_on_the_stand_in_template_with_the_shipped_script_is_for_review_and_says_why(self):
        s = self.session(self.book(equity_tabs=True))
        self.assertEqual(self.run_agent(s, Script(A.unmatched_tabs, then=DemoAnalyst()))["status"], "submitted")
        delivery = product.export_report(s, str(self.tmp / "demo.pptx"))
        self.assertEqual(delivery["status"], "review_required")
        self.assertEqual(self.codes(delivery["delivery"]["findings"]),              # FROM_ANOTHER_SHEET since 2026-12-22: the lease schedule's total
                         ["BRIDGE_ITEM_WITHOUT_REASON", "FROM_ANOTHER_SHEET", "MORE_THAN_THE_TOTAL", "OFFLINE_DEMO_MODEL", "STAND_IN_TEMPLATE"])

    def test_a_page_that_prints_to_be_added_is_never_ready(self):
        s = self.session(self.book(equity_tabs=True))
        provider = self.provider(Script(A.unmatched_tabs, then=DemoAnalyst()))     # writes the bands of the QoE and NAV pages and no item's reason
        provider.backend.scripted = False
        self.assertEqual(product.run_report(s, provider=provider)["status"], "submitted")
        self.assertEqual(s.report.submitted["left_open"], ["BRIDGE_ITEM_WITHOUT_REASON __QoE__", "BRIDGE_ITEM_WITHOUT_REASON __NAV__"])
        delivery = product.export_report(s, str(self.tmp / "gap.pptx"))
        pending = [f for f in delivery["delivery"]["findings"] if f["code"] == "BRIDGE_ITEM_WITHOUT_REASON"]
        self.assertEqual([(f["severity"], f["account"]) for f in pending], [("review", "__QoE__"), ("review", "__NAV__")])
        self.assertIn("Repairs above the normal level", pending[0]["message"])
        self.assertEqual(delivery["status"], "review_required")
        self.assertEqual(sum("to be added" in line for slide in deck_text(delivery["deck"]) for line in slide), 2)


class Reading(OfflineCase):
    """The tests are handed a copy of one reading of their workbook (tests/support.py). That stands for a reading of their own only while the
    same workbook read twice gives the same."""

    def told(self, source) -> dict:
        """Everything of a reading a report is made from."""
        return {"facts": source.snapshot(), "version": source.source_version, "language": source.language, "mappings": source.mappings, "financials": source.financials_by_key,
                "notes": {k: [(n.get("id"), n.get("text")) for n in c.notes] for k, c in source.contracts.items()}, "read_as": source.read_as,
                "frames": {k: (list(df.columns), df.astype(object).where(df.notna(), None).values.tolist()) for k, df in source.dfs.items()}}

    def test_a_workbook_read_twice_reads_the_same_and_a_copy_is_as_good(self):
        path = self.book(other_entity=True)
        first, second = read_afresh(path, entity=ENTITY), read_afresh(path, entity=ENTITY)
        self.assertEqual(self.told(first), self.told(second))
        one, other = SourceSession.load(path, entity=ENTITY), SourceSession.load(path, entity=ENTITY)      # as product.start_report asks for it
        self.assertEqual(self.told(one), self.told(first))
        one.contracts["AR"].facts.clear()                                      # what a test does to its copy
        one.dfs["AR"].attrs.clear()
        self.assertEqual(self.told(other), self.told(first))                   # reaches no other
        self.assertTrue(other.dfs["AR"].attrs)
        self.assertEqual(self.told(SourceSession.load(path, entity=ENTITY)), self.told(first))


class Scope(OfflineCase):
    """What the agent may be shown and may cite, whichever tool it comes through (the review of 054aca1, 2026-12-22): not a row or a column the
    sheet hides, not a range that runs into another entity's block, not a file outside the playbooks. And what it may see that it could not: the
    formula of a cell."""

    entity = ENTITY

    def hidden_book(self) -> str:
        from openpyxl import load_workbook
        path = self.book(bridges=False, other_entity=True)
        book = load_workbook(path)
        ar = book["AR"]
        ar["L5"] = "VISIBLEREMARK a confirmed rent arrangement with the tenant"
        ar["B25"], ar["C25"] = "HIDDENROW a line the sheet does not show", 55555
        ar.row_dimensions[25].hidden = True
        ar["Q5"] = "HIDDENCOLUMN a remark the sheet does not show"
        ar.column_dimensions["Q"].hidden = True
        book["Group deposits"]["D9"] = "SISTERREMARK the sister company's deposits mature in December"
        book.save(path)
        book.close()
        return path

    def test_a_row_the_sheet_hides_is_not_read_found_pinned_or_handed_over(self):
        s = self.session(self.hidden_book(), include_bridges=False)
        self.assertNotIn("HIDDENROW", json.dumps(self.tool(s, "get_account_evidence", account="AR")))
        self.assertEqual(self.tool(s, "search_workbook", query="HIDDENROW")["hits"], [])
        self.assertEqual(self.tool(s, "search_workbook", number=55555, unit="thousand", sheet="AR")["hits"], [])
        read = self.tool(s, "read_cells", sheet="AR", cells="B23:C26")
        self.assertNotIn("HIDDENROW", json.dumps(read))
        self.assertNotIn(25, [row["row"] for row in read.get("rows", [])])
        self.assertIn("row 25", read["hidden"])                                  # the agent is told that something is there and is not read
        self.refused(self.tool(s, "pin_evidence", sheet="AR", cells="B25", what="text"), "HIDDEN_CELLS")
        self.refused(self.tool(s, "pin_evidence", sheet="AR", cells="C25"), "HIDDEN_CELLS")
        self.refused(self.tool(s, "pin_evidence", sheet="AR", cells="B5:B25", what="text"), "HIDDEN_CELLS")      # a range that takes the hidden cell in

    def test_a_column_the_sheet_hides_is_not_read_found_pinned_or_handed_over(self):
        s = self.session(self.hidden_book(), include_bridges=False)
        evidence = self.tool(s, "get_account_evidence", account="AR")
        self.assertNotIn("HIDDENCOLUMN", json.dumps(evidence))
        self.assertEqual(self.tool(s, "search_workbook", query="HIDDENCOLUMN")["hits"], [])
        read = self.tool(s, "read_cells", sheet="AR", cells="L5:Q5")
        self.assertNotIn("HIDDENCOLUMN", json.dumps(read))
        self.assertIn("column Q", read["hidden"])
        self.refused(self.tool(s, "pin_evidence", sheet="AR", cells="Q5", what="text"), "HIDDEN_CELLS")
        # what the sheet shows beside it is read as before: the remark right of the figures is a note of the account, found and citable
        self.assertTrue(any("VISIBLEREMARK" in n["text"] for n in evidence["notes"]))
        self.assertEqual([h["cell"] for h in self.tool(s, "search_workbook", query="VISIBLEREMARK")["hits"]], ["L5"])
        self.assertTrue(self.tool(s, "pin_evidence", sheet="AR", cells="L5", what="text")["ok"])
        self.assertNotIn("hidden", self.tool(s, "read_cells", sheet="AR", cells="B5:L5"))

    def test_the_figures_python_read_for_an_account_are_the_same_with_a_row_and_a_column_hidden(self):
        plain = self.session(self.book(bridges=False, other_entity=True), include_bridges=False)
        hidden = self.session(self.hidden_book(), include_bridges=False)
        for account in ("AR", "Cash", "OP"):
            a, b = (self.tool(s, "get_account_evidence", account=account) for s in (plain, hidden))
            self.assertEqual((a["totals"], a["lines"]), (b["totals"], b["lines"]), account)

    def test_a_range_that_runs_into_another_entitys_block_is_not_evidence(self):
        s = self.session(self.hidden_book(), include_bridges=False)
        self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="D9", what="text"), "OTHER_ENTITY")
        self.assertTrue(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C4")["ok"])
        self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="B4:D9", what="text"), "OTHER_ENTITY")    # begins in this entity's block
        self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C4:C9", total=True), "OTHER_ENTITY")
        self.assertTrue(self.tool(s, "pin_evidence", sheet="Group deposits", cells="B4:C4", what="text")["ok"])           # a range inside its own block

    def test_another_entitys_cells_are_not_read_or_found_and_reading_says_where_they_are(self):
        """They were read and found with a word beside them saying whose they are, until 2026-12-22. A sentence can carry such a figure without a
        ref (a name, a reason in words), so what is no evidence is not handed over; that something is there is said."""
        s = self.session(self.hidden_book(), include_bridges=False)
        read = self.tool(s, "read_cells", sheet="Group deposits", cells="B2:D9")
        self.assertIn("rows 7-9", read["other_entity"])
        self.assertIn("no evidence for this report", read["other_entity"])
        self.assertEqual([row["row"] for row in read["rows"]], [2, 3, 4])
        self.assertNotIn("SISTERREMARK", json.dumps(read))
        found = self.tool(s, "search_workbook", query="SISTERREMARK")
        self.assertEqual(found["hits"], [])
        self.assertIn("book_map", found["note"])                                 # where the agent sees what is left out, and why
        row = next(x for x in self.tool(s, "book_map")["sheets"] if x["sheet"] == "Group deposits")
        self.assertEqual(row["left_out"], f"rows 7-9 of {OTHER_ENTITY}")
        self.assertNotIn("other_entity", self.tool(s, "read_cells", sheet="Group deposits", cells="B2:D4"))
        self.assertNotIn("other_entity", self.tool(s, "read_cells", sheet="AR", cells="B5:L5"))

    # -- what a real databook looks like (2026-12-22, the second run on the company's machine) ---------------------------------------------
    # read_cells failed on every range of a tenancy list and the run ended with nothing written. The entity rule took any text shaped like
    # "A - B" for a title, and compared a title with the plain text beside it. The synthetic book had no such row, so no test saw it.

    def test_a_row_that_holds_a_dashed_text_and_a_plain_one_is_read_searched_and_pinned(self):
        s = self.session(self.book(bridges=False, edits={("Lease schedule", "J6"): "Unit B - Alder Road", ("Lease schedule", "K6"): "let until the summer"}),
                         include_bridges=False)
        read = self.tool(s, "read_cells", sheet="Lease schedule", cells="A1:M20")
        self.assertTrue(read["ok"], read)
        self.assertIn("Unit B - Alder Road", json.dumps(read))
        self.assertNotIn("other_entity", read)
        hits = self.tool(s, "search_workbook", query="Alder Road")["hits"]
        self.assertEqual([(h["cell"], "other_entity" in h) for h in hits], [("J6", False)])
        self.assertTrue(self.tool(s, "pin_evidence", sheet="Lease schedule", cells="K6", what="text")["ok"])

    def test_a_dashed_text_inside_a_table_or_beside_it_is_no_title(self):
        """What names a table's entity is the text over the table. A label, a remark or a period written "A - B" closes nothing below it,
        and one inside another entity's table that names this entity opens nothing either."""
        s = self.session(self.book(bridges=False, other_entity=True, edits={
            ("Lease schedule", "B6"): "Tenant Birch - East Yard", ("Lease schedule", "N5"): "term from January - to December, see the contract file",
            ("Group deposits", "D9"): "transferred from - Harbour Ridge Logistics", ("Group deposits", "B10"): "Interest accrued", ("Group deposits", "C10"): 15.0}),
            include_bridges=False)
        self.assertNotIn("other_entity", self.tool(s, "read_cells", sheet="Lease schedule", cells="B2:N10"))
        self.assertTrue(self.tool(s, "pin_evidence", sheet="Lease schedule", cells="H9", unit="yuan")["ok"])
        self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C10"), "OTHER_ENTITY")

    def test_tables_side_by_side_are_each_whose_their_own_title_says(self):
        s = self.session(self.book(bridges=False, other_entity=True, edits={
            ("Group deposits", "G2"): "Tenant deposits held - Northgate Cold Chain", ("Group deposits", "G3"): "CNY'000", ("Group deposits", "H3"): "2024-09-30",
            ("Group deposits", "G4"): "Deposits held", ("Group deposits", "H4"): 777.0}), include_bridges=False)
        self.assertTrue(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C4")["ok"])
        self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="H4", period="2024-09-30"), "OTHER_ENTITY")
        self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="B4:H4", what="text"), "OTHER_ENTITY")
        self.assertEqual(self.tool(s, "search_workbook", number=777, unit="thousand", sheet="Group deposits")["hits"], [])
        self.assertTrue(self.tool(s, "search_workbook", number=3185, unit="thousand", sheet="Group deposits")["hits"])

    def test_an_entity_name_the_workbook_does_not_use_shuts_nothing_out(self):
        """The person typed the project's name; the tabs are titled for the company. Every table of the book then read as another entity's: what
        the agent found was "not evidence for this report" and every pin was refused. A name no title uses cannot tell tables apart, so the person
        says which of the names are its own. A table titled for a different company is still another's."""
        for typed in ("Project Alder", "Alder"):
            s = self.session(self.book(bridges=False, other_entity=True), entity=typed, own=[ENTITY], include_bridges=False)
            self.assertNotIn("other_entity", self.tool(s, "read_cells", sheet="AR", cells="A1:P20"), typed)
            self.assertTrue(self.tool(s, "pin_evidence", sheet="AR", cells="O14")["ok"], typed)
            self.assertTrue(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C4")["ok"], typed)
            self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C9"), "OTHER_ENTITY")

    def test_whose_table_a_cell_sits_in_by_where_the_title_stands(self):
        """Layouts met in real databooks, each a small grid: own (O) and sister (S) titles, and the rows (1-based) that are the sister's."""
        import pandas as pd
        from fdd_utils.workbook.digest import _digest_sheet
        from fdd_utils.workbook.titles import names_of, read_titles
        O, S, x = "AR - Alder Logistics", "AR - Birch Storage", None

        def theirs(rows, chosen="Alder Logistics", left=0, right=99):
            width = max(len(r) for r in rows)
            frame = pd.DataFrame([list(r) + [None] * (width - len(r)) for r in rows], dtype=object)
            titles = read_titles({"sheets": {"T": _digest_sheet("T", frame, {})}})
            return sorted({r + 1 for r, a, b, _whose in titles["T"].theirs(chosen, names_of(titles)) if left <= b and a <= right})
        table = [["", "2024-09-30"], ["Rent", 5.0], ["Total", 5.0]]
        self.assertEqual(theirs([[O], *table, [], [S], *table]), [6, 7, 8, 9])                      # one under the other, a blank row between
        self.assertEqual(theirs([[O], *table, [S], *table]), [5, 6, 7, 8])                          # and with none
        self.assertEqual(theirs([[O], *table, [], [S], [], *table]), [6, 8, 9, 10])                 # a title that stands apart from its table
        self.assertEqual(theirs([[O], *table, [], [S], *table, [], ["Balances were confirmed by letter"]]), [6, 7, 8, 9, 11])     # a note under it
        self.assertEqual(theirs([[O], *table, [], [S], *[r + [x, x, x, "seen the contract"] for r in table]]), [6, 7, 8, 9])
        self.assertEqual(theirs([[O], *table, [], [S], *[r + [x, x, x, "seen the contract"] for r in table]], left=5), [7, 8, 9])  # remarks beside it
        self.assertEqual(theirs([[O + " (CNY'000)"], *table, [], [S + " (CNY'000)"], *table]), [6, 7, 8, 9])
        beside = [[O, x, x, S], ["", "2024-09-30", x, "", "2024-09-30"], ["Rent", 5.0, x, "Rent", 6.0]]                             # one blank column between
        self.assertEqual((theirs(beside, right=1), theirs(beside, left=3), theirs(beside)), ([], [1, 2, 3], [1, 2, 3]))
        # what is no title: a row label, a column header beside another, a section inside a table, a date after the dash, the blank date of a template
        self.assertEqual(theirs([[O], *table, ["Deposit - Birch Storage", 1.0], ["Other", 2.0]]), [])
        self.assertEqual(theirs([[O], ["Rent - fixed", "Rent - turnover", "Area"], [1.0, 2.0, 3.0]]), [])
        self.assertEqual(theirs([[O], ["", "2024-09-30"], ["Rent - warehouse"], ["Zone A", 5.0], ["Rent - office"], ["Zone B", 6.0]]), [])
        self.assertEqual(theirs([[O], *table, [], ["Ageing - 30 Sep 24"], *table, [], ["Ageing - ZZ ZZZ 20ZZ"], *table]), [])
        # and a sheet that names nobody: nothing on it is told apart
        self.assertEqual(theirs([["AR"], *table, [], ["Ageing"], *table]), [])

    def test_a_tab_that_stops_before_the_statements_do_is_no_balance_of_its_last_date(self):
        """The hand-over of 671045f, F17: a tab with figures for the first year only made a paragraph on that year alone, beside a statement that goes on for two more. The
        later totals are on the Financials; the account's evidence did not hold them and did not say so."""
        empty = {("OR", f"{col}{row}"): None for col in "JK" for row in (5, 6, 7, 8, 10)}
        for edits, last, said in (({}, "6,768", False), (empty, "6,768", True)):
            s = self.session(self.book(f"stops{said}.xlsx", bridges=False, edits=edits), include_bridges=False)
            evidence = self.tool(s, "get_account_evidence", account="OR")
            self.assertEqual([(t["period"], t["value"]) for t in evidence["totals"]], [("2022-12-31", 5255.0), ("2023-12-31", 5242.0), ("2024-09-30", 6768.0)])
            self.assertEqual(any("no figure after 2022-12-31" in issue for issue in evidence.get("issues") or []), said)
            self.assertEqual({p for line in evidence["lines"] for p in line["values"]}, {"2022-12-31"} if said else {"2022-12-31", "2023-12-31", "2024-09-30"})
            self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
            self.assertRegex(s.report.sections["OR"].text(), "CNY6.77 million as at 30 September 2024")
            found = [(f["account"], f["severity"]) for f in product.export_report(s, str(self.tmp / f"stops{said}.pptx"))["delivery"]["findings"] if f["code"] == "TAB_ENDS_EARLIER"]
            self.assertEqual(found, [("OR", "review")] if said else [])

    def test_a_line_without_commentary_is_said_with_how_much_it_is(self):
        """The hand-over of 671045f, F07: "a balance but no schedule tab" was said alike of a few yuan and of an investment property of nine tenths of the assets,
        and neither the summary nor its writer spoke of it."""
        s = self.session(self.book(bridges=False, edits={("IP", "B2"): f"Investment properties - {OTHER_ENTITY}", ("AP", "K7"): 2460.0, ("Financials", "E11"): 150000.0}), entity=ENTITY, include_bridges=False)
        listed = self.tool(s, "list_accounts")
        first = listed["financials_lines_with_no_tab"][0]
        self.assertEqual(first, {"statement": "BS", "line": "Investment properties", "size": "156,990 thousand at 2024-09-30, 91.4% of total assets"})
        self.assertIn("unless the summary of the statement says it", listed["about_the_lines_with_no_tab"])
        payable = next(r for r in listed["accounts"] if r["account"] == "AP")                     # its tab says another total than its line
        self.assertEqual(payable["its_line_on_the_financials"], "1,460 thousand at 2024-09-30, 0.9% of total assets")
        self.assertNotIn("its_line_on_the_financials", next(r for r in listed["accounts"] if r["account"] == "AR"))
        # and the writer can say it in the summary, from the statement's own cell
        pin = self.tool(s, "pin_evidence", sheet="Financials", cells="H11")
        self.assertTrue(pin["ok"], pin)
        wrote = self.tool(s, "write_section", section="summary:BS", paragraphs=[{"text": "Investment properties of {{%s}} were most of the assets." % pin["ref"]}])
        self.assertTrue(wrote["ok"], wrote)
        self.assertEqual([m["code"] for p in s.report.sections["summary:BS"].paragraphs for m in p.marks], [])
        self.assertIn("CNY157.0 million", s.report.sections["summary:BS"].text())
        other = self.tool(s, "write_section", section="summary:BS", paragraphs=[{"text": "The warehouses of {{%s}} were most of the assets." % pin["ref"]}])
        self.assertTrue(other["ok"], other)
        self.assertEqual([m["code"] for p in s.report.sections["summary:BS"].paragraphs for m in p.marks], ["FROM_ANOTHER_SHEET"])       # called otherwise, a person is told
        for cells, why in (("E11", "is not what the report's statement holds"), ("H7", "already facts of each account"), ("G11:H11", "already facts of each account")):
            asked = self.tool(s, "pin_evidence", sheet="Financials", cells=cells)
            self.refused(asked, "FINANCIALS_SHEET")
            self.assertIn(why, asked["error"]["message"])
        said = [f for f in product.export_report(s, str(self.tmp / "size.pptx"))["delivery"]["findings"] if f["code"].startswith("SELECTION_")]
        self.assertIn("(156,990 thousand at 2024-09-30, 91.4% of total assets)", next(f["message"] for f in said if f["code"] == "SELECTION_UNMATCHED_FINANCIALS"))
        self.assertIn("1,460 thousand", next(f["message"] for f in said if f["code"] == "SELECTION_BS_DIFF"))

    def test_an_account_is_not_read_from_a_tab_that_holds_only_the_sister_companys_table(self):
        """On a real databook of three companies one account of the report on the first was read, and would have been written, from the third
        one's schedule: a tab with no table of the chosen entity gave the first table on it. The account is now left without a tab, which the
        agent and the person are told, and a mapping proposed to that tab is not kept."""
        s = self.session(self.book(bridges=False, edits={("AP", "B2"): f"Accounts payable - {OTHER_ENTITY}"}), entity=ENTITY, include_bridges=False)
        self.assertNotIn("AP", s.source.contracts)
        self.assertNotIn("AP", s.report.sections)
        self.assertIn("AR", s.report.sections)
        listed = self.tool(s, "list_accounts")
        self.assertTrue([x for x in listed["financials_lines_with_no_tab"] if "payable" in x["line"].casefold()], listed.get("financials_lines_with_no_tab"))
        self.assertIn("not outside the report", listed["about_the_lines_with_no_tab"])         # 2026-12-23: a real summary said it of the largest asset, which had no tab
        row = next(x for x in self.tool(s, "book_map")["sheets"] if x["sheet"] == "AP")
        self.assertEqual(row["is"], "nothing on it is this report's to read")
        self.assertIn(OTHER_ENTITY, row["left_out"])
        line = next(x["line"] for x in listed["financials_lines_with_no_tab"] if "payable" in x["line"].casefold())
        self.refused(self.tool(s, "propose_mapping", sheet="AP", financials_line=line), "DOES_NOT_TIE")
        self.assertNotIn("AP", s.source.contracts)
        # the same book read for the sister company, or with a name the workbook does not use, keeps the tab
        self.assertIn("AP", self.session(self.book(bridges=False, edits={("AP", "B2"): f"Accounts payable - {OTHER_ENTITY}"}), entity=OTHER_ENTITY, include_bridges=False).source.contracts)

    def test_a_table_beside_the_account_that_is_the_sister_companys_is_not_its_support(self):
        """Companies of one group share a word of their names, and the check of a supporting table's title took one shared word for the same
        company: on a real databook of three, two of them had the others' schedules filed as facts of their accounts."""
        sister = "Harbour Point Storage"
        s = self.session(self.book(bridges=False, edits={("AR", "N12"): f"Third-party receivables by tenant - {sister}"}), include_bridges=False)
        evidence = json.dumps(self.tool(s, "get_account_evidence", account="AR", lines=60))
        self.assertIn("Within 90 days", evidence)                                # the table over it, titled for nobody, is the account's
        self.assertNotIn("Tenant Cedar", evidence)
        self.assertNotIn("Rent in dispute", evidence)
        self.refused(self.tool(s, "pin_evidence", sheet="AR", cells="O14"), "OTHER_ENTITY")
        self.assertFalse([f for f in s.source.contracts["AR"].facts if sister in str(f.get("table_title"))])

    def test_the_name_a_person_types_is_read_as_the_workbooks_own(self):
        from fdd_utils.workbook.titles import name_meant
        names = ["Alder Bay Logistics", "Birch Bay Logistics", "港湾物流 Harbour Logistics"]
        for typed, meant in {"Alder Bay Logistics": names[0], "alder bay": names[0], "Alder Bay Logistics Co., Ltd.": names[0], "Alder Storage": "", "港湾": names[2],
                             "港湾物流": names[2], "Harbour Logistics": names[2], "Bay Logistics": "", "Project Cedar": "", "Logistics": "", "": ""}.items():
            self.assertEqual(name_meant(typed, names), meant, typed)
        # what was typed stays what the report is called; the workbook is read under the name it uses
        s = self.session(self.book(bridges=False, other_entity=True), entity="Harbour Ridge", include_bridges=False)
        self.assertEqual((s.source.entity_name, s.source.read_as), ("Harbour Ridge", ENTITY))
        self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C9"), "OTHER_ENTITY")
        # and the agent is told the workbook's name for it: it meets that name on every table, and was told only of the other one
        self.assertIn(f"Entity: Harbour Ridge (only this entity's figures are evidence; tables titled for {ENTITY} are its own)", task_text(s))
        self.assertIn(f"Entity: {ENTITY} (only this entity's figures are evidence)", task_text(self.session(self.book(bridges=False), entity=ENTITY, include_bridges=False)))

    def test_half_of_a_two_language_name_is_that_entity(self):
        """The page offers each half of a name written in two languages, and fills in the one in the report's language."""
        from fdd_utils.workbook.titles import same_entity
        titles = {"港湾物流 Harbour Logistics", "北门冷链 Northgate Cold Chain"}
        for chosen in ("港湾物流", "Harbour Logistics", "港湾物流 Harbour Logistics", " harbour  logistics "):
            self.assertEqual({t for t in titles if same_entity(t, chosen)}, {"港湾物流 Harbour Logistics"}, chosen)
        self.assertEqual({t for t in titles if same_entity(t, "Harbour")}, set())

    def test_a_playbook_is_one_of_the_listed_ones_and_nothing_else_on_the_machine(self):
        s = self.session(self.book(bridges=False), include_bridges=False)
        listed = self.tool(s, "read_playbook")
        self.assertTrue(listed["ok"])
        outside = self.tmp / "private-notes.md"
        outside.write_text("OUTSIDE-THE-PLAYBOOKS", encoding="utf-8")
        from fdd_utils.tools import finish
        beside = self.tmp / "playbooks"                                      # on Windows the temporary folder can be on another drive, and no path climbs from one to the other
        shutil.copytree(finish.PLAYBOOKS, beside)
        moved = mock.patch.object(finish, "PLAYBOOKS", beside)
        moved.start()
        self.addCleanup(moved.stop)
        for name in (str(outside.with_suffix("")), str(outside), os.path.relpath(outside.with_suffix(""), finish.PLAYBOOKS), "../../README", "house_style/../../../README"):
            result = self.tool(s, "read_playbook", name=name)
            self.refused(result, "UNKNOWN_PLAYBOOK")
            self.assertNotIn("OUTSIDE-THE-PLAYBOOKS", json.dumps(result))
        self.assertIn("handle", self.tool(s, "read_playbook", name="house_style")["text"])
        self.assertTrue(self.tool(s, "read_playbook", name="account:AR")["ok"])

    def test_a_cells_formula_is_read_when_asked_for_with_the_value_the_workbook_stored(self):
        s = self.session(self.book())
        plain = self.tool(s, "read_cells", sheet="QoE", cells="B4:D4")
        self.assertNotIn("formulas", plain)
        asked = self.tool(s, "read_cells", sheet="QoE", cells="B4:D7", formulas=True)
        self.assertRegex(asked["formulas"]["D4"], r"^=Financials![A-Z]+\d+$")
        self.assertEqual(asked["formulas"]["D7"], "=SUM(D4:D6)")
        row = next(r for r in asked["rows"] if r["row"] == 4)
        self.assertIsInstance(row["cells"]["D4"], float)                         # the amount is still the value the workbook stored
        self.assertNotIn("B4", asked["formulas"])                                # a typed cell has no formula

    def test_a_formula_the_workbook_stored_no_value_for_is_said_to_have_none(self):
        from openpyxl import load_workbook
        path = self.book()
        book = load_workbook(path)                                               # saved again by a library that calculates nothing: the values are gone
        book.save(path)
        book.close()
        s = self.session(path, include_bridges=False)
        asked = self.tool(s, "read_cells", sheet="QoE", cells="D4:D7", formulas=True)
        self.assertEqual(asked["formulas"]["D7"], "=SUM(D4:D6)")
        self.assertIn("D7", asked["no_stored_value"])
        self.assertIn("not an amount", asked["formulas_note"])

    def test_a_formula_on_a_hidden_row_is_not_read_either(self):
        from openpyxl import load_workbook
        path = self.book(bridges=False)
        book = load_workbook(path)
        book["AR"]["C25"] = "=SUM(C5:C6)"
        book["AR"].row_dimensions[25].hidden = True
        book.save(path)
        book.close()
        s = self.session(path, include_bridges=False)
        self.assertNotIn("C25", json.dumps(self.tool(s, "read_cells", sheet="AR", cells="B23:C26", formulas=True).get("formulas", {})))


if __name__ == "__main__":
    unittest.main()
