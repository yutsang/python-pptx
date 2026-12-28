"""D. The page a person uses and the deck it gives.

The page is driven with Streamlit's own test harness (AppTest), through fdd_app.py as it ships: upload, entity and sheet, model, language,
the NAV and QoE tick, Process Data, the steps of the review, a remark, a rewrite of one section, the deck. FDD_AGENTIC_SYNC=1 makes the run
happen inside the click, so a test sees the page after it. The deck is opened with python-pptx and with the product's own inspector.

What these cannot show: where real PowerPoint breaks the lines, and the company's own template. Both need the company's machine."""
from __future__ import annotations

import html
import json
import os
import re
import time
import unittest
from pathlib import Path
from unittest import mock

from tests import analysts as A
from tests.support import BLUE, ORANGE, RED, ROOT, OfflineCase, Script, call, deck_tables, deck_text, rewrite, run_colours, say

from fdd_utils import offline, product
from fdd_utils.demo.databook import ENTITY, OTHER_ENTITY
from fdd_utils.report.render import deck_names
from fdd_utils.runtime.budget import Budget
from fdd_utils.runtime.scripted import DemoAnalyst

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class PageCase(OfflineCase):
    def setUp(self) -> None:
        super().setUp()
        os.environ["FDD_AGENTIC_SYNC"] = "1"

    def page(self, report: str = ""):
        """The page as it opens; with `report`, from an address that carries that key."""
        from streamlit.testing.v1 import AppTest
        at = AppTest.from_file(str(ROOT / "fdd_app.py"), default_timeout=300)
        if report:
            at.query_params["report"] = report
        return self.draw(at)

    def draw(self, at):
        at.run()
        self.assertFalse(at.exception, [str(e.value)[:600] for e in at.exception])
        return at

    @staticmethod
    def model_box(at):
        return next(s for s in at.selectbox if s.label == "LLM")

    def choose(self, at, section: str):
        """A section of the step in front, chosen as a person does."""
        at.radio(key="ws_pick").set_value(section)
        return self.draw(at)

    def press(self, at, key: str):
        at.button(key=key).click()
        return self.draw(at)

    @staticmethod
    def said(at, kind: str) -> str:
        """Everything the page says in one kind of box (error, warning, caption, markdown). Markdown is read without its tags
        and without the page's style sheet."""
        texts = [str(e.value) for e in getattr(at, kind)]
        return " | ".join(html.unescape(re.sub(r"<[^>]+>", " ", t)) for t in texts if not t.startswith("<style>"))

    @staticmethod
    def drawn(at) -> str:
        """The page's own HTML, as it is sent to the browser."""
        return "\n".join(str(e.value) for e in at.markdown if not str(e.value).startswith("<style>"))

    @staticmethod
    def keys(at) -> list:
        return [str(b.key) for b in at.button if b.key]

    @staticmethod
    def state(at, name: str):
        return at.session_state[name] if name in at.session_state else None                     # an older harness' state has no .get

    @staticmethod
    def address(at) -> str:
        key = at.query_params.get("report") or ""
        return str(key[0] if isinstance(key, list) else key)

    def step(self, at, name: str):
        next(r for r in at.radio if r.label == "Step").set_value(name)
        return self.draw(at)

    def written_report(self, **options):
        """A report the demo analyst wrote, saved in this test's data folder."""
        session = self.session(**options)
        self.assertEqual(self.run_agent(session, DemoAnalyst())["status"], "submitted")
        return session

    def uploaded(self, at, path: str, name: str = ""):
        """`path` put in place as an upload puts it (the harness of an older Streamlit cannot upload a file)."""
        at.session_state["temp_path"], at.session_state["uploaded_filename"] = str(path), name or os.path.basename(str(path))
        return self.draw(at)

    def opened(self, session):
        """The page of a saved report, opened from its own address."""
        at = self.page(product.page_key(session))
        self.assertEqual(at.session_state["report"].id, session.id)
        return at


class Page(PageCase):
    def test_an_uploaded_databook_becomes_a_report_and_a_deck(self):
        at = self.page()
        self.assertIn("Upload a databook.", self.said(at, "markdown"))
        self.assertEqual(len(at.selectbox), 0)                                                 # nothing else is asked before there is a file
        models = self.model_box(self.uploaded(self.page(), self.book()))
        self.assertIn(product.OFFLINE_DEMO_LABEL, list(models.options))
        self.assertEqual(models.value, product.OFFLINE_DEMO)                                   # no provider is configured here: a new report starts on the offline analyst
        self.assertTrue(all("not configured" in label for label in models.options if label != product.OFFLINE_DEMO_LABEL))
        if not hasattr(at, "file_uploader"):
            self.skipTest("this Streamlit's test harness cannot upload a file")
        data = Path(self.book("Harbour Ridge databook.xlsx")).read_bytes()
        at.file_uploader(key="file_uploader").set_value(("Harbour Ridge databook.xlsx", data, XLSX))
        self.draw(at)
        self.assertEqual(at.selectbox(key="sheet_select").value, "Financials")
        self.assertEqual(at.text_input(key="entity_text_input").value, "Harbour Ridge Logistics")
        self.assertEqual(next(r for r in at.radio if r.label == "Report language").value, "Eng")
        self.assertTrue(next(c for c in at.checkbox if c.label == "inc NAV&QoE").value)
        self.assertIn("The offline scripted analyst writes it: no model is called.", self.said(at, "caption"))
        self.press(at, "process_data_main")
        session = at.session_state["report"]
        self.assertEqual(session.outcome["status"], "submitted")
        self.assertTrue(all(s.dealt_with() for s in session.report.sections.values()))
        self.assertTrue(any(s.kind == "bridge" for s in session.report.sections.values()))
        self.assertEqual(self.address(at), product.page_key(session))                           # the address finds this report again, and no other
        deck = at.session_state["deck"]
        self.assertEqual((deck["status"], deck.get("error")), ("review_required", None))
        self.assertEqual(deck["name"], "Harbour Ridge databook_REVIEW.pptx")                     # the name a person knows, without the marks of the folder it is kept in
        self.assertEqual(deck["data"][:2], b"PK")
        self.assertEqual(at.download_button(key="ws_bar_download").label if hasattr(at, "download_button") else "Download", "Download")
        self.assertEqual(list(next(r for r in at.radio if r.label == "Step").options), ["Financials", "Supporting", "Comments", "NAV & QoE", "Review", "Run log"])
        self.assertNotIn("process_data_main", self.keys(at))                                   # the form is gone: one thing on the page at a time
        seen = {step: self.said(self.step(at, step), "markdown") for step in ("1", "2", "3", "5", "6", "7")}
        self.assertIn("4,490,000", seen["1"])                                                  # the figures of the Financials, with separators
        self.assertIn("(18,777,000)", seen["1"])                                               # and a negative in brackets, as the deck prints it
        self.assertIn("4,490,000", self.said(self.choose(self.step(at, "2"), "Cash"), "markdown"))
        self.assertIn("Cash at bank", self.said(at, "markdown"))
        self.assertIn("Illustratively adjusted EBITDA", seen["5"])
        self.assertIn(str(session.report.submitted["note"]), seen["6"])                         # the LLM's own words at hand-over, before the points for a person
        self.assertIn("The LLM handed the report over.", seen["7"])
        self.assertIn("Checked the text of", seen["7"])

    def test_the_demo_databook_without_the_nav_and_qoe_pages(self):
        at = self.page()
        self.assertEqual([b.key for b in at.button if "demo" in str(b.key) or "demo" in str(b.label).lower()], [])   # the page offers no made-up databook
        self.uploaded(at, self.book())
        next(c for c in at.checkbox if c.label == "inc NAV&QoE").uncheck()
        self.draw(at)
        self.press(at, "process_data_main")
        session = at.session_state["report"]
        self.assertEqual(session.outcome["status"], "submitted")
        self.assertFalse(any(s.kind == "bridge" for s in session.report.sections.values()))
        self.assertEqual(list(next(r for r in at.radio if r.label == "Step").options), ["Financials", "Supporting", "Comments", "Review", "Run log"])
        from pptx import Presentation
        import io
        self.assertEqual(len(Presentation(io.BytesIO(at.session_state["deck"]["data"])).slides), 2)

    def test_there_is_one_column_and_a_section_is_chosen_over_the_text(self):
        """2026-12-22, the owner after the third run: the left column was of no use. It held the LLM, New report and the sections."""
        session = self.written_report()
        at = self.opened(session)
        self.assertEqual(len(at.sidebar), 0)
        names = list(at.radio(key="ws_pick").options)
        self.assertEqual(len(names), sum(1 for s in session.report.sections.values() if s.kind != "bridge"))
        self.assertIn("Cash at bank", names[1])
        self.choose(at, "Cost")
        self.assertIn(self.text(session, "Cost").split(".")[0], self.said(at, "markdown"))
        self.step(at, "2")
        self.assertEqual(at.radio(key="ws_pick").value, "Cost")                                 # the same account in another step
        self.assertNotIn("summary:BS", [str(o) for o in at.radio(key="ws_pick").options])
        marks = {f["section"] for f in self.tool(session, "check_report")["findings"] if f["severity"] == "review" and f.get("section")}
        dots = {name for name in names if name.startswith(":orange[●]")}
        self.assertEqual(len(dots), len([k for k in marks if session.report.sections[k].kind != "bridge"]))

    def test_a_paragraph_with_the_same_mark_on_several_figures_is_shown_and_accepted(self):
        """2026-12-23, the first two reports a real model finished: a breakdown that does not add up marks each of its figures, the page drew a button for
        each under one key, and Streamlit refused the page. No synthetic report had two marks of a kind on one paragraph."""
        session = self.session(self.book(edits={("AR", "K6"): -1160}))
        evidence = self.tool(session, "get_account_evidence", account="AR")
        gross, provision = (A.line_at(evidence, name)["ref"] for name in ("Third-party receivables", "Provision for bad and doubtful debts"))
        text = "It comprised {{%s|name}} of {{%s}} and {{%s|name}} of {{%s}}." % (gross, gross, provision, provision)
        self.assertTrue(self.tool(session, "write_section", section="AR", paragraphs=[{"text": text}])["ok"])
        session.save()
        marked = lambda s: [m for m in s.report.sections["AR"].paragraphs[0].marks if m["code"] == "DETAIL_NOT_TIED"]
        self.assertEqual(len(marked(session)), 2)
        at = self.choose(self.opened(session), "AR")
        (button,) = [b for b in at.button if str(b.key or "").startswith("accept_AR")]
        self.assertIn("(2 figures)", button.label)
        self.press(at, button.key)
        self.assertEqual([bool(m.get("accepted")) for m in marked(at.session_state["report"])], [True, True])
        self.assertEqual([k for k in self.keys(at) if k.startswith("accept_AR")], [])

    def test_a_page_shows_what_another_window_did_and_says_when_it_cannot_change_the_report(self):
        session = self.session()
        self.assertEqual(self.run_agent(session, DemoAnalyst())["status"], "submitted")
        at = self.choose(self.opened(session), "AR")
        elsewhere = product.open_report(session.folder)
        product.add_remark(elsewhere, "AR", "Ask for the ageing of this one.", by="reviewer")
        self.draw(at)
        self.assertIn("Ask for the ageing of this one.", self.said(at, "markdown"))
        elsewhere.hold()                                                     # a run goes on in another program
        try:
            at.text_area(key="remark_AR").set_value("One more from here.")
            self.press(at, "keep_AR")
            self.assertIn("worked on in another window", self.said(at, "warning"))
        finally:
            elsewhere.release()
        self.press(at, "keep_AR")
        self.assertEqual(self.said(at, "warning"), "")
        self.assertEqual([r["text"] for r in product.open_report(session.folder).report.sections["AR"].remarks], ["Ask for the ageing of this one.", "One more from here."])

    def test_the_page_shows_what_the_databook_says_of_an_item_beside_what_the_llm_wrote(self):
        session = self.session(self.book(edits={("NAV", "E6"): "Overdue rent the tenant will not pay, per management"}))
        item = next(r["item"] for r in self.tool(session, "get_account_evidence", account="NAV")["page_items"] if r["item"].startswith("Provision"))
        self.assertTrue(self.tool(session, "write_section", section="NAV", paragraphs=[
            {"text": "The net assets are shown after one adjustment.", "role": "band"},
            {"text": "The deposit held covers part of it.", "role": "item", "item": item, "reason": {"status": "inference"}}])["ok"])
        session.save()
        at = self.opened(session)
        self.step(at, "5")
        said = self.said(self.choose(at, "__NAV__"), "markdown")
        self.assertRegex(said, r"CODE\s+Overdue rent the tenant will not pay, per management\s+LLM\s+The deposit held covers part of it\.")
        self.assertIn("Shareholder loan and accrued interest", said)                            # an item nobody explained is shown, and said to be so
        self.assertIn('The deck prints "to be added"', said)

    def test_a_report_is_opened_again_from_its_address_and_exported_with_no_model(self):
        session = self.written_report()
        runs, trace = len(session.runs), len(session.trace)
        at = self.opened(session)
        opened = at.session_state["report"]
        self.assertIsNone(self.state(at, "deck"))                                              # none was made of it yet
        self.press(at, "make_deck")
        made = at.session_state["deck"]
        self.assertEqual(made["status"], "review_required")
        self.assertEqual((len(opened.runs), len(opened.trace)), (runs, trace))                 # nothing was written and no model was asked
        self.assertEqual(offline.attempts(), 0)
        again = self.opened(session)                                                           # a day later, or the server started again: the deck is there to download
        kept = again.session_state["deck"]
        self.assertEqual((kept["data"], kept["name"], kept["status"], kept["revision"]), (made["data"], made["name"], made["status"], made["revision"]))
        self.press(self.choose(again, "Cash"), "typed_Cash")                                 # an empty box replaces nothing
        self.assertIn("Type the text in the box first.", self.said(again, "warning"))
        product.type_paragraph(again.session_state["report"], "Cash", "Cash was held in two accounts.", by="reviewer")
        self.assertIsNone(self.state(self.opened(session), "deck"))                            # the report moved on since that deck: it is not shown as the report's

    def test_the_page_shows_no_report_but_its_own(self):
        """2026-12-22, the owner: no saved reports on the page, nobody may come upon another person's report. Until then the page listed every
        session of the machine by workbook and entity, and opened the one that was picked."""
        mine, theirs = self.written_report(), self.session(self.book("Second book.xlsx", other_entity=True), entity="Harbour Ridge Logistics")
        for address in ("", "not-a-key", theirs.id, "../" + theirs.id):
            at = self.page(address)
            self.assertIsNone(self.state(at, "report"), address)
            self.assertIn("New report", self.said(at, "markdown"))
            self.assertEqual(self.address(at), "", address)                                     # an address that is nobody's is not kept
            everything = self.drawn(at) + " ".join(str(o) for box in at.selectbox for o in box.options) + self.said(at, "caption")
            for name in (mine.id, theirs.id, "databook.xlsx", "Second book", "Harbour Ridge"):
                self.assertNotIn(name, everything)
        at = self.opened(mine)
        self.assertNotIn("Second book", self.drawn(at))
        self.assertNotEqual(product.page_key(mine), product.page_key(theirs))
        self.assertGreater(len(product.page_key(mine)), 20)                                    # long enough that nobody arrives at it by trying
        self.press(at, "new_report")
        self.assertIsNone(self.state(at, "report"))
        self.assertEqual(self.address(at), "")

    def test_a_remark_a_flag_and_a_rewrite_of_one_section(self):
        session = self.written_report()
        at = self.opened(session)
        opened = at.session_state["report"]
        before = self.snapshot(opened)
        self.choose(at, "AR")
        at.text_area(key="remark_AR").set_value("Management says the provision covers the two tenants in dispute.")
        at.checkbox(key="flag_AR").check()
        self.draw(at)
        self.press(at, "rewrite_AR")
        after = self.snapshot(opened)
        self.assertEqual([r["text"] for r in opened.report.sections["AR"].remarks], ["Management says the provision covers the two tenants in dispute."])
        self.assertTrue(opened.report.sections["AR"].remarks[0]["flag"])
        last = opened.runs[-1]
        self.assertEqual((len(opened.runs), last["status"]), (2, "submitted"))
        written = {row["args"]["section"] for row in opened.trace[len(session.trace):] if row["tool"] in ("write_section", "edit_paragraph", "leave_section")}
        self.assertEqual(written, {"AR", "summary:BS"})
        untouched = [key for key in before if key not in ("AR", "summary:BS")]
        self.assertEqual({key: before[key] for key in untouched}, {key: after[key] for key in untouched})
        self.assertGreater(after["AR"]["paragraphs"][0][2], before["AR"]["paragraphs"][0][2])       # the paragraph's revision moved on
        deck = at.session_state["deck"]
        self.assertIn("PERSON_FLAG", [f["code"] for f in deck["delivery"]["findings"]])
        self.assertIn("Rewrite Accounts receivable, Balance sheet summary", self.said(self.step(at, "7"), "markdown"))      # the record says what was asked, and by whom
        self.assertIn("Management says the provision covers the two tenants in dispute.", self.said(at, "markdown"))

    def test_text_a_person_types_is_kept_and_marked_when_its_figure_is_not_in_the_evidence(self):
        session = self.written_report()
        at = self.opened(session)
        opened = at.session_state["report"]
        self.choose(at, "Cash")
        at.text_area(key="remark_Cash").set_value("Cash included CNY2.00 million held in escrow for the retention.")
        self.draw(at)
        self.press(at, "typed_Cash")
        typed = [p for p in opened.report.sections["Cash"].paragraphs if p.by == "person"]
        self.assertEqual([p.rendered for p in typed], ["Cash included CNY2.00 million held in escrow for the retention."])
        self.assertEqual([m["code"] for m in typed[0].marks if m["severity"] == "review"], ["UNTRACED_FIGURE"])
        self.assertIn('class="fa-mark orange"', self.drawn(at))                                  # marked on the page as in the deck
        self.assertIn('<span class="fa-tag fa-you">YOU</span> wrote the text', self.drawn(at))   # and said to be the person's, not the LLM's
        self.press(at, "make_deck")
        deck = at.session_state["deck"]
        path = self.tmp / "typed.pptx"
        path.write_bytes(deck["data"])
        self.assertEqual([c["rgb"] for c in run_colours(str(path)) if "escrow" in c["text"]], [ORANGE])

    def test_a_run_that_stopped_is_said_so_and_goes_on_from_the_page(self):
        session = self.session()
        stopped = self.run_agent(session, DemoAnalyst(), budget=Budget(model_calls=6))
        self.assertEqual(stopped["status"], "budget")
        at = self.opened(session)
        done = sum(1 for s in session.report.sections.values() if s.dealt_with())
        self.assertLess(done, len(session.report.sections))
        self.assertIn(f"The run used up its budget before the report was handed over. {done} of {len(session.report.sections)} sections are done.", self.said(at, "warning"))
        self.press(at, "continue_run")
        opened = at.session_state["report"]
        self.assertEqual(opened.outcome["status"], "submitted")
        self.assertEqual([r["status"] for r in opened.runs], ["budget", "submitted"])
        self.assertEqual(self.said(at, "warning"), "")
        self.assertNotIn("continue_run", self.keys(at))

    def test_a_workbook_that_cannot_be_read_brings_the_form_back_and_says_why(self):
        at = self.uploaded(self.page(), self.book())
        real = product.start_report
        product.start_report = lambda *a, **k: (_ for _ in ()).throw(ValueError("the sheet has no dates"))
        self.addCleanup(setattr, product, "start_report", real)
        self.press(at, "process_data_main")
        self.assertIn("The workbook could not be read: ValueError: the sheet has no dates", self.said(at, "error"))
        self.assertIn("process_data_main", self.keys(at))                                      # and the file is still there to try again with
        self.assertEqual(self.entity_box(at), "Harbour Ridge Logistics")
        product.start_report = real
        self.press(at, "process_data_main")
        self.assertEqual(at.session_state["report"].outcome["status"], "submitted")
        self.assertEqual(self.said(at, "error"), "")

    def entity_box(self, at) -> str:
        return str(next(t for t in at.text_input if t.key == "entity_text_input").value or "")

    def test_the_entity_is_filled_in_from_the_workbook_or_from_the_files_name(self):
        """2026-12-22, the owner on the first run: the entity name was no longer found by itself. With one entity in the workbook the box was
        filled; with none, or with several, it was left empty, and the name the first product read off the file was not offered."""
        at = self.uploaded(self.page(), self.book())                                            # one entity in the workbook
        self.assertEqual((self.entity_box(at), self.question(at)), (ENTITY, None))
        next(t for t in at.text_input if t.key == "entity_text_input").set_value("Alder")
        self.assertIn(f"The tables of the workbook are titled for {ENTITY}. They are read as this report's", self.said(self.draw(at), "caption"))
        self.assertIsNone(self.question(at))
        from openpyxl import Workbook
        plain = self.tmp / "plain.xlsx"
        book = Workbook()
        book.active.title = "Financials"
        book.active["A1"], book.active["B1"] = "Cash", 100
        book.save(plain)
        at = self.uploaded(self.page(), str(plain), "Project Birch-databook_confidential.xlsx")
        self.assertEqual(self.entity_box(at), "Birch")                                          # nothing in the workbook: the name read off the file
        next(t for t in at.text_input if t.key == "entity_text_input").set_value("Typed by hand")
        self.draw(at)
        self.assertEqual(at.session_state["entity_name"], "Typed by hand")                      # what a person types stays
        self.draw(at)
        self.assertEqual(self.entity_box(at), "Typed by hand")

    @staticmethod
    def question(at):
        """The page's question whose the tables are, None while it is not asked."""
        return next((m for m in at.multiselect if m.key == "own_names"), None)

    def test_whose_the_tables_are_is_asked_and_nothing_is_read_before_it_is_answered(self):
        """The review of e862eaa: with two names in the workbook the page put the first of the alphabet in the box and passed it on as if a person had
        chosen it. Pressing Process at once wrote the other company's one account up as the report."""
        book = self.book("two.xlsx", bridges=False, edits={("OP", "B2"): "Other payables - AAA Other Holdings", ("OP", "L5"): "SISTERREMARK"})
        at = self.uploaded(self.page(), book, "Project Alder_databook_final.xlsx")
        asked = self.question(at)
        self.assertEqual((list(asked.options), list(asked.value)), ([f"{ENTITY} (10 tables)", "AAA Other Holdings (OP)", "None of these"], []))        # nothing is chosen for the person
        self.assertFalse(getattr(asked.proto, "select_all", 0))                                 # a newer Streamlit offers it by itself: one click, and every company's tables are the report's
        self.assertEqual(self.entity_box(at), ENTITY)                                           # the suggestion stands in the box, and is no answer
        self.assertIn(f"point to {ENTITY}.", self.said(at, "caption"))
        self.press(at, "process_data_main")
        self.assertIn("Please say which of the names found are this report's company.", self.said(at, "warning"))
        self.assertNotIn("report", at.session_state)
        self.question(at).set_value(["AAA Other Holdings"])                                     # a name on one tab can be a bank's: its table is the report's, and the box is not named after it
        self.assertEqual(self.entity_box(self.draw(at)), "Alder")
        self.question(at).set_value([ENTITY])
        self.assertEqual(self.entity_box(self.draw(at)), ENTITY)
        self.press(at, "process_data_main")
        source = at.session_state["report"].source
        self.assertEqual((source.entity_name, source.read_as, source.load_params["own"], "OP" in source.contracts), (ENTITY, ENTITY, [ENTITY], False))
        self.assertNotIn("SISTERREMARK", json.dumps(at.session_state["report"].conversation, ensure_ascii=False))

    def test_a_name_typed_in_full_answers_it_and_the_sheet_follows_the_company(self):
        """Three things of the page hang together: the name in the box, the question, and the Financials sheet, which is the company's own until a person picks one."""
        from openpyxl import load_workbook
        path = self.book("two.xlsx", bridges=False, edits={("OP", "B2"): f"Other payables - {OTHER_ENTITY}", ("Financials", "B1"): f"Balance sheet - {ENTITY}"})
        book = load_workbook(path)
        sister = book.copy_worksheet(book["Financials"])
        sister.title, sister["B1"] = "Statements (Financials)", f"Balance sheet - {OTHER_ENTITY}"
        book.save(path)
        book.close()
        at = self.uploaded(self.page(), path)
        self.assertEqual(at.selectbox(key="sheet_select").value, "Financials")                   # the suggested company's
        box = next(t for t in at.text_input if t.key == "entity_text_input")
        box.set_value(OTHER_ENTITY)
        self.draw(at)
        self.assertEqual((self.question(at), at.selectbox(key="sheet_select").value), (None, "Statements (Financials)"))
        next(t for t in at.text_input if t.key == "entity_text_input").set_value("Alder")        # none of the names: it is asked again, and None of these is an answer
        self.draw(at)
        self.assertEqual(list(self.question(at).value), [])
        self.question(at).set_value([""])
        at.selectbox(key="sheet_select").set_value("Statements (Financials)")
        self.draw(at)
        self.assertEqual((self.entity_box(at), at.selectbox(key="sheet_select").value), ("Alder", "Statements (Financials)"))               # what a person chose stays
        self.press(at, "process_data_main")
        self.assertNotIn("report", at.session_state)
        self.assertIn(f"the Financials sheet 'Statements (Financials)' is {OTHER_ENTITY}'s, and the report is on Alder", self.said(at, "error"))

    def test_a_date_after_a_dash_is_not_offered_as_the_entity(self):
        """2026-12-22: three of five real databooks have a title that ends in a date where others have the entity ("Balance sheet - 30 September
        2024"). A date sorts before a name, so once the box was filled in by itself (above) it was filled with the date."""
        for when in ("30 September 2024", "30 Sep 2024", "2024-09-30", "ZZ ZZZ 20ZZ"):
            book = self.book("dated.xlsx", edits={("Financials", "B1"): f"Balance sheet - {when}"})
            self.assertEqual(product.open_workbook(book)["entities"], ["Harbour Ridge Logistics"], when)
        at = self.uploaded(self.page(), book, "databook.xlsx")
        self.assertEqual(self.entity_box(at), "Harbour Ridge Logistics")
        self.assertIsNone(self.question(at))                                                     # one name: nothing to choose from

    def test_a_servers_usage_and_logs_are_for_the_one_who_has_the_code_of_the_day(self):
        """The first product had this for a server its owner can rarely reach; the page of 2.0 had lost it, and its built-in secret stood in a public source."""
        import io
        import zipfile
        from fdd_utils import usage_ledger
        kept = self.session()
        self.assertTrue(product.page_key(kept))

        def shown(code):
            sent = mock.Mock(size=len(code) + 1, getvalue=lambda: (code + "\n").encode())
            sent.name = "code.txt"
            with mock.patch("streamlit.file_uploader", return_value=sent):
                at = self.page()
                return [b.proto.label for b in at.get("download_button")], self.said(at, "error")

        today = usage_ledger.admin_code("")
        self.assertEqual(shown(today)[0], [])                                                  # no secret in config.yml: no code opens anything
        self.assertEqual(usage_ledger.admin_secret({"local": {"api_key": "not-needed"}, "dashscope": {"api_key": ""}, "agent": None}), "")
        key = {"dashscope": {"api_key": "a-made-up-key-of-the-test"}, "local": {"api_key": "not-needed"}}
        self.assertEqual(usage_ledger.admin_secret(key), "a-made-up-key-of-the-test")          # nothing to set up: a server is given the same config.yml
        self.assertEqual(usage_ledger.admin_secret(dict(key, admin={"unlock_secret": "a-word-of-ours"})), "a-word-of-ours")
        for code in (today, usage_ledger.admin_code("fdd-usage-ledger")):
            self.assertIsNone(product.owners_files(code))
        config = self.tmp / "config.yml"
        config.write_text("admin:\n  unlock_secret: a-word-of-ours\n", encoding="utf-8")
        with mock.patch.dict(os.environ, {"FDD_AGENTIC_CONFIG": str(config)}):
            self.assertEqual(shown("0000000000")[0], [])
            self.assertIn("Please upload an Excel workbook", shown("0000000000")[1])
            self.assertEqual(shown(usage_ledger.admin_code("a-word-of-ours"))[0], ["Usage (.xlsx)", "Logs (.zip)"])
            files = product.owners_files(usage_ledger.admin_code("a-word-of-ours"))
        names = zipfile.ZipFile(io.BytesIO(files["logs"])).namelist()
        self.assertIn(f"sessions/{kept.id}/session.json", names)
        self.assertFalse([n for n in names if n.endswith((".xlsx", ".pptx", "page_key"))], names)

    def test_what_is_not_a_databook_is_refused_on_the_page(self):
        at = self.page()
        self.press(at, "process_data_main")
        self.assertIn("Please upload a databook first.", self.said(at, "error"))
        if not hasattr(at, "file_uploader"):
            self.skipTest("this Streamlit's test harness cannot upload a file")
        at.file_uploader(key="file_uploader").set_value(("notes.txt", b"not a workbook", "text/plain"))
        self.draw(at)
        self.assertIn("Please upload an Excel workbook", self.said(at, "error"))
        at.file_uploader(key="file_uploader").set_value(("broken.xlsx", b"this is not a zip archive", XLSX))
        self.draw(at)
        self.assertIn("could not be read as a workbook", self.said(at, "error"))
        # what the page showed is written down, to be read back with `python -m fdd_utils review` after the page has moved on
        self.assertEqual([row["where"] for row in product.page_errors()], ["reading the workbook's sheets"])
        self.press(at, "process_data_main")
        self.assertNotIn("report", at.session_state)


class WhileItRuns(PageCase):
    """2026-12-22, the owner after the second run on the company's machine: the page has to show the steps so that one can scroll back through
    them, how far the work is, and whether each step is the LLM's or the code's. What it showed was the last ten calls as fixed-width text, with
    the Process Data button still under it."""

    def held(self, turns: int, policy=None, choose: str = "", wait_for=None):
        """The page of a run whose model is made to wait before its turn number `turns` until `self.go` is set; or, with `wait_for`, of one that has got there."""
        import threading
        from fdd_utils.ui import runner
        os.environ.pop("FDD_AGENTIC_SYNC", None)
        self.go, self.waiting, inner, asked = threading.Event(), threading.Event(), policy or DemoAnalyst(), []

        def play(view, tools):
            asked.append(1)
            if len(asked) == turns:
                self.waiting.set()
                self.assertTrue(self.go.wait(60))
            return inner(view, tools)

        real = product.make_provider
        product.make_provider = lambda *a, **k: self.provider(play)
        self.addCleanup(setattr, product, "make_provider", real)
        self.addCleanup(self.go.set)
        at = self.uploaded(self.page(), self.book())
        if choose:
            self.model_box(at).set_value(choose)
            self.draw(at)
        self.press(at, "process_data_main")
        run = at.session_state["run"]
        self.assertIs(runner.find(run.key), run)
        until = time.time() + 60
        while wait_for and not wait_for(run) and time.time() < until:
            time.sleep(0.05)
        self.assertTrue(wait_for or self.waiting.wait(60), run.error)
        return self.seen(at), run

    def seen(self, at):
        """The page once a run has begun. The harness of an older Streamlit keeps what was drawn before st.rerun() in its tree, and fails on it at
        the next step (a browser does not): there the page is opened again from its address, as a refresh does."""
        return self.draw(at) if hasattr(at, "file_uploader") else self.page(self.address(at))

    def let_go(self, at, run):
        self.go.set()
        run.thread.join(60)
        self.assertFalse(run.running)
        return self.draw(at)

    def test_the_page_of_a_run_shows_each_step_and_who_did_it_and_nothing_of_the_form(self):
        at, run = self.held(8)
        self.assertEqual(self.keys(at), ["stop_run"])                                            # no Process Data, no Download, no other way in
        text, drawn = self.said(at, "markdown"), self.drawn(at)
        for said in ("Read the workbook", "Write the report", "Make the deck", "Cash: writing what the evidence supports.", "Read the evidence of  Cash at bank",
                     "deciding what to do next", "7  replies"):
            self.assertIn(said, text)
        self.assertRegex(text, r"[1-9]\d* of 14 sections")
        rows = re.findall(r'<div class="fa-step fa-is-(\w+)[^"]*"><span class="fa-tag fa-(\w+)">(\w+)</span>', drawn)
        self.assertEqual({kind: tag for kind, tag, _ in rows}, {"llm": "llm", "code": "code", "you": "you"})
        self.assertEqual(sum(1 for kind, _, _ in rows if kind == "llm"), 7)                       # every reply of the model is a row of its own
        self.assertEqual(sum(1 for kind, _, _ in rows if kind == "code"), 1 + len(run.session.trace))    # and every call, after the reading of the workbook
        self.assertIn('<details><summary>', drawn)                                              # a call opens to what was asked and what came back
        self.assertIn(self.text(run.session, "Cash").split(".")[0], text)                         # the text of a section, the moment it is kept
        with_address = self.page(self.address(at))                                              # the browser refreshed in the middle of it: the same run
        self.assertIs(with_address.session_state["run"], run)
        self.assertIn("Read the evidence of  Cash at bank", self.said(with_address, "markdown"))
        at = self.let_go(at, run)
        self.assertEqual(at.session_state["report"].outcome["status"], "submitted")
        self.assertNotIn("stop_run", self.keys(at))
        self.assertEqual(at.session_state["deck"]["status"], "review_required")

    def test_the_settings_of_the_page_keep_streamlit_from_holding_it_up(self):
        """As Streamlit comes, the page of the first run after a start stayed on the form until the whole workbook was read (7 s on a real one here):
        its server registers every module the reading has loaded with a file watcher, on the thread that sends the page. That is seen in a browser
        only; what is held here is that the page turns it off itself, and has its colours, with no .streamlit folder beside it."""
        from streamlit import config
        from streamlit.watcher import local_sources_watcher as watcher
        from fdd_utils.ui import settings
        before = watcher.PathWatcher, {name: config.get_option(name) for name in settings.SETTINGS if name in config._config_options_template}
        self.addCleanup(lambda: (setattr(watcher, "PathWatcher", before[0]), [config.set_option(name, value) for name, value in before[1].items()]))
        watcher.PathWatcher = None
        config.set_option("theme.primaryColor", "#123456")
        given = mock.patch.object(config, "is_manually_set", lambda name: name == "theme.primaryColor")       # a page of another test has set them all by now
        given.start()
        self.addCleanup(given.stop)
        settings._applied = False
        self.assertTrue(settings.apply())                                    # the page is drawn once more, to have them
        self.assertFalse(settings.apply())                                   # and only once in the life of the server
        self.assertIs(watcher.PathWatcher, watcher.NoOpPathWatcher)
        self.assertEqual((config.get_option("theme.baseFontSize"), config.get_option("client.toolbarMode")), (15, "viewer"))
        self.assertEqual((config.get_option("theme.base"), config.get_option("theme.textColor")), ("light", "#1f1e1d"))       # white for everybody, dark browser or not
        self.assertFalse([name for name in settings.SETTINGS if ".dark." in name])               # a second palette is what lets the page follow the browser
        for version, one in (("1.50.0", False), ("1.52.0", False), ("1.68.0", True), ("2.0", True)):
            with mock.patch("streamlit.__version__", version):
                self.assertEqual(settings.one_look(), one, version)
        self.assertEqual(config.get_option("theme.primaryColor"), "#123456")                      # what the machine's own config.toml, or a flag, gave

    def test_the_page_names_the_model_that_is_at_work_whatever_is_chosen_since(self):
        """A page that is refreshed has the default model in its list again, and a person can choose another for the next run: neither is the
        one at work."""
        for name, value in {"page_model_choices": lambda: [{"key": k, "label": f"Model {k}", "ready": True} for k in "ab"], "default_model": lambda: "a"}.items():
            self.addCleanup(setattr, product, name, getattr(product, name))
            setattr(product, name, value)
        at, run = self.held(3, choose="b")
        self.assertEqual(run.model, "b")
        self.assertIn("English · Model b", self.said(at, "markdown"))
        refreshed = self.page(self.address(at))
        self.assertIn("English · Model b", self.said(refreshed, "markdown"))
        self.let_go(at, run)
        self.assertEqual(self.model_box(self.draw(refreshed)).value, "b")                        # and once it is over, the one that Continue and a rewrite go to

    def test_a_run_is_stopped_from_the_page_and_what_is_written_stays(self):
        at, run = self.held(8)
        self.press(at, "stop_run")
        self.assertIn("stopping after the step it is in", self.said(at, "markdown"))
        self.assertTrue(at.button(key="stop_run").disabled)
        at = self.let_go(at, run)
        session = at.session_state["report"]
        done = sum(1 for s in session.report.sections.values() if s.dealt_with())
        self.assertGreater(done, 0)
        self.assertEqual(session.outcome["status"], "cancelled")
        self.assertIn(f"You stopped the run. {done} of 14 sections are done.", self.said(at, "warning"))
        self.assertIn("continue_run", self.keys(at))

    def test_a_run_that_waits_for_the_models_service_says_so(self):
        """The third run on the company's machine: the gateway answered 429, and what the page showed was a run that had stopped, with the number."""
        analyst, refused = DemoAnalyst(), []

        class Limit(Exception):
            status_code = 429

        def policy(view, tools):
            if not refused:
                refused.append(1)
                raise Limit("Error code: 429")
            return analyst(view, tools)
        from fdd_utils.runtime import provider
        with mock.patch.object(provider, "LIMIT_PAUSES", (30,)):
            at, run = self.held(10 ** 6, policy, wait_for=lambda run: run.session is not None and self.events(run.session, "provider_wait"))
        text = self.said(at, "markdown")
        self.assertIn("The model's service is limiting requests", text)
        self.assertRegex(text, r"CODE\s+waiting for the model's service, asking again in \d+ s")
        self.press(at, "stop_run")
        run.thread.join(10)
        self.assertFalse(run.running)
        self.assertIn("You stopped the run. 0 of 14 sections are done.", self.said(self.draw(at), "warning"))

    def test_a_stop_while_the_workbook_is_read_asks_no_model(self):
        import threading
        os.environ.pop("FDD_AGENTIC_SYNC", None)
        read, go, real = threading.Event(), threading.Event(), product.start_report

        def slow(*a, **k):
            read.set()
            self.assertTrue(go.wait(60))
            return real(*a, **k)

        product.start_report = slow
        self.addCleanup(setattr, product, "start_report", real)
        self.addCleanup(go.set)
        at = self.uploaded(self.page(), self.book())
        self.press(at, "process_data_main")
        self.assertTrue(read.wait(60))
        at = self.seen(at)
        self.assertIn("reading the workbook and tying each account to the Financials", self.said(at, "markdown"))
        run = at.session_state["run"]
        self.press(at, "stop_run")
        go.set()
        run.thread.join(60)
        self.draw(at)
        session = at.session_state["report"]
        self.assertEqual((session.outcome["status"], session.runs, session.trace), ("cancelled", [], []))
        self.assertIn("You stopped the run. 0 of 14 sections are done.", self.said(at, "warning"))


class TheRecordOfARun(OfflineCase):
    """ui/record.py: what the page says of each step, read from the session's log."""

    def record(self, session, **names):
        from fdd_utils.ui.record import Record
        return Record(session.folder, names).follow()

    def test_every_tool_and_every_ending_has_words_a_person_can_read(self):
        from fdd_utils.runtime import loop
        from fdd_utils.tools import build_registry
        from fdd_utils.ui import record
        self.assertEqual(set(record.WORDS), set(build_registry().names()))
        ends = {getattr(loop, name) for name in ("SUBMITTED", "BUDGET", "CANCELLED", "PROVIDER", "OFFLINE", "FORMAT", "IDLE", "NO_PROGRESS", "WORKBOOK")}
        self.assertEqual(set(record.ENDINGS), ends | {"error"})

    def test_a_refusal_and_a_broken_tool_say_what_was_wrong(self):
        """The page said "refused: TOOL_FAI" of a tool that broke on every range of a tab: nobody could tell what had happened to the run."""
        import fdd_utils.tools as T
        s, real = self.session(), T.build_registry

        def breaking():
            registry = real()
            tool = registry.tools["read_cells"]
            read = tool.handler
            tool.handler = lambda session, args: read(session, args) if args.get("sheet") != "Cash" else 1 < "one"
            return registry

        def play(view):
            yield say("A sheet that is not there.", call("read_cells", sheet="Lease list", cells="A1:C3"))
            yield say("A figure from memory.", call("write_section", section="Cash", paragraphs=[{"text": "The balance stood at CNY9.99 million."}]))
            yield say("", call("read_cells", sheet="Cash", cells="A1:C3"))

        T.build_registry = breaking
        self.addCleanup(setattr, T, "build_registry", real)
        self.run_agent(s, Script(play))
        record = self.record(s, Cash="Cash at bank")
        calls = [step for step in record.steps if step.who == "CODE" and step.asked]
        self.assertEqual([(c.what, c.about, c.state) for c in calls], [("Read cells", "Lease list A1:C3", "refused"), ("Checked the text of", "Cash at bank", "refused"),
                                                                       ("Read cells", "Cash A1:C3", "broke")])
        self.assertIn("no visible sheet 'Lease list'", calls[0].why)
        self.assertIn("CNY9.99 million is typed in the paragraph and nothing it cites holds that amount", calls[1].why)
        self.assertIn("not supported between", calls[2].why)
        self.assertEqual((record.refused, record.broke), (2, 1))
        drawn = "".join(record.pieces())
        self.assertIn("no visible sheet &#x27;Lease list&#x27;", drawn)                          # on the row itself, without opening it
        self.assertEqual(record.steps[-1].what, "The run stopped: the LLM stopped calling tools before the report was finished.")

    def test_a_request_held_back_is_counted_down_and_is_no_step(self):
        from fdd_utils.ui.record import Record, who_now
        now = time.strftime("%Y-%m-%dT%H:%M:%S")
        with open(self.tmp / "events.jsonl", "w", encoding="utf-8") as log:
            log.write(json.dumps({"t": now, "event": "provider_wait", "kind": "paced", "seconds": 40.0, "why": "to stay within 800,000 tokens a minute"}) + "\n")
        record = Record(self.tmp).follow()
        self.assertEqual(record.steps, [])                                     # many in a long run, and nothing went wrong
        self.assertRegex(" ".join(who_now(record)), r"CODE next request in (39|40) s, to stay within the service's limit a minute")
        with open(self.tmp / "events.jsonl", "a", encoding="utf-8") as log:
            log.write(json.dumps({"t": now, "event": "wait_over", "seconds": 1.0}) + "\n")                      # the room was free before that: the request is out
        self.assertEqual(who_now(record.follow()), ("LLM", "deciding what to do next"))

    def test_the_record_is_read_on_as_the_log_grows(self):
        from fdd_utils.ui.record import PIECE, Record
        s = self.session()
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        whole = self.record(s)
        lines = (Path(s.folder) / "events.jsonl").read_bytes().splitlines(keepends=True)
        folder = self.tmp / "growing"
        folder.mkdir()
        log, growing, first = folder / "events.jsonl", Record(folder), ""
        self.assertEqual(growing.follow().steps, [])                                            # no log yet
        with open(log, "ab") as handle:
            for n, line in enumerate(lines):
                handle.write(line[:len(line) // 2])                                             # a line half written, as a reader may well find it
                handle.flush()
                before = len(growing.follow().steps)
                handle.write(line[len(line) // 2:])
                handle.flush()
                self.assertGreaterEqual(len(growing.follow().steps), before)
                if len(growing.steps) >= PIECE and not first:
                    first = growing.pieces()[0]
        self.assertEqual(growing.steps, whole.steps)
        self.assertEqual((growing.replies, growing.calls, growing.tokens), (whole.replies, whole.calls, whole.tokens))
        self.assertEqual(growing.calls, len(s.trace))
        self.assertEqual(growing.pieces()[0], first)                                            # a full piece is never drawn again: the browser keeps it as it is
        self.assertEqual("".join(growing.pieces()), "".join(whole.pieces()))
        self.assertNotIn("\n", "".join(whole.pieces()))                                        # one line of HTML: a blank line would end it for Markdown

    def test_what_comes_from_a_workbook_or_a_model_is_shown_and_never_run(self):
        from fdd_utils.ui import look
        import pandas as pd
        s = self.session()
        self.run_agent(s, Script(lambda view: iter([say("<img src=x onerror=alert(1)>", call("search_workbook", query="<script>alert(1)</script>"))])))
        drawn = "".join(self.record(s, Cash="<b>Cash</b>").pieces()) + look.table(pd.DataFrame({"<i>x</i>": ["<script>1</script>", 5]})) + look.header("<u>t</u>", ["<u>f</u>"])
        for markup in ("<script", "<img", "<i>", "<u>", "<b>Cash"):
            self.assertNotIn(markup, drawn)
        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", drawn)


class Deck(OfflineCase):
    """One report with a clean paragraph, a reading that is the agent's own, a figure only read, and a typed amount nothing holds."""

    def report(self):
        s = self.session()
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        cost = self.tool(s, "get_account_evidence", account="Cost")
        now, then = A.line_at(cost, "Repairs and maintenance"), A.line_at(cost, "Repairs and maintenance", "2023-12-31")
        jump = self.tool(s, "compute", kind="difference", refs=[now["ref"], then["ref"]], account="Cost")
        budget = self.tool(s, "pin_evidence", sheet="Capex plan", cells="C5", ties_to=jump["ref"])
        written = self.tool(s, "write_section", section="Cost", paragraphs=[
            {"text": A.balance_sentence(cost)},
            {"text": "{{%s|name}} of {{%s}} against {{%s}} a year earlier suggest work that does not recur every year." % (now["ref"], now["ref"], then["ref"]),
             "reason": {"status": "inference", "sources": [now["ref"], then["ref"]]}},
            {"text": "A fire system upgrade of {{%s}} is in the capital budget." % budget["ref"]}])
        self.assertTrue(written["ok"], written)
        return s

    def test_the_deck_is_the_template_with_native_tables_and_the_report_in_its_slots(self):
        from pptx import Presentation
        from pptx.util import Pt
        s = self.report()
        out = product.export_report(s, str(self.tmp / "deck.pptx"))
        deck = Presentation(out["deck"])
        self.assertEqual(len(deck.slides), 4)                                                  # balance sheet, income statement, QoE, NAV: no empty template page left
        self.assertEqual(len(deck.slide_masters), 1)
        template = Presentation(str(product_template(s)))
        self.assertEqual([m.name for m in deck.slide_masters], [m.name for m in template.slide_masters])
        self.assertEqual((deck.slide_width, deck.slide_height), (template.slide_width, template.slide_height))
        tables = deck_tables(out["deck"])
        self.assertEqual([len(t) for t in tables], [1, 1, 1, 1])                               # a native table on every page, none a picture
        balance_sheet = tables[0][0]
        self.assertEqual(balance_sheet[1], ["CNY'000", "2022-12-31", "2023-12-31", "2024-09-30"])
        rows = {row[0]: row[1:] for row in balance_sheet}
        self.assertEqual(rows["Cash at bank"], ["4,800", "5,750", "4,490"])
        self.assertEqual(rows["Total assets"], ["176,595", "173,392", "171,708"])
        self.assertEqual(rows["Total liabilities and owners' equity"], rows["Total assets"])
        self.assertEqual(rows["Retained earnings"], ["(18,025)", "(17,548)", "(18,777)"])       # a negative in brackets, as the house writes it
        for slide in deck.slides:
            for shape in slide.shapes:
                if getattr(shape, "has_table", False):
                    self.assertLessEqual(shape.left + sum(c.width for c in shape.table.columns), deck.slide_width)
        text = deck_text(out["deck"])
        self.assertTrue(any(line.startswith("■ Cash at bank - The balance stood at CNY4.49 million as at 30 September 2024") for line in text[0]))
        self.assertTrue(any(line.startswith("Source: Management information") for line in text[2]))
        sizes = {run.font.size for slide in deck.slides for shape in slide.shapes if shape.name == "textMainBullets"
                 for p in shape.text_frame.paragraphs for run in p.runs if run.text.strip()}
        self.assertEqual(sizes, {Pt(9)})
        names = {run.font.name for shape in deck.slides[0].shapes if shape.name == "textMainBullets" for p in shape.text_frame.paragraphs for run in p.runs}
        self.assertEqual(names, {"Arial"})

    # 2026-12-23: the first deck of a real databook with remarks beside its items, looked at in PowerPoint. What the photos showed is what these five hold.

    def test_a_control_without_a_label_holds_a_bridge_to_the_financials_and_a_typed_nought_does_not(self):
        """The hand-over of 671045f, F15: two databooks keep the control of their bridges in cells over the headers, by formula and with no word beside them. No page was made, and the
        delivery said that no such table was in the workbook."""
        from lxml import etree
        from fdd_utils.workbook.bridges import _class_of

        def book(name, over=False, typed=False, reads=None, label=""):
            def change(tree):
                row = next(r for r in tree.iter("{*}row") if r.get("r") == "15")
                word = next(c for c in row if c.get("r") == "B15")
                row.remove(word)
                if label:
                    row.insert(0, etree.fromstring(f'<c xmlns="{etree.QName(word).namespace}" r="B15" t="inlineStr"><is><t>{label}</t></is></c>'))
                for cell in row:
                    if typed:
                        cell.remove(cell.find("{*}f"))
                    if reads is not None:
                        cell.find("{*}v").text = reads
                    if over:
                        cell.set("r", cell.get("r").replace("15", "1"))
                if over:
                    row.set("r", "1")
                    row.getparent().insert(0, row)
            return rewrite(self.book(name), "QoE", change)
        usual = self.session(self.book("usual.xlsx"))
        for name, options in (("under.xlsx", {}), ("over.xlsx", {"over": True})):
            s = self.session(book(name, **options))
            self.assertIn("QoE", s.source.bridges, name)
            rows = lambda b: [(r.label, sorted(r.values.items())) for r in b.visible_rows()]     # noqa: E731
            self.assertEqual(rows(s.source.bridges["QoE"]), rows(usual.source.bridges["QoE"]))
            self.assertEqual((s.source.bridges["QoE"].periods, s.source.bridges["QoE"].unit), (usual.source.bridges["QoE"].periods, usual.source.bridges["QoE"].unit))
            self.assertEqual(self.tool(s, "get_account_evidence", account="QoE")["totals"], self.tool(usual, "get_account_evidence", account="QoE")["totals"])
        for name, options, said in (("typed.xlsx", {"typed": True}, "nothing in its first 12 columns holds the table to the Financials"),
                                    ("line.xlsx", {"label": "Adjustments in all"}, "nothing in its first 12 columns"),      # a labelled row under the headers is a line of the table
                                    ("off.xlsx", {"reads": "5"}, "reads 5.0, not 0")):
            s = self.session(book(name, **options))
            self.assertNotIn("QoE", s.source.bridges, name)
            note = next(n for n in s.bridge_notes if n["kind"] == "QoE")
            self.assertEqual((note["code"], note["severity"]), ("BRIDGE_NOT_CONFIRMED", "review"))
            self.assertIn("'QoE' reads as the QoE table and no page was made of it", note["message"])
            self.assertIn(said, note["message"])
        self.assertEqual([_class_of(kind, label) for kind, label in (("NAV", "NAV at the date"), ("QoE", "QoE table"), ("NAV", "Navy yard"))], ["nav", "quality", None])
        none = self.session(self.book("none.xlsx", bridges=False))
        self.assertEqual({(n["code"], n["severity"]) for n in none.bridge_notes}, {("BRIDGE_NOT_FOUND", "info")})

    REMARK = "租户所欠租金账龄超过两年，管理层预计无法收回。建议于2024年9月末全额计提坏账准备。（待核实）"

    def remarked(self, **options):
        return self.session(self.book(edits={("NAV", "E6"): self.REMARK, ("NAV", "E7"): "调整小计另含补提税费。（待核实）"}), **options)

    def test_a_bridge_item_says_the_databooks_remark_once(self):
        from fdd_utils.report.state import Paragraph
        s = self.remarked(language="Chi")
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        page = self.tool(s, "get_account_evidence", account="NAV")
        row = next(r for r in page["page_items"] if r["item"].startswith("Provision"))
        self.assertEqual(row["databook_remark"], self.REMARK)
        section, reason = s.report.sections["__NAV__"], {"status": "databook", "sources": [row["remark_ref"]]}
        again = "租户所欠租金账龄超过两年，管理层预计无法收回，建议于2024年9月末全额计提坏账准备。"
        written = self.tool(s, "write_section", section="NAV", mode="append", paragraphs=[{"text": again, "role": "item", "item": row["item"], "reason": reason}])
        self.assertTrue(written["ok"], written)                                                # said, not refused: there is nothing to put right
        self.assertEqual(written["not_kept"]["items"], [row["item"]])
        self.assertEqual([p.item for p in section.paragraphs if p.rendered == again], [])
        # a report written before keeps the paragraph, and the deck made of it now says it once all the same
        section.paragraphs.append(Paragraph(id="p90", text=again, rendered=again, role="item", item=row["item"], reason={"status": "inference"}, cites=[]))
        shown = lambda out: "\n".join(line for page in deck_text(out["deck"]) for line in page)
        out = product.export_report(s, str(self.tmp / "once.pptx"))
        text = shown(out)
        self.assertEqual(text.count("管理层预计无法收回"), 1)
        self.assertNotIn("MARK_NOT_SHOWN", {f["code"] for f in out["delivery"]["findings"]})   # its mark is on no slide because it is on none
        self.assertNotIn("（待核实）。", text)
        # and what the remark does not say is printed after it, with no full stop more than the remark has
        section.paragraphs = [p for p in section.paragraphs if p.id != "p90"]
        more = "该租户已于报告期后退租，可收回金额取决于押金抵扣。"
        answer = self.tool(s, "write_section", section="NAV", mode="append", paragraphs=[{"text": more, "role": "item", "item": row["item"], "reason": {"status": "inference"}}])
        self.assertEqual({"not_kept", "close_to_the_remark"} & set(answer), set())
        self.assertIn(self.REMARK + more, shown(product.export_report(s, str(self.tmp / "more.pptx"))))

    def test_the_chinese_lines_of_a_bridge_page_break_as_on_the_other_pages(self):
        from pptx import Presentation
        from pptx.oxml.ns import qn
        s = self.remarked(language="Chi")
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        pages = [slide for slide in Presentation(product.export_report(s, str(self.tmp / "deck.pptx"))["deck"]).slides][2:]
        self.assertEqual(len(pages), 2)
        for slide in pages:
            for shape in (x for x in slide.shapes if x.name in ("textMainBullets", "coSummaryShape")):
                for paragraph in (p for p in shape.text_frame.paragraphs if p.text.strip()):
                    self.assertEqual((paragraph._p.pPr.get("eaLnBrk"), paragraph._p.pPr.get("hangingPunct")), ("1", "1"), paragraph.text)
                    for run in paragraph.runs:
                        self.assertEqual(run._r.rPr.get("altLang"), "zh-CN")
                        self.assertEqual(run._r.rPr.get("lang"), "zh-CN" if re.search("[\u4e00-\u9fff，。（）；：]", run.text) else "en-US", run.text)
                        self.assertEqual([x.get("typeface") for x in run._r.rPr.findall(qn("a:ea"))], ["Microsoft YaHei"])

    def test_a_subtotal_with_a_remark_lists_none_of_its_lines_again(self):
        from fdd_utils.pptx.bridge_slides import item_schedule
        bridge = self.remarked().source.bridges["NAV"]
        next(r for r in bridge.rows if r.label.startswith("Provision")).note = ""              # as the owner's sheet is: remarks beside the items, and no numbers
        listed = [r["lead"] for r in item_schedule(bridge, "chinese") if r["type"] in ("item", "child")]
        self.assertEqual(len(listed), len(set(listed)), listed)
        self.assertIn("Illustratively adjusted net assets", listed)

    def test_the_heading_over_an_empty_column_is_not_seen_and_stays_on_the_slide(self):
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.enum.dml import MSO_FILL
        s = self.report()
        template = Presentation(str(product_template(s)))
        for bar in (x for slide in template.slides for x in slide.shapes if x.name.startswith("Text-commentary")):
            bar.fill.solid()                                                                   # as the company's template has them; the stand-in's bars have no colour
            bar.fill.fore_color.rgb = RGBColor(0, 51, 141)
        template.save(str(self.tmp / "bars.pptx"))
        for key in ("AR", "OP"):
            text = " ".join(["The tenants pay monthly in advance under the leases the company signed with them."] * 7)
            self.assertTrue(self.tool(s, "write_section", section=key, paragraphs=[{"text": text}])["ok"])
        slide = Presentation(product.export_report(s, str(self.tmp / "deck.pptx"), template=str(self.tmp / "bars.pptx"))["deck"]).slides[1]
        shapes = {x.name: x for x in slide.shapes}
        self.assertEqual((shapes["textMainBullets_R"].text_frame.text.strip(), bool(shapes["textMainBullets_L"].text_frame.text.strip())), ("", True))
        empty, full = shapes["Text-commentary_R"], shapes["Text-commentary_L"]                 # it is still there: slides with such shapes taken out came out blank
        self.assertEqual((empty.text_frame.text.strip(), full.text_frame.text.strip()), ("", "Commentary"))
        self.assertEqual((empty.fill.type, full.fill.type), (MSO_FILL.BACKGROUND, MSO_FILL.SOLID))

    def test_the_heading_over_an_empty_column_is_not_seen_whatever_a_template_calls_its_bars(self):
        """The first attempt looked for a text box called Text-commentary_R; the next deck from the company's template had the bar over the empty half all the same."""
        from pptx import Presentation
        from pptx.enum.dml import MSO_FILL
        from pptx.oxml.ns import qn
        s = self.report()
        for key in ("AR", "OP"):
            text = " ".join(["The tenants pay monthly in advance under the leases the company signed with them."] * 7)
            self.assertTrue(self.tool(s, "write_section", section=key, paragraphs=[{"text": text}])["ok"])
        for form in ("a placeholder", "two bars of one name"):
            template = Presentation(str(product_template(s)))
            for bar in (x for slide in template.slides for x in slide.shapes if x.name.startswith("Text-commentary_")):
                if form == "a placeholder":
                    holder = bar._element.nvSpPr.nvPr.makeelement(qn("p:ph"), {"type": "body", "idx": "31" if bar.name.endswith("R") else "32"})
                    bar._element.nvSpPr.nvPr.append(holder)
                else:
                    bar.name = "Text-commentary"
            template.save(str(self.tmp / "bars.pptx"))
            slide = Presentation(product.export_report(s, str(self.tmp / "deck.pptx"), template=str(self.tmp / "bars.pptx"))["deck"]).slides[1]
            bars = sorted((x for x in slide.shapes if x.name.startswith("Text-commentary")), key=lambda x: x.left)
            self.assertEqual([bool(x.text_frame.text.strip()) for x in bars], [True, False], form)
            self.assertEqual(bars[1].fill.type, MSO_FILL.BACKGROUND, form)

    def test_only_the_remark_word_for_word_is_left_out_as_said_already(self):
        """The review of e49c431: what was close to the remark was not printed, or lost its end, after it had been checked. "预计可以收回" is close to "预计无法收回"."""
        from fdd_utils.pptx.bridge_slides import is_the_remark, near_the_remark
        english = "The rent is overdue. If the tenant leaves, management does not expect to recover it. A provision of CNY50.0 is proposed."
        for text, remark in (("租户所欠租金账龄超过两年，管理层预计无法收回，建议于2024年9月末全额计提坏账准备。", self.REMARK), ("租户所欠租金账龄超过两年，管理层预计无法收回。", self.REMARK),
                             ("The rent is overdue; if the tenant leaves, management does not expect to recover it.", english)):
            self.assertTrue(is_the_remark(text, remark), text)
        for text, remark, near in (("租户所欠租金账龄超过两年，管理层预计可以收回。", self.REMARK, "租户所欠租金账龄超过两年，管理层预计可以收回。"),          # the opposite
                                   ("Management does not expect to recover it.", english, "Management does not expect to recover it."),       # its condition is gone
                                   ("A provision of CNY500 is proposed.", english, "A provision of CNY500 is proposed."),                      # ten times the amount
                                   ("该调整与应收账款的50.0万元对应，管理层预计无法收回。", self.REMARK, "管理层预计无法收回。"),
                                   ("该租户已于报告期后退租。", self.REMARK, "")):
            self.assertEqual((is_the_remark(text, remark), near_the_remark(text, remark)), (False, near), text)

    def test_what_was_checked_of_an_item_is_printed_whole(self):
        s = self.remarked(language="Chi")
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        item = next(r["item"] for r in self.tool(s, "get_account_evidence", account="NAV")["page_items"] if r["item"].startswith("Provision"))
        section = s.report.sections["__NAV__"]
        section.paragraphs = [p for p in section.paragraphs if p.item != item]
        text = "该租户已于报告期后退租，建议于2024年9月末暂不全额计提坏账准备。"
        said = self.tool(s, "write_section", section="NAV", mode="append", paragraphs=[{"text": text, "role": "item", "item": item, "reason": {"status": "inference"}}])
        self.assertTrue(said["ok"], said)
        out = product.export_report(s, str(self.tmp / "whole.pptx"))
        self.assertIn(self.REMARK + text, "\n".join(line for page in deck_text(out["deck"]) for line in page))      # it lost its second half, which says the opposite of the remark
        self.assertIn("建议于2024年9月末暂不全额计提坏账准备。", said["close_to_the_remark"][0])                        # the writer is told, and so is who reads the delivery
        codes = {f["code"] for f in out["delivery"]["findings"]}
        self.assertIn("CLOSE_TO_THE_REMARK", codes)
        self.assertNotIn("MARK_NOT_SHOWN", codes)

    def test_the_net_assets_page_writes_a_hundred_million_one_way(self):
        s = self.session(language="Chi")
        bridge = s.source.bridges["NAV"]
        for row in bridge.rows:
            if row.label in ("Management net assets", "Illustratively adjusted net assets"):
                row.values[bridge.value_cols[-1]] = 150000.0 if row.label.startswith("Management") else 148850.0
        out = product.export_report(s, str(self.tmp / "yi.pptx"))
        opening = next(line for page in deck_text(out["deck"]) for line in page if "目标公司管理层账面净资产为" in line)
        self.assertIn("账面净资产为1.50亿元，经示意性调整后的净资产为1.49亿元", opening)          # beside a band whose handles print 1.50亿元, it said 15,000万元

    def test_the_words_of_a_file_name_are_not_in_the_titles(self):
        from fdd_utils.workbook.titles import name_in_filename, without_file_words
        self.assertEqual(name_in_filename("Project Alder_testing demo_v12 (2).xlsx"), "Alder")
        for name, filename, kept in (("alder testing demo", "Project alder testing demo__0a1b2c.xlsx", "alder"), ("Testing demo", "testing demo.xlsx", "Testing demo"),
                                     ("Alder Testing Limited", "Alder Testing Limited.xlsx", "Alder Testing Limited"), ("Alder Demo", "databook.xlsx", "Alder Demo")):
            self.assertEqual(without_file_words(name, filename), kept)
        s = self.session(self.book("alder testing demo.xlsx"))
        s.source.entity_name = "alder testing demo"                                            # what the page took from the file's name, in a report that is saved already
        titles = [" ".join(page) for page in deck_text(product.export_report(s, str(self.tmp / "named.pptx"))["deck"])]
        self.assertTrue(titles[0].startswith("Entity overview – Project alder (1)"), titles)
        self.assertFalse(any("testing demo" in t for t in titles), titles)

    def test_an_account_the_agent_wrote_is_printed_whatever_the_renderers_balance_test_says(self):
        """Measured on a real databook: an admitted account whose contract held 29 non-zero component facts was left out of the deck, because the
        frame's own flags (any_period_nonzero_by_description) held one description and it read False. The first product dropped such an account
        after its commentary had been paid for. Here what is worth a paragraph is the agent's decision (leave_section is how it says no), so an
        account that has a section is named to the agent and printed when written."""
        from fdd_utils.report.render import deck_names
        s = self.session()
        s.source.dfs["AP"].attrs["any_period_nonzero_by_description"] = {"a remark the reader took for the only line": False}
        self.assertIn("AP", deck_names(s))                                                     # the agent is told the name the page prints
        row = next(r for r in self.tool(s, "list_accounts")["accounts"] if r["account"] == "AP")
        self.assertEqual((row["in_report"], row["deck_name"]), ("yes", "Accounts payable"))
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        self.assertEqual([p["code"] for r in self.results(s, "preview_report") for p in r["problems"] if p["code"] == "LAYOUT_TEXT_NOT_FOUND"], [])
        out = product.export_report(s, str(self.tmp / "deck.pptx"))
        self.assertTrue(any(line.startswith("■ Accounts payable - ") for line in deck_text(out["deck"])[0]))
        self.assertIn("AP", out["layout"]["account_on_slide"])
        left = self.session()                                                                  # and the agent's no is still a no
        left.source.dfs["AP"].attrs["any_period_nonzero_by_description"] = {"a remark the reader took for the only line": False}
        self.assertTrue(self.tool(left, "leave_section", section="AP", why="nil in every period")["ok"])
        self.assertEqual(self.run_agent(left, DemoAnalyst())["status"], "submitted")
        self.assertEqual(left.report.sections["AP"].paragraphs, [])                             # the stand-in writes what is not dealt with, and this is
        again = product.export_report(left, str(self.tmp / "left.pptx"))
        self.assertFalse(any("Accounts payable - " in line for page in deck_text(again["deck"]) for line in page))

    def test_marks_are_coloured_in_the_deck_and_listed_in_the_delivery(self):
        s = self.report()
        typed = product.type_paragraph(s, "summary:IS", "Rental income is expected to reach CNY31.00 million next year.", by="reviewer")
        self.assertEqual([m["code"] for m in typed["marks"] if m["severity"] == "review"], ["UNTRACED_FIGURE"])
        out = product.export_report(s, str(self.tmp / "marks.pptx"))
        coloured = [c for c in run_colours(out["deck"]) if c["rgb"] in (RED, ORANGE, BLUE)]
        by_colour = {rgb: [c["text"] for c in coloured if c["rgb"] == rgb] for rgb in (RED, ORANGE, BLUE)}
        self.assertEqual(by_colour[RED], [])
        self.assertEqual(len(by_colour[BLUE]), 1)
        self.assertTrue(by_colour[BLUE][0].startswith("Repairs and maintenance of CNY980k against CNY335k a year earlier suggest"))
        self.assertTrue(any("A fire system upgrade of CNY645k is in the capital budget" in t for t in by_colour[ORANGE]))
        self.assertTrue(any("Rental income is expected to reach CNY31.00 million next year" in t for t in by_colour[ORANGE]))   # in the summary band of the page
        findings = {(f["code"], f["severity"], f.get("account")) for f in out["delivery"]["findings"]}
        self.assertIn(("FIGURE_AS_READ", "review", "Cost"), findings)
        self.assertIn(("REASON_INFERRED", "info", "Cost"), findings)
        self.assertIn(("UNTRACED_FIGURE", "review", "summary:IS"), findings)
        self.assertNotIn("MARK_NOT_SHOWN", {f["code"] for f in out["delivery"]["findings"]})
        self.assertEqual(out["status"], "review_required")

    def test_looking_for_a_mark_changes_the_colour_of_nothing_else(self):
        """The hand-over of 671045f, F18: to see whether a run was coloured already its colour was asked for, which writes an empty fill into a run
        that has none, and PowerPoint draws an empty fill black. The titles and the band of a deck with one marked summary lost the template's blue and white."""
        from pptx import Presentation
        from pptx.oxml.ns import qn
        s = self.report()
        product.type_paragraph(s, "summary:IS", "Rental income is expected to reach CNY31.00 million next year.", by="reviewer")
        out = product.export_report(s, str(self.tmp / "marks.pptx"))
        self.assertTrue([c for c in run_colours(out["deck"]) if c["rgb"] == ORANGE and "next year" in c["text"]])      # saved again with the mark in it
        runs = [run for slide in Presentation(out["deck"]).slides for shape in slide.shapes if shape.has_text_frame for p in shape.text_frame.paragraphs for run in p.runs]
        self.assertGreater(len(runs), 20)
        self.assertEqual([run.text for run in runs for fill in run._r.iter(qn("a:solidFill")) if len(fill) == 0], [])

    def test_a_mark_a_person_accepted_is_no_longer_coloured_and_stays_on_record(self):
        s = self.report()
        cost = s.report.sections["Cost"]
        read = next(p for p in cost.paragraphs if any(m["code"] == "FIGURE_AS_READ" for m in p.marks))
        product.accept_mark(s, "Cost", read.id, "FIGURE_AS_READ", by="reviewer", note="agreed to the capital budget")
        out = product.export_report(s, str(self.tmp / "accepted.pptx"))
        self.assertFalse([c for c in run_colours(out["deck"]) if c["rgb"] == ORANGE and "fire system" in c["text"]])
        accepted = [f for f in out["delivery"]["findings"] if f["code"] == "ACCEPTED_BY_PERSON"]
        self.assertEqual(len(accepted), 1)
        self.assertIn("agreed to the capital budget", accepted[0]["message"])
        self.assertNotIn("FIGURE_AS_READ", [f["code"] for f in out["delivery"]["findings"] if f["severity"] == "review"])

    def test_the_sidecars_say_what_the_deck_is_and_where_every_figure_is_from(self):
        s = self.report()
        out = product.export_report(s, str(self.tmp / "deck.pptx"))
        delivery = json.loads(Path(out["deck"] + ".delivery.json").read_text(encoding="utf-8"))
        self.assertEqual(delivery["status"], "review_required")
        self.assertEqual(os.path.basename(delivery["deck"]), os.path.basename(out["deck"]))
        self.assertTrue(delivery["code_revision"])
        self.assertEqual(sorted(f["code"] for f in delivery["findings"]), sorted(f["code"] for f in out["delivery"]["findings"]))
        lineage = json.loads(Path(out["lineage"]).read_text(encoding="utf-8"))
        cost = lineage["sections"]["Cost"]["paragraphs"]
        self.assertEqual([p["by"] for p in cost], ["agent", "agent", "agent"])
        self.assertEqual(cost[1]["reason"]["status"], "inference")
        pin = next(c for c in cost[2]["cites"] if c["kind"] == "pin")
        self.assertEqual((pin["where"], pin["value"]), ("Capex plan!C5", 645000.0))
        fact = next(c for c in cost[0]["cites"] if c["kind"] == "fact")
        self.assertTrue(fact["where"].startswith("Cost, row "), fact)
        printed = " ".join(line for slide in deck_text(out["deck"]) for line in slide)
        for section in lineage["sections"].values():
            for paragraph in section["paragraphs"]:
                self.assertIn(paragraph["text"].rstrip(".")[:60], printed)                     # what the lineage explains is what the deck prints
        from pptx import Presentation
        comments = Presentation(out["deck"]).core_properties.comments
        self.assertTrue(comments.startswith("REVIEW REQUIRED"), comments[:80])

    def test_the_inspector_finds_the_report_inside_its_slots(self):
        s = self.report()
        out = product.export_report(s, str(self.tmp / "deck.pptx"))
        layout = out["layout"]
        self.assertEqual([p["code"] for p in layout["problems"] if p["code"].startswith("LAYOUT_")], [])
        self.assertEqual((layout["slides"], len(layout["pages"])), (4, 4))
        for page in layout["pages"]:
            for slot in page["slots"]:
                self.assertLessEqual(float(slot["lines_used"]), float(slot["lines_room"]), slot)
        self.assertEqual(sorted(layout["account_on_slide"]), sorted(k for k, sec in s.report.sections.items() if sec.kind == "account" and sec.paragraphs))
        self.assertIn("not real PowerPoint", layout["measured_with"])

    def test_the_same_report_exported_twice_and_after_reopening_is_the_same_deck(self):
        s = self.report()
        first = product.export_report(s, str(self.tmp / "one.pptx"))
        second = product.export_report(s, str(self.tmp / "two.pptx"))
        again = product.open_report(s.folder, read_only=True)
        third = product.export_report(again, str(self.tmp / "three.pptx"))
        self.assertFalse(again.workbook_changed)
        for other in (second, third):
            self.assertEqual(deck_text(first["deck"]), deck_text(other["deck"]))
            self.assertEqual(deck_tables(first["deck"]), deck_tables(other["deck"]))
            self.assertEqual(run_colours(first["deck"]), run_colours(other["deck"]))
            self.assertEqual([(f["code"], f["severity"], f["message"]) for f in first["delivery"]["findings"]],
                             [(f["code"], f["severity"], f["message"]) for f in other["delivery"]["findings"]])
            self.assertEqual(first["status"], other["status"])
        lineages = [json.loads(Path(d["lineage"]).read_text(encoding="utf-8")) for d in (first, second, third)]
        self.assertEqual(lineages[0], lineages[1])
        self.assertEqual(lineages[0], lineages[2])

    def test_a_report_in_chinese_prints_the_house_amounts_and_the_chinese_names(self):
        s = self.session(language="Chn")
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        out = product.export_report(s, str(self.tmp / "zh.pptx"))
        text = deck_text(out["deck"])
        cash = next(line for line in text[0] if "449" in line and "万元" in line)
        self.assertIn("2024年9月30日", cash)
        self.assertRegex(cash, r"449\.0?万元")
        self.assertEqual([p["code"] for p in out["layout"]["problems"] if p["code"].startswith("LAYOUT_")], [])
        self.assertEqual(out["status"], "review_required")
        # The names. The databook's labels are English; the report is Chinese, and so is what the page prints before each account's commentary
        # and between the groups. Until acceptance D the renderer was given the language the workbook was detected as: this line began
        # "■ Cash at bank - " under "Current assets", while the agent had been told the heading was 货币资金.
        self.assertTrue(cash.startswith("■ 货币资金 - "), cash[:40])
        self.assertIn("流动资产", text[0])
        self.assertNotIn("Current assets", text[0])
        told = deck_names(s)
        self.assertEqual((told["Cash"]["heading"], told["Cash"]["group"]), ("货币资金", "流动资产"))
        self.assertEqual({key for key, names in told.items() if names["heading"] not in " ".join(text[0] + text[1])}, set())   # every heading it was told is on its page

    def test_the_deck_is_headed_in_the_reports_language_whatever_language_the_databook_is_in(self):
        """An English report of a databook detected as Chinese (the usual databook of this practice): the page titles, the headings before the
        commentary, the group lines and the continuation mark are the report's. The flag that chooses them is named for the databook in the
        renderer; the first product gives it the report's language at both its exports, and so does this one."""
        s = self.session(entity="Harbour Ridge Logistics")
        s.source.language = "Chi"                                              # as the reader detects a databook with Chinese labels
        analyst = A.Verbose()
        analyst.times = 8                                                      # long enough to run on to a continuation page
        self.assertEqual(self.run_agent(s, analyst)["status"], "submitted")
        out = product.export_report(s, str(self.tmp / "en-of-zh.pptx"))
        text = deck_text(out["deck"])
        self.assertEqual(text[0][0], "Financial Overview - Balance Sheet (Harbour Ridge Logistics)")
        self.assertTrue(any(line.startswith("■ Cash at bank - The balance stood at") for line in text[0]), text[0][:6])
        self.assertIn("Current assets", text[0])
        everything = "\n".join(line for page in text for line in page)
        self.assertIn("(cont'd)", everything)
        for chinese in ("货币资金", "流动资产", "财务概览", "(续)", "（续）"):
            self.assertNotIn(chinese, everything)
        told = deck_names(s)
        self.assertEqual((told["Cash"]["heading"], told["Cash"]["group"]), ("Cash at bank", "Current assets"))
        self.assertEqual([p["code"] for p in out["layout"]["problems"] if p["code"].startswith("LAYOUT_")], [])

    def test_a_paragraph_that_runs_over_slots_is_on_the_slides_as_it_was_checked(self):
        """A long account is cut between two slots, and part of what was cut off may be pulled back to fill the first. Until acceptance D that
        join dropped the space between two sentences ("...31 December 2023.The balance stood..."): text on a slide that was not the
        paragraph Python checked. Every account's pieces, read from the deck in order, are its paragraph."""
        s = self.session(entity="Harbour Ridge Logistics")
        analyst = A.Verbose()
        analyst.times = 8
        self.assertEqual(self.run_agent(s, analyst)["status"], "submitted")
        out = product.export_report(s, str(self.tmp / "long.pptx"))
        lines = [" ".join(line.split()) for page in deck_text(out["deck"]) for line in page]
        told = deck_names(s)
        cut = 0
        for key in ("Cash", "AR", "OR", "IP", "AP", "OP"):
            heading = told[key]["heading"]
            pieces = [line.split(" - ", 1)[1] for line in lines if line.startswith(f"■ {heading} - ") or line.startswith(f"■ {heading} (cont'd) - ")]
            cut += len(pieces) > 1
            self.assertEqual(" ".join(" ".join(pieces).split()), " ".join(s.report.sections[key].text().split()), key)
        self.assertGreater(cut, 0)                                             # the case is in this deck: an account does run over two slots
        self.assertNotRegex("\n".join(lines), r"[a-z0-9]\.[A-Z]")
        self.assertEqual([p["code"] for p in out["layout"]["problems"] if p["code"].startswith("LAYOUT_")], [])

    def test_a_box_the_renderer_sets_to_shrink_is_said_whatever_the_inspector_counts(self):
        """Acceptance D (2026-12-22). The renderer shrinks the text of a slot it filled past its tail tolerance by its own count of lines: it
        writes PowerPoint's shrink-to-fit on the box, and the whole column then prints smaller than the pages beside it. The inspector flags
        an overflow by its own count. The two counts differ by a fraction of a line, and between them a box was shrunk with nothing said:
        one account's commentary 1.8 lines over by the inspector's count (inside its tolerance of two) asked PowerPoint for 93% of the font,
        and neither the trial deck nor the delivery list of the exported deck spoke of the layout. The commentary grows a short sentence at
        a time across that length: at every length, a box set to shrink in the deck and an overflow told to the agent and listed for the
        person go together."""
        from pptx import Presentation
        s = self.session(entity="Harbour Ridge Logistics")
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        base = s.report.sections["OP"].paragraphs[0].text
        seen = {}
        for more in (0, 2, 4, 6, 10):
            written = self.tool(s, "write_section", section="OP", paragraphs=[{"text": " ".join([base] * 12) + " This is described further in the notes." * more}])
            self.assertTrue(written["ok"], written)
            preview = self.tool(s, "preview_report")
            told = [p for p in preview["problems"] if p["code"] == "LAYOUT_OVERFLOW"]
            out = product.export_report(s, str(self.tmp / f"more{more}.pptx"))
            shrunk = [shape.name for slide in Presentation(out["deck"]).slides for shape in slide.shapes
                      if shape.has_text_frame and shape.name.startswith("textMainBullets") and "normAutofit" in shape.text_frame._txBody.xml]
            listed = [f for f in out["delivery"]["findings"] if f["code"] == "LAYOUT_OVERFLOW"]
            self.assertEqual(bool(shrunk), bool(told), (more, shrunk, [p["message"] for p in told]))
            self.assertEqual(bool(shrunk), bool(listed), (more, shrunk, listed))
            slots = [slot for page in preview["pages"] for slot in page["slots"]]
            self.assertEqual(len([slot for slot in slots if "font" in slot]), len(shrunk), (more, slots))
            if shrunk:
                (problem,) = told
                self.assertEqual(problem["sections"], ["OP"])
                self.assertLess(problem["font_scale_asked"], 1.0)
                self.assertIn("set to shrink its text to fit", problem["message"])
                self.assertFalse(self.tool(s, "submit_report")["accepted"])   # in the agent's hands before it is in a person's
            seen[more] = (bool(shrunk), told[0]["over_lines"] if told else None)
        self.assertEqual(seen[0], (False, None))                               # at full size, and nothing to say
        self.assertTrue(seen[10][0] and seen[10][1] > 2.0, seen)               # over by both counts: said before this, and still
        between = [more for more, (shrunk, over) in seen.items() if shrunk and over <= 2.0]
        self.assertTrue(between, f"no length here is shrunk while inside the inspector's tolerance, so the case this test is for is not reached: {seen}")


class BreakdownTables(OfflineCase):
    """An account's own breakdown table on its page. Neither synthetic databook has one, so until acceptance D (2026-12-22) no deck of the gate
    had drawn one. Two tabs are given a second table, written as an English databook writes it (its last row is "Total"): operating costs by
    property, and other payables by counterparty, each with the tab's own periods and components that sum to the account."""

    TITLES = ("Operating costs by property", "Other payables by counterparty")
    COST = [("North warehouse", 2900, 2950, 2540), ("South warehouse", 2100, 2140, 1830), ("Cold store", 1320, 1345, 1160), ("Head office", 600, 610, 525)]
    OP = [("Shareholder", 30000, 31800, 33150), ("Tenants", 2840, 3010, 3185), ("Contractors", 0, 0, 1450), ("Sundry creditors", 220, 195, 240)]

    def tabled(self, total: str = "Total", cost_heads=("FY22", "FY23", "9M24")) -> str:
        edits = {}
        for tab, title, heads, rows, totals in (("Cost", self.TITLES[0], cost_heads, self.COST, (6920, 7045, 6055)),
                                                ("OP", self.TITLES[1], ("2022-12-31", "2023-12-31", "2024-09-30"), self.OP, (33060, 35005, 38025))):
            edits[(tab, "O14")] = title
            for col, text in zip("OPQR", ("CNY'000",) + heads):
                edits[(tab, f"{col}15")] = text
            for n, (label, *values) in enumerate(rows + [(total,) + totals], start=16):
                edits[(tab, f"O{n}")] = label
                for col, value in zip("PQR", values):
                    edits[(tab, f"{col}{n}")] = value
        return self.book("tables.xlsx", edits=edits)

    def report(self, language: str = "Eng"):
        s = self.session(self.tabled(), language=language, entity="Harbour Ridge Logistics")
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        return s

    def cost_of(self, s, times: int, **more):
        """The cost account's own paragraph, `times` over: a commentary as long as the case needs, every sentence of it checked."""
        usual = getattr(self, "_usual", None) or s.report.sections["Cost"].paragraphs[0].text
        self._usual = usual
        written = self.tool(s, "write_section", section="Cost", paragraphs=[{"text": ("" if s.evidence.chinese else " ").join([usual] * times)}], **more)
        self.assertTrue(written["ok"], written)

    def page(self, s):
        """(the preview, the delivery, the breakdown tables in the deck, {account: its commentary in the deck's commentary boxes}). The boxes are
        read here with python-pptx, not with the product's own reading of them."""
        from pptx import Presentation
        preview = self.tool(s, "preview_report")
        out = product.export_report(s, str(self.tmp / "tables.pptx"))
        drawn = [table for slide in deck_tables(out["deck"]) for table in slide if table[0][0] in self.TITLES]
        told = deck_names(s)
        groups = {names["group"] for names in told.values()}
        held = {}
        for slide in Presentation(out["deck"]).slides:
            boxes = [shape for shape in slide.shapes if shape.has_text_frame and shape.name.startswith("textMainBullets")]
            for box in sorted(boxes, key=lambda shape: shape.name.endswith("_R")):
                key = None
                for paragraph in box.text_frame.paragraphs:
                    line = "".join(run.text for run in paragraph.runs).strip()
                    heads = [k for k in ("Cost", "OP") if line.startswith(tuple(f"■ {told[k]['heading']}{mark} - " for mark in ("", " (cont'd)", " (续)")))]
                    alone = [k for k in ("Cost", "OP") if line in (f"{told[k]['heading']} (cont'd)", f"{told[k]['heading']}（续）")]
                    if heads:
                        key = heads[0]
                        held[key] = held.get(key, "") + line.split(" - ", 1)[1]
                    elif alone:                                                # the text under a table, run on to the next slot under the name alone
                        key = alone[0]
                    elif line.startswith("■"):
                        key = None
                    elif key and line and line not in groups:
                        held[key] += line.lstrip("-➢").strip()              # the renderer's own mark before the text it sets under a table
        return preview, out, drawn, {key: self.squash(text) for key, text in held.items()}

    @staticmethod
    def squash(text: str) -> str:
        return "".join(text.split())

    def test_a_second_table_whose_last_row_is_called_total_is_the_accounts_breakdown(self):
        """The reader of the second table matched "total" against the label as written, so the row "Total" was a fifth component, the block came
        to twice the account, tied to no period and was turned away: an English-labelled tab had no breakdown table, and nothing said so."""
        for label in ("Total", "total", "合计"):
            s = self.session(self.tabled(label))
            self.assertEqual({key: names["table_rows"] for key, names in deck_names(s).items() if names["table_rows"]}, {"OP": 4, "Cost": 4}, label)
        told = {row["account"]: row.get("breakdown_table", "") for row in self.tool(s, "list_accounts")["accounts"]}
        self.assertEqual(sorted(key for key, said in told.items() if said), ["Cost", "OP"])
        # what the agent is told is what the page does: left alone, the renderer's own ranking draws one of the two (the test below)
        self.assertTrue(told["OP"].startswith("4 rows. Left alone, the renderer decides"), told["OP"])
        self.assertIn("table: show asks for it, hide leaves it out", told["OP"])

    def test_a_date_written_over_two_lines_is_one_line_of_the_head(self):
        """The hand-over of 671045f, F08: "2026\u5e74" over "6\u670830\u65e5" in the sheet's own head became two paragraphs, the second in the template's size. PowerPoint
        grew the row by 14 points, and the line that names the source, set where the table was planned to end, lay over its total."""
        from types import SimpleNamespace
        from pptx import Presentation
        from fdd_utils.pptx.generation import PowerPointGenerator
        s = self.session(self.tabled(cost_heads=("31 Dec\n2022", "31 Dec\n2023", "30 Sep\n2024")))
        self.assertEqual(self.run_agent(s, DemoAnalyst())["status"], "submitted")
        slides = Presentation(product.export_report(s, str(self.tmp / "heads.pptx"))["deck"]).slides
        table = next(shape.table for slide in slides for shape in slide.shapes if shape.has_table and shape.table.cell(0, 0).text == self.TITLES[0])
        heads = [cell.text_frame.paragraphs for cell in table.rows[1].cells]
        self.assertEqual([[p.text for p in ps] for ps in heads], [["CNY'000"], ["31 Dec 2022"], ["31 Dec 2023"], ["30 Sep 2024"]])
        self.assertEqual(len({run.font.size for ps in heads for p in ps for run in p.runs}), 1)
        # a head that its column cannot hold on one line is counted, by the planner and by who draws it
        generator = SimpleNamespace(_packing_settings=dict, **{n: getattr(PowerPointGenerator, n) for n in dir(PowerPointGenerator) if n.startswith("_TABLE_")})
        labels = {"2024-09-30": "2024\u5e749\u670830\u65e5"}
        for width, lines in ((60.0, 1), (40.0, 2)):
            self.assertEqual(PowerPointGenerator._table_header_lines(generator, {"periods": ["2024-09-30"], "period_labels": labels, "_column_widths_pt": [80.0, width]}, True), lines)

    def test_a_table_is_drawn_by_the_renderers_ranking_hidden_by_the_agent_and_drawn_when_asked_for(self):
        s = self.report()
        preview, out, drawn, held = self.page(s)
        self.assertEqual(preview["tables"], {"OP": "not drawn", "Cost": "drawn"})                 # the renderer's ranking, the choice left to it
        self.assertEqual(drawn, [[[self.TITLES[0], "", "", ""], ["CNY'000", "FY22", "FY23", "9M24"], ["North warehouse", "2,900", "2,950", "2,540"],
                                  ["South warehouse", "2,100", "2,140", "1,830"], ["Cold store", "1,320", "1,345", "1,160"],
                                  ["Head office", "600", "610", "525"], ["Total", "6,920", "7,045", "6,055"]]])
        self.assertEqual(len(deck_tables(out["deck"])), 4)                                         # the statements, the QoE and the NAV pages are all there
        self.assertTrue(self.tool(s, "write_section", section="Cost", table="hide")["ok"])
        preview, out, drawn, held = self.page(s)
        self.assertEqual((preview["tables"], drawn), ({"OP": "not drawn", "Cost": "not drawn"}, []))
        self.assertTrue(self.tool(s, "write_section", section="OP", table="show")["ok"])
        preview, out, drawn, held = self.page(s)
        self.assertEqual(preview["tables"], {"OP": "drawn", "Cost": "not drawn"})
        self.assertEqual([row[0] for row in drawn[0]], [self.TITLES[1], "CNY'000", "Shareholder", "Tenants", "Contractors", "Sundry creditors", "Total"])
        self.assertEqual(drawn[0][-1][1:], ["33,060", "35,005", "38,025"])
        self.assertEqual([p["code"] for p in preview["problems"] if p["code"].startswith("LAYOUT_")], [])
        for key in ("Cost", "OP"):                                                                 # with a table or without, the commentary is the checked text
            self.assertEqual(held[key], self.squash(s.report.sections[key].text()), key)

    def test_what_the_renderer_leaves_out_beside_a_table_is_said_and_is_in_the_agents_hands(self):
        """Beside a breakdown table it draws, the renderer prints a capped text above it and a capped one below. A commentary of 1,565
        characters came out as 945: the rest was on no slide, in no finding, and the deck's status did not change. The renderer is as it was;
        the slides are read back against the checked text, and what is not there is a layout problem like the others."""
        s = self.report()
        self.cost_of(s, 6)
        preview, out, drawn, held = self.page(s)
        checked = self.squash(s.report.sections["Cost"].text())
        self.assertEqual(len(drawn), 1)
        self.assertLess(len(held["Cost"]), len(checked) - 300)                                     # the case is in this deck
        said = [p for p in preview["problems"] if p["code"].startswith("LAYOUT_")]
        self.assertEqual([(p["code"], p["section"]) for p in said], [("LAYOUT_TEXT_NOT_AS_CHECKED", "Cost")])
        self.assertGreater(said[0]["characters_left_out"], 300)
        self.assertIn("hide the table", said[0]["message"])
        self.assertIn("LAYOUT_TEXT_NOT_AS_CHECKED", self.codes(out["delivery"]["findings"], "review"))
        again = self.tool(s, "submit_report")
        self.assertFalse(again["accepted"])
        self.assertEqual([(f["code"], f["section"]) for f in again["still_in_your_hands"] if f["code"].startswith("LAYOUT_")], [("LAYOUT_TEXT_NOT_AS_CHECKED", "Cost")])
        self.assertTrue(self.tool(s, "write_section", section="Cost", table="hide")["ok"])      # one of the two ways out the message names
        preview, out, drawn, held = self.page(s)
        self.assertEqual(([p["code"] for p in preview["problems"] if p["code"].startswith("LAYOUT_")], drawn), ([], []))
        self.assertEqual(held["Cost"], checked)

    def test_a_sign_or_a_point_a_figure_lost_or_was_given_is_text_not_as_checked(self):
        """The hand-over of 671045f, F09 and X2: only letters and digits were counted, so "-1.2%" printed "1.2%" and "CNY1.2 million" printed "CNY12 million"
        were the text as checked."""
        from fdd_utils.report.render import _left_out
        for checked, held, quoted in (("net -1.2% in all", "net 1.2% in all", "-1.2%"), ("net \u22121.2%", "net 1.2%", "\u22121.2%"), ("a loss of (1,025)", "a loss of 1,025", "(1,025"),
                                      ("a margin of 43.1%", "a margin of 43.1", "43.1%"), ("CNY1.2 million", "CNY12 million", "CNY1.2"), ("amount 120", "amount 12", "120"),
                                      ("60\u4e07\u5143", "60\u5143", ""), ("\u5f85\u6838\u5b9e", "\u5df2\u6838\u5b9e", ""), ("net 1.2%", "net -1.2%", "1.2%"), ("a loss of 1,025", "a loss of (1,025)", "1,025"),
                                      ("\u51c0\u989d-1.2\u4e07\u5143", "\u51c0\u989d1.2\u4e07\u5143", "-1.2"), ("-CNY1.2 million", "CNY1.2 million", "-CNY1.2")):
            gone, said = _left_out(checked, held)
            self.assertGreater(gone, 0, (checked, held))
            self.assertIn(quoted, said, (checked, held))
        for checked, held in (("All done.", "All done"), ("\u5df2\u6838\u5b9e\u3002", "\u5df2\u6838\u5b9e"), ("CNY1.2 million", "CNY1.2\nmillion"), ("\u4e00\u3001\u4e8c", "\u4e00\u4e8c"), ("one-off", "oneoff"),
                              ("(1.8%)", "(1.8%)"), ("(\u22121.8%)", "\uff08-1.8\uff05\uff09"), ("It ended in 2024. 5 leases ran on.", "It ended in 2024.\n5 leases ran on"), ("in 2023-24", "in 202324")):
            self.assertEqual(_left_out(checked, held), (0, ""), (checked, held))

    def test_a_sentence_the_renderer_takes_out_because_its_table_is_not_drawn_is_said(self):
        """The renderer takes "the breakdown is set out below" out of an account whose table it does not draw (the slide then read
        "...CNY3.19 million. ."): right for the page, and the text was no longer the paragraph Python checked, with nothing saying so."""
        s = self.report()
        usual = s.report.sections["OP"].paragraphs[0].text
        self.assertTrue(self.tool(s, "write_section", section="OP", paragraphs=[{"text": usual + " The breakdown is set out below."}])["ok"])
        preview, out, drawn, held = self.page(s)
        self.assertEqual(preview["tables"]["OP"], "not drawn")
        said = [p for p in preview["problems"] if p["code"] == "LAYOUT_TEXT_NOT_AS_CHECKED"]
        self.assertEqual([(p["section"], p["characters_left_out"]) for p in said], [("OP", 25)])
        self.assertIn('"The breakdown is set out below"', said[0]["message"])
        self.assertNotIn("setoutbelow", held["OP"])


    def test_a_table_that_fits_no_slot_with_its_commentary_is_said_not_drawn(self):
        """The packer refuses a table whose account, with the commentary it has, fits no slot: the commentary is then printed whole and the
        table is left out. That went to the log only. The deck-wide decision had kept the table, so the preview said "drawn" of a table
        that was on no slide, and an agent that had asked for it was not told."""
        s = self.report()
        self.cost_of(s, 9)
        preview, out, drawn, held = self.page(s)
        self.assertEqual(drawn, [])                                                               # the deck: no breakdown table
        self.assertTrue(preview["tables"]["Cost"].startswith("not drawn: with the commentary it has, the account and its table fit no slot"), preview["tables"])
        self.assertEqual(held["Cost"], self.squash(s.report.sections["Cost"].text()))             # and every word of the commentary
        self.assertEqual([p["code"] for p in preview["problems"] if p["code"].startswith("LAYOUT_")], [])   # left to the renderer, it is the renderer's choice
        self.cost_of(s, 9, table="show")                                                          # asked for, it is a problem in the agent's hands
        preview, out, drawn, held = self.page(s)
        said = [p for p in preview["problems"] if p["code"].startswith("LAYOUT_")]
        self.assertEqual(([(p["code"], p["section"]) for p in said], drawn), ([("LAYOUT_TABLE_NOT_DRAWN", "Cost")], []))
        self.assertIn("largest slot allows", said[0]["message"])
        self.assertIn("LAYOUT_TABLE_NOT_DRAWN", self.codes(out["delivery"]["findings"], "review"))
        self.cost_of(s, 2, table="show")                                                          # shortened as the message says: the table is back
        preview, out, drawn, held = self.page(s)
        self.assertEqual((preview["tables"]["Cost"], len(drawn), [p["code"] for p in preview["problems"] if p["code"].startswith("LAYOUT_")]), ("drawn", 1, []))

    def test_in_a_chinese_report_the_text_under_a_table_runs_on_under_the_name_alone_and_is_read_as_the_accounts(self):
        """Two things only a Chinese report showed. The text under a table that runs on to the next slot is headed by the account's name and
        the continuation mark alone (营业成本（续）), with no bullet: read as nobody's, it made a whole commentary look cut. And the accounts
        the packer works on are localised copies there, so what it decides has to come back by another way than the account itself."""
        s = self.report("Chn")
        self.cost_of(s, 9)
        preview, out, drawn, held = self.page(s)
        lines = [line.strip() for slide in deck_text(out["deck"]) for line in slide]
        self.assertIn(f"{deck_names(s)['Cost']['heading']}（续）", lines)                           # the case is in this deck
        self.assertEqual((preview["tables"]["Cost"], len(drawn)), ("drawn", 1))
        self.assertEqual(held["Cost"], self.squash(s.report.sections["Cost"].text()))
        self.assertEqual([p["code"] for p in preview["problems"] if p["code"].startswith("LAYOUT_")], [])
        self.cost_of(s, 11)                                                                       # past what the renderer keeps beside a table
        preview, out, drawn, held = self.page(s)
        checked = self.squash(s.report.sections["Cost"].text())
        self.assertEqual(len(drawn), 1)
        self.assertLess(len(held["Cost"]), len(checked))
        said = [p for p in preview["problems"] if p["code"].startswith("LAYOUT_")]
        self.assertEqual([(p["code"], p["section"]) for p in said], [("LAYOUT_TEXT_NOT_AS_CHECKED", "Cost")])
        self.assertLessEqual(said[0]["characters_left_out"], len(checked) - len(held["Cost"]))    # letters and digits of what is missing, no more
        self.cost_of(s, 12)                                                                       # and past what any slot holds with the table
        preview, out, drawn, held = self.page(s)
        self.assertEqual((drawn, preview["tables"]["Cost"][:10], held["Cost"]), ([], "not drawn:", self.squash(s.report.sections["Cost"].text())))


def product_template(session) -> str:
    from fdd_utils.report.render import resolve_template
    return resolve_template(session)[0]


if __name__ == "__main__":
    unittest.main()
