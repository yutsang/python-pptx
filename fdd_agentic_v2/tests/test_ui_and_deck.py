"""D. The page a person uses and the deck it gives.

The page is driven with Streamlit's own test harness (AppTest), through fdd_app.py as it ships: upload, entity and sheet, model, language,
the NAV and QoE tick, Process Data, the steps of the review, a remark, a rewrite of one section, the deck. FDD_AGENTIC_SYNC=1 makes the run
happen inside the click, so a test sees the page after it. The deck is opened with python-pptx and with the product's own inspector.

What these cannot show: where real PowerPoint breaks the lines, and the company's own template. Both need the company's machine."""
from __future__ import annotations

import json
import os
import unittest
from pathlib import Path

from tests import analysts as A
from tests.support import BLUE, ORANGE, RED, ROOT, OfflineCase, deck_tables, deck_text, run_colours

from fdd_agentic import offline, product
from fdd_agentic.report.render import deck_names
from fdd_agentic.runtime.budget import Budget
from fdd_agentic.runtime.scripted import DemoAnalyst

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class PageCase(OfflineCase):
    def setUp(self) -> None:
        super().setUp()
        os.environ["FDD_AGENTIC_SYNC"] = "1"

    def page(self):
        from streamlit.testing.v1 import AppTest
        at = AppTest.from_file(str(ROOT / "fdd_app.py"), default_timeout=300)
        return self.draw(at)

    def draw(self, at):
        at.run()
        self.assertFalse(at.exception, [str(e.value)[:600] for e in at.exception])
        return at

    def press(self, at, key: str):
        at.button(key=key).click()
        return self.draw(at)

    @staticmethod
    def said(at, kind: str) -> str:
        """Everything the page says in one kind of box (error, warning, info, success), sidebar included."""
        return " | ".join(str(e.value) for e in getattr(at, kind))

    def written_report(self, **options):
        """A report the demo analyst wrote, saved in this test's data folder (what the page lists under Saved reports)."""
        session = self.session(**options)
        self.assertEqual(self.run_agent(session, DemoAnalyst())["status"], "submitted")
        return session

    def uploaded(self, at, path: str, name: str = ""):
        """`path` put in place as an upload puts it (the harness of an older Streamlit cannot upload a file)."""
        at.session_state["temp_path"], at.session_state["uploaded_filename"] = str(path), name or os.path.basename(str(path))
        return self.draw(at)

    def open_saved(self, at, session):
        at.selectbox(key="saved_pick").select(session.id)
        return self.press(self.draw(at), "saved_open")


class Page(PageCase):
    def test_an_uploaded_databook_becomes_a_report_and_a_deck(self):
        at = self.page()
        self.assertIn("Please upload a databook file to begin", self.said(at, "warning"))
        self.assertIn("Upload a databook, set entity name and sheet", self.said(at, "info"))
        models = at.selectbox[0]
        self.assertIn(product.OFFLINE_DEMO_LABEL, list(models.options))
        self.assertEqual(models.value, product.OFFLINE_DEMO)                                   # no provider is configured here: a new report starts on the offline analyst
        self.assertTrue(all("not configured" in label for label in models.options if label != product.OFFLINE_DEMO_LABEL))
        if not hasattr(at, "file_uploader"):
            self.skipTest("this Streamlit's test harness cannot upload a file")
        data = Path(self.book("Harbour Ridge databook.xlsx")).read_bytes()
        at.file_uploader(key="file_uploader").set_value(("Harbour Ridge databook.xlsx", data, XLSX))
        self.draw(at)
        self.assertIn("File loaded: Harbour Ridge databook.xlsx", self.said(at, "success"))
        self.assertEqual(at.selectbox(key="sheet_select").value, "Financials")
        self.assertEqual(at.text_input(key="entity_text_input").value, "Harbour Ridge Logistics")
        self.assertEqual(next(r for r in at.radio if r.label == "🌐 Language").value, "Eng")
        self.assertTrue(next(c for c in at.checkbox if c.label == "inc NAV&QoE").value)
        self.assertIn("the offline scripted analyst: no model is called", self.said(at, "info"))
        self.press(at, "process_data_main")
        session = at.session_state["report"]
        self.assertEqual(session.outcome["status"], "submitted")
        self.assertTrue(all(s.dealt_with() for s in session.report.sections.values()))
        self.assertTrue(any(s.kind == "bridge" for s in session.report.sections.values()))
        deck = at.session_state["deck"]
        self.assertEqual((deck["status"], deck.get("error")), ("review_required", None))
        self.assertTrue(deck["name"].endswith("_REVIEW.pptx"), deck["name"])
        self.assertEqual(deck["data"][:2], b"PK")
        self.assertEqual(at.download_button(key="ws_bar_download").label if hasattr(at, "download_button") else "Download", "Download")
        steps = next(r for r in at.radio if r.label == "Step")
        self.assertEqual(list(steps.options), ["Financials", "Supporting", "Comments", "NAV & QoE", "Review"])
        for step in ("1", "2", "3", "5", "6"):
            next(r for r in at.radio if r.label == "Step").set_value(step)
            self.draw(at)
        self.assertTrue(len(at.dataframe) >= 1)                                                # the review lists what a person should read
        self.assertIn("The agent's own note at hand-over", self.said(at, "info"))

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
        self.assertEqual(list(next(r for r in at.radio if r.label == "Step").options), ["Financials", "Supporting", "Comments", "Review"])
        from pptx import Presentation
        import io
        self.assertEqual(len(Presentation(io.BytesIO(at.session_state["deck"]["data"])).slides), 2)

    def test_a_saved_report_is_opened_and_exported_with_no_model(self):
        session = self.written_report()
        runs, trace = len(session.runs), len(session.trace)
        at = self.open_saved(self.page(), session)
        opened = at.session_state["report"]
        self.assertEqual(opened.id, session.id)
        deck = at.session_state["deck"] if "deck" in at.session_state else None                # an older harness' state has no .get
        self.assertFalse((deck or {}).get("data"))
        self.press(at, "make_deck")
        deck = at.session_state["deck"]
        self.assertEqual(deck["status"], "review_required")
        self.assertEqual((len(opened.runs), len(opened.trace)), (runs, trace))                 # nothing was written and no model was asked
        self.assertEqual(offline.attempts(), 0)

    def test_a_remark_a_flag_and_a_rewrite_of_one_section(self):
        session = self.written_report()
        at = self.open_saved(self.page(), session)
        opened = at.session_state["report"]
        before = self.snapshot(opened)
        next(r for r in at.radio if r.label == "Step").set_value("3")
        self.draw(at)
        next(r for r in at.radio if r.label == "Account").set_value("AR")
        self.draw(at)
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

    def test_text_a_person_types_is_kept_and_marked_when_its_figure_is_not_in_the_evidence(self):
        session = self.written_report()
        at = self.open_saved(self.page(), session)
        opened = at.session_state["report"]
        next(r for r in at.radio if r.label == "Step").set_value("3")
        self.draw(at)
        next(r for r in at.radio if r.label == "Account").set_value("Cash")
        self.draw(at)
        at.text_area(key="remark_Cash").set_value("Cash included CNY2.00 million held in escrow for the retention.")
        self.draw(at)
        self.press(at, "typed_Cash")
        typed = [p for p in opened.report.sections["Cash"].paragraphs if p.by == "person"]
        self.assertEqual([p.rendered for p in typed], ["Cash included CNY2.00 million held in escrow for the retention."])
        self.assertEqual([m["code"] for m in typed[0].marks if m["severity"] == "review"], ["UNTRACED_FIGURE"])
        self.press(at, "make_deck")
        deck = at.session_state["deck"]
        path = self.tmp / "typed.pptx"
        path.write_bytes(deck["data"])
        self.assertEqual([c["rgb"] for c in run_colours(str(path)) if "escrow" in c["text"]], [ORANGE])

    def test_a_run_that_stopped_is_said_so_and_goes_on_from_the_page(self):
        session = self.session()
        stopped = self.run_agent(session, DemoAnalyst(), budget=Budget(model_calls=6))
        self.assertEqual(stopped["status"], "budget")
        at = self.open_saved(self.page(), session)
        self.assertIn("The agent did not hand the report over (budget", self.said(at, "warning"))
        next(r for r in at.radio if r.label == "Step").set_value("6")
        self.draw(at)
        self.press(at, "continue_run")
        opened = at.session_state["report"]
        self.assertEqual(opened.outcome["status"], "submitted")
        self.assertEqual([r["status"] for r in opened.runs], ["budget", "submitted"])
        self.assertNotIn("did not hand the report over", self.said(at, "warning"))

    def entity_box(self, at) -> str:
        return str(next(t for t in at.text_input if t.key == "entity_text_input").value or "")

    def test_the_entity_is_filled_in_from_the_workbook_or_from_the_files_name(self):
        """2026-12-22, the owner on the first run: the entity name was no longer found by itself. With one entity in the workbook the box was
        filled; with none, or with several, it was left empty, and the name the first product read off the file was not offered."""
        from fdd_agentic.demo.databook import ENTITY, OTHER_ENTITY
        at = self.uploaded(self.page(), self.book())                                            # one entity in the workbook
        self.assertEqual(self.entity_box(at), ENTITY)
        two = self.book("two.xlsx", edits={("AP", "B2"): f"Accounts payable - {OTHER_ENTITY}"})  # one tab titled for a second entity
        at = self.uploaded(self.page(), two, "Project Alder_databook_final.xlsx")
        options = list(next(s for s in at.selectbox if s.key == "entity_dropdown").options)
        self.assertTrue({ENTITY, OTHER_ENTITY, "Alder"} <= set(options), options)               # the file's own name is offered beside the workbook's
        self.assertEqual(self.entity_box(at), options[1])                                       # several: the first is filled in, and the page says to check it
        self.assertIn("entities were found", " ".join(str(c.value) for c in at.caption))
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

    def test_what_is_not_a_databook_is_refused_on_the_page(self):
        at = self.page()
        self.press(at, "process_data_main")
        self.assertIn("Please upload a file first", self.said(at, "error"))
        if not hasattr(at, "file_uploader"):
            self.skipTest("this Streamlit's test harness cannot upload a file")
        at.file_uploader(key="file_uploader").set_value(("notes.txt", b"not a workbook", "text/plain"))
        self.draw(at)
        self.assertIn("Please upload an Excel workbook", self.said(at, "error"))
        at.file_uploader(key="file_uploader").set_value(("broken.xlsx", b"this is not a zip archive", XLSX))
        self.draw(at)
        self.assertIn("could not be read as a workbook", self.said(at, "error"))
        # what the page showed is written down, to be read back with `fdd_agent.py review` after the page has moved on
        self.assertEqual([row["where"] for row in product.page_errors()], ["reading the workbook's sheets"])
        self.press(at, "process_data_main")
        self.assertNotIn("report", at.session_state)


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

    def test_an_account_the_agent_wrote_is_printed_whatever_the_renderers_balance_test_says(self):
        """Measured on a real databook: an admitted account whose contract held 29 non-zero component facts was left out of the deck, because the
        frame's own flags (any_period_nonzero_by_description) held one description and it read False. The first product dropped such an account
        after its commentary had been paid for. Here what is worth a paragraph is the agent's decision (leave_section is how it says no), so an
        account that has a section is named to the agent and printed when written."""
        from fdd_agentic.report.render import deck_names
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

    def tabled(self, total: str = "Total") -> str:
        edits = {}
        for tab, title, heads, rows, totals in (("Cost", self.TITLES[0], ("FY22", "FY23", "9M24"), self.COST, (6920, 7045, 6055)),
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
    from fdd_agentic.report.render import resolve_template
    return resolve_template(session)[0]


if __name__ == "__main__":
    unittest.main()
