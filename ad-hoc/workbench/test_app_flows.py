"""The real app (fdd_app.py), driven through its single-file and batch views on a real workbook with a SCRIPTED writer. Zero tokens.

    FDD_FLOW_WORKBOOK=<a databook .xlsx> python ad-hoc/workbench/test_app_flows.py

Skipped without a workbook: name one in FDD_FLOW_WORKBOOK, or leave databook.xlsx in the repo folder. Proves that the page, the extraction,
the commentary run, the deck, the delivery banner and the batch loop (two entities, the ZIP and the combined deck) hold together after the
legacy pipeline was removed. Says nothing about how a model writes, how the page looks, or real PowerPoint.
"""
from __future__ import annotations

import os
import sys
import unittest
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

WORKBOOK = os.environ.get("FDD_FLOW_WORKBOOK") or str(ROOT / "databook.xlsx")
TEMPLATE = ROOT / "fdd_utils" / "template.pptx"


class Upload:
    def __init__(self, name: str, data: bytes):
        self.name, self.data, self.size = name, data, len(data)

    def getvalue(self) -> bytes:
        return self.data

    def read(self, *_a) -> bytes:
        return self.data


@unittest.skipUnless(os.path.exists(WORKBOOK) and TEMPLATE.exists(), "needs a databook (FDD_FLOW_WORKBOOK) and fdd_utils/template.pptx")
class Flows(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = Path(WORKBOOK).read_bytes()

    def app(self, uploads, run_for_state=None, batch_entity=None):
        import tempfile
        import streamlit as st
        from streamlit.testing.v1 import AppTest
        import fdd_utils.ui as ui
        from fdd_utils.ui import agent_run
        out = tempfile.TemporaryDirectory(prefix="app_flows_")
        self.addCleanup(out.cleanup)
        patches = [mock.patch.object(agent_run, "OUTPUT_DIR", Path(out.name)),         # the decks go to a folder this test throws away
                   mock.patch.object(st, "file_uploader", side_effect=lambda *a, **k: uploads if k.get("key") == "file_uploader" else None)]
        if run_for_state:
            patches.append(mock.patch.object(agent_run, "run_for_state", side_effect=run_for_state))
        if batch_entity:
            patches.append(mock.patch.object(ui, "batch_run_book_for_entity", side_effect=batch_entity))
        for p in patches:
            p.start()
            self.addCleanup(p.stop)
        return AppTest.from_file(str(ROOT / "fdd_app.py"), default_timeout=600)

    @staticmethod
    def scripted_work(path):
        import entity_trial
        from fdd_utils.agent import book as B
        return B.open_book(path, model=entity_trial.ScriptedWriter("flash"), model_name="scripted")

    def test_single_file_process_then_the_commentary_run_then_the_deck_and_the_banner(self):
        from fdd_utils.agent import book as B
        from fdd_utils.ui import agent_run

        def scripted_run(session_state, *, progress_callback=None):
            work = self.scripted_work(session_state.get("temp_path"))
            return B.run_book(work, issues_dir=None, out_path=agent_run.deck_out_path("single"),
                              on_account=lambda key, turn: progress_callback and progress_callback(1, 1, key))
        at = self.app([Upload("databook.xlsx", self.data)], run_for_state=scripted_run)
        at.run()
        self.assertFalse(at.exception, at.exception)
        at.text_input[0].set_value("HN").run()
        next(b for b in at.button if "Process Data" in b.label).click().run()
        self.assertFalse(at.exception, [e.value[:300] for e in at.exception])
        # processing the file starts the comments by itself (no OK), and the page that is left is one review: the tabs, the chat, and Download in the bar
        self.assertIsNotNone(at.session_state["ai_results"], "the commentary was written without anybody saying OK")
        self.assertTrue(at.session_state["ws_stmt"] in ("BS", "IS", "Other"), "the statement of the account that is open")
        self.assertEqual(len(at.chat_input), 1, "one chat with the agent, across the accounts")
        self.assertEqual([r.label for r in at.radio if "Language" in str(r.label)], [], "no language selector after processing")
        self.assertFalse(any("Process Data took" in c.value for c in at.caption), "nor how long processing took")
        self.assertFalse(any("Detected" in s.value for s in at.success), "nor the detected-language line")
        self.assertFalse([e for e in at.expander if "Manual" in str(e.label)], "nor the manual mapping")
        self.assertEqual([e.value[:120] for e in list(at.error) + list(at.warning) + list(at.info) if "DELIVERY" in e.value], [],
                         "no line over the page about the delivery before the deck is made: the accounts carry it")
        from fdd_utils.ui import deck_job as DJ
        holder, work = at.session_state[DJ.HOLDER], at.session_state["agent_work"]
        job, why = DJ.request(holder, work, {})                     # what one click on Download does on the page's thread (the download's own thread takes the file)
        self.assertIsNotNone(job, why)
        self.assertTrue(DJ.deliver(holder, work, {}).startswith(b"PK"))
        at.run()
        self.assertFalse(at.exception, [e.value[:300] for e in at.exception])
        state = at.session_state
        written = [k for k in (state["ai_results"] or {}) if not str(k).startswith("__")]
        self.assertTrue(written, "the commentary the run wrote is filed where the tabs read it")
        self.assertTrue(state["pptx_ready"] and len(state["pptx_download_data"]) > 10_000, "the deck is ready as bytes")
        self.assertEqual(type(state["agent_work"]).__name__, "WorkSession")
        self.assertIn(state["delivery_decision"]["status"], ("ready", "review_required", "blocked"))
        accounts = [k for k in state["agent_work"].source.contracts if k in state["agent_work"].source.dfs]
        from fdd_utils.ui import review_flow as RF
        chosen = [name for name, items in RF._statements(state["agent_work"], accounts)]
        by_statement = dict(RF._statements(state["agent_work"], accounts))
        if len(chosen) > 1:
            self.assertEqual([RF._unmarked(o) for o in at.radio(key="ws_stmt").options], chosen, "the statements of the book, the first layer")
        row = at.radio(key=f"ws_acct_{at.session_state['ws_stmt']}")
        self.assertEqual([RF._unmarked(o) for o in row.options], by_statement[at.session_state["ws_stmt"]], "that statement's accounts, the second")
        self.assertIn(row.value, accounts, "and the account that is open")
        self.assertTrue(chosen)
        self.assertEqual([b.key for b in at.button if b.key == "ws_ok"], [], "no Make the deck in the chat")
        self.assertEqual(len([1 for b in at.get("download_button")] + [1 for b in at.button if b.label == "Download"]), 1, "one Download on the page")
        calls = state["agent_work"].model_calls
        at.run()
        self.assertEqual(state["agent_work"].model_calls, calls, "a click on the page writes nothing again")

    def test_the_language_stands_under_the_financials_sheet_beside_the_entity_name_and_not_in_an_expander(self):
        """2026-12-11: the language was inside the Advanced expander, collapsed. It is drawn on the line of the entity name box, in the other half."""
        at = self.app([Upload("databook.xlsx", self.data)])
        at.run()
        self.assertFalse(at.exception, [e.value[:300] for e in at.exception])

        def path_to(node, wanted, trail=()):
            """The chain of blocks from the page down to the element `wanted` (None when it is not under `node`)."""
            for child in getattr(node, "children", {}).values():
                here = trail + ((child,) if hasattr(child, "children") else ())
                if child is wanted:
                    return trail
                found = path_to(child, wanted, here)
                if found is not None:
                    return found
            return None
        name_box = at.text_input(key="entity_text_input")
        language = next(r for r in at.radio if "Language" in str(r.label))
        sheet_box = at.selectbox(key="sheet_select")
        name_trail, language_trail, sheet_trail = (path_to(at.main, w) for w in (name_box, language, sheet_box))
        self.assertIsNotNone(language_trail, "the language radio is on the page")
        self.assertFalse([b for b in language_trail if b.type == "expander"], "not inside a collapsed expander")

        def first(trail, kind):
            return next(b for b in trail if b.type == kind)
        self.assertIs(first(name_trail, "flex_container"), first(language_trail, "flex_container"), "in the row of the entity name box")
        self.assertIsNot(first(name_trail, "column"), first(language_trail, "column"), "in the other half of that row")
        rows = [b for b in at.main.children.values() if getattr(b, "type", "") == "flex_container"]
        self.assertEqual([rows.index(first(t, "flex_container")) for t in (sheet_trail, language_trail)], [1, 2],
                         "the row of the Financials sheet, then the row with the name and the language")

    def test_the_language_row_has_no_detected_note_and_the_radio_is_on_the_detected_language(self):
        """2026-12-11 (the owner's note): the radio is preselected from the detection and says nothing more; a person who sees the other language changes it."""
        at = self.app([Upload("databook.xlsx", self.data)])
        at.run()
        self.assertFalse(at.exception, [e.value[:300] for e in at.exception])
        self.assertFalse([c.value for c in list(at.caption) + list(at.success) + list(at.info) if "Detected" in str(c.value)], "no detected-language note")
        detected = at.session_state["detected_language_preview"]
        self.assertTrue(detected, "the databook was read for its language before Process")
        self.assertEqual(at.session_state["language"], "Chn" if str(detected).strip() in ("Chi", "Chn", "chinese", "Chinese") else "Eng",
                         "the radio is preselected from the detection")

    def test_a_run_that_fails_is_shown_over_the_tabs_with_try_again_and_a_click_does_not_pay_for_it_twice(self):
        calls = []

        def boom(session_state, *, progress_callback=None):
            calls.append(1)
            raise ValueError("the model refused (test)")
        at = self.app([Upload("databook.xlsx", self.data)], run_for_state=boom)
        at.run()
        at.text_input[0].set_value("HN").run()
        next(b for b in at.button if "Process Data" in b.label).click().run()
        self.assertEqual(len(calls), 1)
        self.assertTrue(any("did not produce commentary" in e.value and "refused (test)" in e.value for e in at.error), [e.value for e in at.error])
        self.assertTrue(any("ValueError" in c.value for c in at.code), "the traceback is there to be pasted")
        self.assertFalse(any("Writing the comments" in i.value for i in at.info), "the line that says it is writing is not left over the error")
        self.assertGreaterEqual(len(at.radio), 1, "the account can be chosen and the page shows what was read")
        self.assertEqual(len(at.chat_input), 0, "and there is no agent before there are comments")
        # 2026-12-09: the account's own table (示意性调整后) is what is open, the workbook's tab is the Raw Excel switch over it
        self.assertTrue(any("示意性调整后" in str(c.value) for c in at.caption), "the account's table shows what was read")
        self.assertTrue(any(t.key == "ws_raw_excel" for t in at.toggle) or any(c.key == "ws_raw_excel" for c in at.checkbox),
                        "and the workbook's tab is one switch away")
        at.run()
        self.assertEqual(len(calls), 1, "a click on the page does not start it again")
        at.button(key="book_retry").click().run()
        self.assertEqual(len(calls), 2, "Try again does")

    def test_batch_two_entities_go_through_extraction_the_agent_the_zip_and_the_combined_deck(self):
        from fdd_utils.ui import agent_run
        import fdd_utils.ui as ui
        from fdd_utils.agent import book as B
        from fdd_utils.agent.workspace import WorkSession
        import entity_trial
        real = agent_run.run_for_entity
        seen = []

        def scripted_entity(*, extracted, model_type="local", model_name=None, progress_callback=None):
            seen.append(extracted["_internal"]["entity_name"])
            with mock.patch.object(B, "open_book", side_effect=lambda path, **kw: WorkSession.open(path, model=entity_trial.ScriptedWriter("flash"), model_name="scripted")):
                return real(extracted=extracted, model_type=model_type, model_name=model_name, progress_callback=progress_callback)
        at = self.app([Upload("Entity One.xlsx", self.data), Upload("Entity Two.xlsx", self.data)], batch_entity=scripted_entity)
        at.run()
        self.assertFalse(at.exception, at.exception)
        for field in at.text_input:
            if field.label == "Entity name" and not field.value:
                field.set_value("Ent " + field.key[-3:])
        at.run()
        at.button(key="batch_start").click().run()
        self.assertFalse(at.exception, [e.value[:300] for e in at.exception])
        state = at.session_state
        self.assertTrue(state["batch_processing_done"])
        self.assertEqual(len(seen), 2)
        self.assertEqual(state["batch_failed_entities"], [])
        self.assertGreater(len(state["batch_zip_data"]), 10_000)
        self.assertTrue(state["batch_combined_pptx"], "two decks are merged into one")


def tiny_workbook(extra_cells: int = 0) -> bytes:
    """A workbook of a few cells: enough for the page to open it, nothing a model could write about."""
    import io
    import openpyxl
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["item", 2024, 2025])
    sheet.append(["revenue", 1, 2])
    for n in range(extra_cells):
        sheet.append([f"line {n}", n, n])
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


class UploadsOfOneFile(unittest.TestCase):
    """The same databook twice in the uploader (2026-12-21, a company run). The batch page keys each file's widgets by name and size, and two files of one key
    stopped it on StreamlitWidgetAlreadyInstantiatedError. A workbook of a few cells, no model, no template: only the page runs, so this needs no databook."""

    def page(self, uploads):
        import streamlit as st
        from streamlit.testing.v1 import AppTest
        patch = mock.patch.object(st, "file_uploader", side_effect=lambda *a, **k: uploads if k.get("key") == "file_uploader" else None)
        patch.start()
        self.addCleanup(patch.stop)
        return AppTest.from_file(str(ROOT / "fdd_app.py"), default_timeout=120).run()

    @staticmethod
    def entity_boxes(at):
        return [t for t in at.text_input if t.label == "Entity name"]

    def test_the_same_file_twice_is_one_file_and_the_page_is_the_single_file_page(self):
        data = tiny_workbook()
        at = self.page([Upload("Book.xlsx", data), Upload("Book.xlsx", data)])
        self.assertFalse(at.exception, [e.value[:200] for e in at.exception])
        self.assertFalse(at.session_state["batch_mode"], "one file is left, so the page is the single-file one")
        self.assertTrue(any(c.value.startswith("Ignored a repeat of Book.xlsx") for c in at.sidebar.caption), [c.value for c in at.sidebar.caption])

    def test_files_that_differ_in_name_or_in_size_are_still_two_entities(self):
        for uploads in ([Upload("Book A.xlsx", tiny_workbook()), Upload("Book B.xlsx", tiny_workbook())],
                        [Upload("Book.xlsx", tiny_workbook()), Upload("Book.xlsx", tiny_workbook(extra_cells=3))]):
            with self.subTest(names=[u.name for u in uploads], sizes=[u.size for u in uploads]):
                at = self.page(uploads)
                self.assertFalse(at.exception, [e.value[:200] for e in at.exception])
                self.assertTrue(at.session_state["batch_mode"])
                self.assertEqual(len(self.entity_boxes(at)), 2)
                self.assertFalse(any(c.value.startswith("Ignored a repeat") for c in at.sidebar.caption))


if __name__ == "__main__":
    unittest.main()
