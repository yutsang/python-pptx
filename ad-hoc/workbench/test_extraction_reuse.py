"""A workbook read for the page is not read a second time for the run that follows (2026-12-08, the speed work order, item A).

    python ad-hoc/workbench/test_extraction_reuse.py

Before: Process Data read the file (8.3 s on a real book), then the whole-book run read it again before its first account (8.5 s),
and in a batch the second phase read each entity again. Now the page files a private copy of its reading with a key of what the
reading depends on (workbook.entity.extraction_key), and SourceSession.load takes it when its own arguments give the same key.
The key tests need no workbook; the handover tests use FDD_FLOW_WORKBOOK or databook.xlsx in the repo folder and are skipped without one.
"""
from __future__ import annotations

import copy
import hashlib
import json
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT))

from fdd_utils.workbook.entity import extraction_key  # noqa: E402

WORKBOOK = os.environ.get("FDD_FLOW_WORKBOOK") or str(ROOT / "databook.xlsx")


class Files:
    def __init__(self):
        self.dir = tempfile.TemporaryDirectory(prefix="extraction_key_")

    def make(self, name: str, data: bytes) -> str:
        path = Path(self.dir.name) / name
        path.write_bytes(data)
        return str(path)


class Key(unittest.TestCase):
    def setUp(self):
        self.files = Files()
        self.addCleanup(self.files.dir.cleanup)
        self.book = self.files.make("book.xlsx", b"workbook bytes")
        self.rollup = self.files.make("rollup.xlsx", b"roll-up bytes")

    def key(self, **changes) -> str:
        args = dict(temp_path=self.book, entity_name="Entity A", selected_sheet="Financials", financials_from=None, financials_sheet=None,
                    mapping_overrides=None, layout_overrides=None)
        args.update(changes)
        return extraction_key(**args)

    def test_the_same_arguments_give_the_same_key_and_it_is_not_empty(self):
        self.assertTrue(self.key())
        self.assertEqual(self.key(), self.key())

    def test_what_the_reading_depends_on_changes_the_key(self):
        base = self.key()
        for name, changes in {
            "entity": dict(entity_name="Entity B"),
            "the sheet the statements are read from": dict(selected_sheet="Summary"),
            "no sheet at all (no Financials is read)": dict(selected_sheet=None),
            "a person's mapping": dict(mapping_overrides={"Cash": "货币资金"}),
            "a person's layout": dict(layout_overrides={"AR": {"item_col": "C", "category_col": "B"}}),
            "a roll-up as the Financials source": dict(financials_from=self.rollup, financials_sheet="Sheet1"),
        }.items():
            with self.subTest(name):
                self.assertNotEqual(self.key(**changes), base)

    def test_a_workbook_saved_since_is_another_reading(self):
        before = self.key()
        Path(self.book).write_bytes(b"workbook bytes, saved again")
        self.assertNotEqual(self.key(), before)
        rolled = self.key(financials_from=self.rollup, financials_sheet="Sheet1")
        Path(self.rollup).write_bytes(b"roll-up bytes, saved again")
        self.assertNotEqual(self.key(financials_from=self.rollup, financials_sheet="Sheet1"), rolled)

    def test_with_a_roll_up_the_sheet_of_the_own_file_is_not_read_so_it_does_not_decide_the_key(self):
        # flow.py reads the statements from financials_sheet when a roll-up is given and only then; the page and the run may name the own sheet differently
        a = self.key(selected_sheet="Financials", financials_from=self.rollup, financials_sheet="Sheet1")
        b = self.key(selected_sheet=None, financials_from=self.rollup, financials_sheet="Sheet1")
        self.assertEqual(a, b)
        self.assertNotEqual(a, self.key(selected_sheet=None, financials_from=self.rollup, financials_sheet="Sheet2"))

    def test_a_file_that_cannot_be_read_gives_no_key_so_nothing_is_reused(self):
        self.assertEqual(self.key(temp_path=str(Path(self.files.dir.name) / "missing.xlsx")), "")


class Page(unittest.TestCase):
    """What the page files and what the run takes, with no workbook: the run's opening of the book is replaced."""

    def test_the_page_files_a_private_copy_and_the_run_takes_it_once(self):
        from fdd_utils.ui import agent_run
        state = {"dfs": {"Cash": [1, 2, 3]}, "language": "Chi"}
        page = {"temp_path": "book.xlsx", "entity_name": "Entity A", "selected_sheet": "Financials", "language": "Chn"}
        agent_run.remember_extraction(page, state, "key-1")
        state["dfs"]["Cash"].append(4)                            # the page shows and may change what it took
        self.assertEqual(page[agent_run.EXTRACTION_KEY]["state"]["dfs"]["Cash"], [1, 2, 3])
        seen = []

        def open_book(*args, **kwargs):
            seen.append(kwargs.get("extraction"))
            raise RuntimeError("stop here")

        with mock.patch("fdd_utils.agent.book.open_book", side_effect=open_book):
            for _ in range(2):
                with self.assertRaises(RuntimeError):
                    agent_run.run_for_state(page)
        self.assertEqual(seen[0], {"key": "key-1", "state": {"dfs": {"Cash": [1, 2, 3]}, "language": "Chi"}})
        self.assertIsNone(seen[1], "a second try reads the workbook; it never meets frames the first run changed")

    def test_no_key_files_nothing(self):
        from fdd_utils.ui import agent_run
        page = {}
        agent_run.remember_extraction(page, {"dfs": {}}, "")
        self.assertIsNone(page[agent_run.EXTRACTION_KEY])

    def test_a_new_upload_clears_what_was_filed(self):
        from fdd_utils.ui import agent_run, state as ui_state
        self.assertIn(agent_run.EXTRACTION_KEY, ui_state.DEFAULT_SESSION_STATE)
        self.assertIn(agent_run.EXTRACTION_KEY, ui_state.RESET_SESSION_KEYS)


@unittest.skipUnless(os.path.exists(WORKBOOK), "needs a databook (FDD_FLOW_WORKBOOK) or databook.xlsx in the repo folder")
class Handover(unittest.TestCase):
    """The workbook is really read twice for the whole class (one reading to hand over, one fresh load to compare with); the other
    tests count the reads a load makes and answer them with a copy of that reading, so they stay quick."""

    @classmethod
    def setUpClass(cls):
        import warnings
        warnings.filterwarnings("ignore")
        from fdd_utils.agent.session import SourceSession, find_financials_sheet
        from fdd_utils.workbook import process_workbook_data
        cls.sheet = find_financials_sheet(WORKBOOK)
        cls.args = dict(temp_path=WORKBOOK, entity_name="", selected_sheet=cls.sheet, mapping_overrides=None, layout_overrides=None,
                        financials_from=None, financials_sheet=None)
        cls.key = extraction_key(**cls.args)
        cls.state = process_workbook_data(**cls.args)
        cls.fresh_contracts = cls.contracts_of(SourceSession.load(WORKBOOK))

    @staticmethod
    def contracts_of(session) -> str:
        return hashlib.sha256(json.dumps({k: c.to_dict() for k, c in session.contracts.items()}, sort_keys=True, default=str).encode()).hexdigest()

    def handed(self, **key_args):
        """What the page files: a private copy of the reading and the key of the arguments it was made with."""
        key = extraction_key(**dict(self.args, **key_args)) if key_args else self.key
        return {"key": key, "state": copy.deepcopy(self.state)}

    def counted(self):
        """process_workbook_data as batch_extract_entity_data calls it: each call is counted and answered with a copy of the class's reading."""
        import fdd_utils.workbook as wb
        calls = []

        def counting(**kwargs):
            calls.append(kwargs)
            return copy.deepcopy(self.state)

        patch = mock.patch.object(wb, "process_workbook_data", side_effect=counting)
        patch.start()
        self.addCleanup(patch.stop)
        return calls

    def test_a_matching_reading_is_used_with_no_second_read_and_the_contracts_are_those_of_a_fresh_read(self):
        from fdd_utils.agent.session import SourceSession
        calls = self.counted()
        session = SourceSession.load(WORKBOOK, extraction=self.handed())
        self.assertEqual(calls, [])
        self.assertTrue(session.extraction_reused)
        self.assertEqual(self.contracts_of(session), self.fresh_contracts)

    def test_a_reading_made_for_other_arguments_is_not_used(self):
        from fdd_utils.agent.session import SourceSession
        for name, kwargs in {"entity": dict(entity="Another entity"), "mapping": dict(mapping_overrides={"Cash": "货币资金"})}.items():
            with self.subTest(name):
                calls = self.counted()
                session = SourceSession.load(WORKBOOK, extraction=self.handed(), **kwargs)
                self.assertFalse(session.extraction_reused)
                self.assertEqual(len(calls), 1)

    def test_a_workbook_saved_between_the_reading_and_the_run_is_read_again(self):
        from fdd_utils.agent.session import SourceSession
        with tempfile.TemporaryDirectory() as tmp:
            book = str(Path(tmp) / "book.xlsx")
            shutil.copy(WORKBOOK, book)
            handed = {"key": extraction_key(**dict(self.args, temp_path=book)), "state": copy.deepcopy(self.state)}
            calls = self.counted()
            self.assertTrue(SourceSession.load(book, extraction=dict(handed, state=copy.deepcopy(handed["state"]))).extraction_reused)
            self.assertEqual(calls, [])
            with open(book, "ab") as handle:                      # the file is no longer the one that was read
                handle.write(b"\0")
            session = SourceSession.load(book, extraction=handed)
        self.assertFalse(session.extraction_reused)
        self.assertEqual(len(calls), 1)

    def test_a_handed_reading_without_a_key_or_a_state_is_not_used(self):
        from fdd_utils.agent.session import SourceSession
        calls = self.counted()
        for bad in ({"key": "", "state": copy.deepcopy(self.state)}, {"state": copy.deepcopy(self.state)}, {"key": self.key, "state": None}, {}):
            self.assertFalse(SourceSession.load(WORKBOOK, extraction=bad).extraction_reused)
        self.assertEqual(len(calls), 4)

    def test_a_refresh_reads_the_workbook_again_and_says_so(self):
        from fdd_utils.agent.session import SourceSession
        calls = self.counted()
        session = SourceSession.load(WORKBOOK, extraction=self.handed())
        self.assertTrue(session.extraction_reused)
        session.refresh()
        self.assertEqual(len(calls), 1)
        self.assertFalse(session.extraction_reused)

    def test_a_batch_entity_is_read_once_across_its_two_phases_and_the_first_phase_keeps_its_frames(self):
        from fdd_utils.agent import book as B
        from fdd_utils.ui import agent_run
        from fdd_utils.workbook.entity import batch_extract_entity_data
        calls = self.counted()
        extracted = batch_extract_entity_data(temp_path=WORKBOOK, entity_name="", selected_sheet=self.sheet)
        self.assertEqual(extracted["status"], "ok")
        self.assertEqual(extracted["_internal"]["extraction_key"], self.key)
        frames_before = {k: id(v) for k, v in extracted["_internal"]["raw_state"]["dfs"].items()}
        opened = []
        real_open = B.open_book

        def open_book(*args, **kwargs):
            work = real_open(*args, **kwargs)
            opened.append((work, kwargs.get("extraction")))
            return work

        class Stopped:
            deck_path, stopped, first_error, error, finished, delivery, issue_cases = "", "test", "", {}, [], {}, 0

        with mock.patch.object(B, "open_book", side_effect=open_book), mock.patch.object(agent_run, "_run", return_value=Stopped()):
            agent_run.run_for_entity(extracted=extracted)
        self.assertEqual(len(calls), 1, "the workbook was read once for both phases")
        work, handed = opened[0]
        self.assertTrue(work.source.extraction_reused)
        self.assertIsNot(handed["state"], extracted["_internal"]["raw_state"])
        self.assertEqual({k: id(v) for k, v in extracted["_internal"]["raw_state"]["dfs"].items()}, frames_before)
        for key, df in work.source.dfs.items():                 # the run works on frames of its own: the batch view's are not touched
            self.assertIsNot(df, extracted["_internal"]["raw_state"]["dfs"][key])


TEMPLATE = ROOT / "fdd_utils" / "template.pptx"


class Upload:
    def __init__(self, name: str, data: bytes):
        self.name, self.data, self.size = name, data, len(data)

    def getvalue(self) -> bytes:
        return self.data

    def read(self, *_a) -> bytes:
        return self.data


@unittest.skipUnless(os.path.exists(WORKBOOK) and TEMPLATE.exists(), "needs a databook (FDD_FLOW_WORKBOOK) and fdd_utils/template.pptx")
class PageRun(unittest.TestCase):
    def test_processing_a_file_reads_it_once_and_the_run_that_follows_is_handed_that_reading(self):
        """The real page (fdd_app.py) and the real run_for_state, with a scripted writer (no model). What the scripted writer then
        writes is not the question; the question is whether the workbook was read again before the run's first account."""
        import time
        import warnings
        import streamlit as st
        from streamlit.testing.v1 import AppTest
        import entity_trial
        import fdd_utils.workbook as wbm
        from fdd_utils.agent import book as B
        from fdd_utils.ui import agent_run
        warnings.filterwarnings("ignore")
        uploads = [Upload("databook.xlsx", Path(WORKBOOK).read_bytes())]
        reads, opened = [], []
        real_process, real_open, real_run = wbm.process_workbook_data, B.open_book, B.run_book

        def counting(**kwargs):
            reads.append(time.perf_counter())
            return real_process(**kwargs)

        def open_book(*args, **kwargs):
            before = len(reads)
            work = real_open(*args, **dict(kwargs, model=entity_trial.ScriptedWriter("flash"), model_name="scripted"))
            opened.append((work, before, len(reads), kwargs.get("extraction") is not None))
            return work

        def run_book(*args, **kwargs):                              # no case is written into the folder the owner replays
            return real_run(*args, **dict(kwargs, issues_dir=None))

        with tempfile.TemporaryDirectory() as out:
            patches = [mock.patch.object(agent_run, "OUTPUT_DIR", Path(out)),
                       mock.patch.object(st, "file_uploader", side_effect=lambda *a, **k: uploads if k.get("key") == "file_uploader" else None),
                       mock.patch.object(wbm, "process_workbook_data", side_effect=counting),
                       mock.patch.object(B, "open_book", side_effect=open_book), mock.patch.object(B, "run_book", side_effect=run_book)]
            for patch in patches:
                patch.start()
                self.addCleanup(patch.stop)
            at = AppTest.from_file(str(ROOT / "fdd_app.py"), default_timeout=600)
            at.run()
            at.text_input[0].set_value("HN").run()
            next(b for b in at.button if "Process Data" in b.label).click().run()
        self.assertFalse(at.exception, [e.value[:300] for e in at.exception])
        self.assertTrue(opened, "the run opened the book")
        work, reads_before, reads_after, was_handed = opened[0]
        self.assertEqual((reads_before, reads_after), (1, 1), "the page read the workbook once; opening the book for the run read nothing")
        self.assertTrue(was_handed)
        self.assertTrue(work.source.extraction_reused)
        self.assertIsNone(at.session_state["extraction_ready"], "what was filed is taken by the run, once")


if __name__ == "__main__":
    unittest.main()
