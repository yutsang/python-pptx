"""impact_map.py: a suite is run again when something it ran has changed, and not otherwise (2026-12-11).

Why it exists: a gate of fifty-five suites took fifteen minutes for a change to four functions. Reading the imports does not narrow it (importing
one module of fdd_utils/agent imports all of it), so the record is of what ran. These tests make a small repo in a temp folder and check the
rules on it; no model, no workbook.
"""
from __future__ import annotations

import importlib
import json
import sys
import tempfile
import textwrap
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import impact_map as im  # noqa: E402

SOURCE = '''\
LIMIT = 3


def used(x):
    # a comment
    return x + LIMIT


def unused(x):
    return x * 2


class Box:
    kind = "box"

    def open(self):
        return self.kind
'''


class BlockHashes(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.file = Path(self.tmp.name) / "m.py"
        self.file.write_text(SOURCE, encoding="utf-8")

    def hashes(self):
        return im.block_hashes(self.file)

    def test_a_comment_or_blank_line_is_not_a_change(self):
        before = self.hashes()
        self.file.write_text(SOURCE.replace("# a comment", "# another comment, longer than the first one").replace("\n\n\n", "\n\n\n\n"),
                             encoding="utf-8")
        self.assertEqual(before, self.hashes())

    def test_a_body_change_moves_only_that_function(self):
        before = self.hashes()
        self.file.write_text(SOURCE.replace("x * 2", "x * 3"), encoding="utf-8")
        after = self.hashes()
        self.assertNotEqual(before["unused"], after["unused"])
        self.assertEqual({k: v for k, v in before.items() if k != "unused"}, {k: v for k, v in after.items() if k != "unused"},
                         "the module level and every other function read the same")

    def test_a_constant_moves_the_module_level_and_not_the_functions(self):
        before = self.hashes()
        self.file.write_text(SOURCE.replace("LIMIT = 3", "LIMIT = 4"), encoding="utf-8")
        after = self.hashes()
        self.assertNotEqual(before["<module>"], after["<module>"])
        self.assertEqual(before["used"], after["used"])

    def test_a_method_is_its_own_block_and_the_class_body_is_the_module(self):
        known = self.hashes()
        self.assertIn("Box.open", known)
        self.assertEqual(im.block_of("Box", known), "<module>")                  # the class body runs at import
        self.assertEqual(im.block_of("Box.open", known), "Box.open")
        self.assertEqual(im.block_of("used.<locals>.<lambda>", known), "used")  # a lambda is part of its function
        self.assertEqual(im.block_of("<lambda>", known), "<module>")
        self.assertEqual(im.block_of("<listcomp>", known), "<module>")


@unittest.skipUnless(hasattr(sys, "monitoring"), "sys.monitoring needs Python 3.12 or later; the records are made on the machine that runs the gate")
class RecordAndSelect(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name).resolve()
        self.maps = self.root / "map"
        (self.root / "pkgprobe").mkdir()
        (self.root / "pkgprobe" / "__init__.py").write_text("", encoding="utf-8")
        (self.root / "pkgprobe" / "core.py").write_text(SOURCE, encoding="utf-8")
        (self.root / "settings.yml").write_text("a: 1\n", encoding="utf-8")
        sys.path.insert(0, str(self.root))
        self.addCleanup(lambda: sys.path.remove(str(self.root)))
        self.addCleanup(lambda: [sys.modules.pop(k) for k in list(sys.modules) if k.startswith("pkgprobe")])

    def run_suite(self):
        """What a suite would do: import the module, call `used`, read settings.yml."""
        recorder = im.Recorder(self.root).start()
        try:
            core = importlib.import_module("pkgprobe.core")
            core.used(1)
            (self.root / "settings.yml").read_text(encoding="utf-8")
        finally:
            snapshot = recorder.stop()
        im.write_record("probe", snapshot, self.maps)
        return snapshot

    def stale(self):
        return im.stale_reasons("probe", self.root, self.maps)

    def test_what_ran_is_recorded_and_what_did_not_is_not(self):
        snapshot = self.run_suite()
        blocks = snapshot["functions"]["pkgprobe/core.py"]
        self.assertIn("used", blocks)
        self.assertIn("<module>", blocks)
        self.assertNotIn("unused", blocks)
        self.assertNotIn("Box.open", blocks)
        self.assertIn("settings.yml", snapshot["files"])

    def test_a_suite_with_no_record_is_always_run(self):
        self.assertEqual(self.stale(), ["no record"])

    def test_nothing_changed_nothing_runs(self):
        self.run_suite()
        self.assertEqual(self.stale(), [])

    def test_a_function_that_was_not_run_changing_does_not_select_the_suite(self):
        self.run_suite()
        core = self.root / "pkgprobe" / "core.py"
        core.write_text(SOURCE.replace("x * 2", "x * 5").replace("return self.kind", "return self.kind.upper()"), encoding="utf-8")
        self.assertEqual(self.stale(), [])

    def test_a_function_that_was_run_changing_selects_the_suite(self):
        self.run_suite()
        (self.root / "pkgprobe" / "core.py").write_text(SOURCE.replace("x + LIMIT", "x - LIMIT"), encoding="utf-8")
        self.assertEqual(self.stale(), ["pkgprobe/core.py:used"])

    def test_a_comment_in_a_function_that_was_run_does_not(self):
        self.run_suite()
        (self.root / "pkgprobe" / "core.py").write_text(SOURCE.replace("# a comment", "# a different comment"), encoding="utf-8")
        self.assertEqual(self.stale(), [])

    def test_a_constant_at_the_top_selects_every_suite_that_imported_the_module(self):
        self.run_suite()
        (self.root / "pkgprobe" / "core.py").write_text(SOURCE.replace("LIMIT = 3", "LIMIT = 9"), encoding="utf-8")
        self.assertIn("pkgprobe/core.py:<module>", self.stale())

    def test_a_data_file_the_suite_read_selects_it(self):
        self.run_suite()
        (self.root / "settings.yml").write_text("a: 2\n", encoding="utf-8")
        self.assertEqual(self.stale(), ["settings.yml"])

    def test_a_file_the_suite_only_wrote_is_not_a_dependency(self):
        recorder = im.Recorder(self.root).start()
        try:
            (self.root / "out.json").write_text("{}", encoding="utf-8")
        finally:
            snapshot = recorder.stop()
        self.assertNotIn("out.json", snapshot["files"])

    def test_a_deleted_function_selects_the_suite(self):
        self.run_suite()
        (self.root / "pkgprobe" / "core.py").write_text(SOURCE.replace("def used(x):", "def renamed(x):"), encoding="utf-8")
        self.assertTrue(self.stale())

    def test_another_library_version_is_another_record(self):
        self.run_suite()
        record = json.loads((self.maps / "probe.json").read_text(encoding="utf-8"))
        record["env"] = "3.1.1 pandas=0.0"
        (self.maps / "probe.json").write_text(json.dumps(record), encoding="utf-8")
        self.assertEqual(self.stale(), ["another interpreter or library version"])

    def test_a_damaged_record_is_a_missing_one(self):
        self.run_suite()
        (self.maps / "probe.json").write_text("{not json", encoding="utf-8")
        self.assertEqual(self.stale(), ["no record"])

    def test_the_runner_itself_is_in_every_record_as_a_whole_file(self):
        """A change to migration_checks.py or impact_map.py then selects every suite, whatever it ran."""
        snapshot = im.Recorder().snapshot()
        for name in im.RUNNER_FILES:
            self.assertIn(name, snapshot["files"])


if __name__ == "__main__":
    unittest.main()
