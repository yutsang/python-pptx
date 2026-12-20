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
sys.path.insert(0, str(HERE.parents[1]))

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

    def test_a_change_of_the_same_length_inside_the_same_modification_time_is_still_a_change(self):
        """The cache was keyed by (path, mtime, size): "x * 2" to "x * 3" is the same size, and on a filesystem with a coarse clock the same mtime, so the second read
        returned the first's hashes. Forced here by giving the file back its old times."""
        import os
        before = self.hashes()
        stat = self.file.stat()
        self.file.write_text(SOURCE.replace("x * 2", "x * 3"), encoding="utf-8")
        os.utime(self.file, ns=(stat.st_atime_ns, stat.st_mtime_ns))
        self.assertEqual(self.file.stat().st_size, stat.st_size)
        self.assertNotEqual(before["unused"], self.hashes()["unused"])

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


class Sharding(unittest.TestCase):
    """A heavy suite is cut into several processes (migration_checks.py, 2026-12-11): each test runs in exactly one of them (a class with a fixture of
    its own, whole), the heavy ones apart, and what the pieces report is the report of the suite."""

    def setUp(self):
        import migration_checks as mc
        self.mc = mc

    def module(self):
        class Slow(unittest.TestCase):
            def test_a(self):
                pass

            def test_b(self):
                pass

        class Quick(unittest.TestCase):
            def test_c(self):
                pass

        class Broken(unittest.TestCase):
            def test_d(self):
                self.fail("on purpose")

        class Fixture(unittest.TestCase):
            made = 0

            @classmethod
            def setUpClass(cls):
                cls.made = 1

            def test_e(self):
                self.assertEqual(self.made, 1)

            def test_f(self):
                self.assertEqual(self.made, 1)

        module = type(sys)("shard_probe")
        for cls in (Slow, Quick, Broken, Fixture):
            cls.__module__ = "shard_probe"
            setattr(module, cls.__name__, cls)
        return module

    def test_every_class_goes_to_exactly_one_shard_and_the_two_heaviest_apart(self):
        units = [("m.A", None, 3), ("m.B", None, 1), ("m.C", None, 1), ("m.D", None, 2)]
        weights = {"m.A": 100.0, "m.B": 90.0, "m.C": 5.0, "m.D": 1.0}
        got = self.mc.assign_shards(units, 2, weights, 1.0)
        self.assertEqual(sorted(i for v in got.values() for i in v), [0, 1, 2, 3])
        self.assertNotEqual([k for k, v in got.items() if 0 in v], [k for k, v in got.items() if 1 in v])
        self.assertEqual(got, self.mc.assign_shards(units, 2, weights, 1.0), "every shard reads the same weights and must get the same answer")

    def test_a_class_the_record_does_not_know_weighs_its_tests_times_the_average(self):
        units = [("m.Known", None, 1), ("m.New", None, 40)]
        got = self.mc.assign_shards(units, 2, {"m.Known": 5.0}, 2.0)                     # New: 40 tests x 2 s, far above Known
        self.assertEqual([k for k, v in got.items() if 1 in v], [0], "the heavier goes first onto the first shard")

    def test_the_shards_of_a_module_run_every_test_once(self):
        module = self.module()
        reports = [self.mc.run_suite("shard_probe", module, shard=(k, 3), plan={"weights": {}, "per_test": 1.0}) for k in range(3)]
        self.assertEqual(sum(r["tests"] for r in reports), 6)
        merged = self.mc.merge_reports("shard_probe", reports)
        self.assertEqual((merged["tests"], merged["status"], merged["shards"]), (6, "FAIL", 3))
        self.assertEqual(len(merged["failures"]), 1)
        keys = sorted(k.split("<locals>.")[-1] for k in merged["unit_seconds"])
        self.assertEqual(keys, ["Broken.test_d", "Fixture", "Quick.test_c", "Slow.test_a", "Slow.test_b"],
                         "a test with no fixture is a unit, a class with a setUpClass is one unit whole")

    def test_a_line_a_suite_leaves_for_the_gate_is_in_its_report_whatever_shard_wrote_it(self):
        """test_swap_survival's rates (2026-12-20): what a suite prints goes to its log, so a measurement the gate shows is left in GATE_NOTES."""
        module = self.module()
        module.GATE_NOTES = ["swap survival: 1 of 9"]
        one = self.mc.run_suite("shard_probe", module)
        self.assertEqual(one["notes"], ["swap survival: 1 of 9"])
        parts = [dict(one, notes=["a"]), dict(one, notes=[]), dict(one, notes=["b"])]
        self.assertEqual(self.mc.merge_reports("shard_probe", parts)["notes"], ["a", "b"])
        del module.GATE_NOTES
        self.assertEqual(self.mc.run_suite("shard_probe", module)["notes"], [])

    def test_a_class_with_a_fixture_is_never_cut(self):
        units = self.mc.shard_units(unittest.defaultTestLoader.loadTestsFromModule(self.module()))
        by_key = {k.split("<locals>.")[-1]: n for k, _, n in units}
        self.assertEqual(by_key["Fixture"], 2)
        self.assertEqual(by_key["Slow.test_a"], 1)

    def test_a_shard_with_no_class_is_not_a_failure_and_a_suite_with_no_test_at_all_is(self):
        module = self.module()
        empty = self.mc.run_suite("shard_probe", module, shard=(5, 6), plan={"weights": {}, "per_test": 1.0})
        self.assertEqual((empty["tests"], empty["status"]), (0, "PASS"))
        self.assertEqual(self.mc.merge_reports("none", [empty, dict(empty)])["status"], "NO_TESTS")

    def test_what_the_pieces_ran_is_one_record(self):
        one = {"functions": {"a.py": {"f": "1", "<module>": "m"}}, "files": {"x.yml": "h"}}
        two = {"functions": {"a.py": {"g": "2"}, "b.py": {"h": "3"}}, "files": {"y.yml": "k"}}
        merged = self.mc.merge_snapshots([one, two, None])
        self.assertEqual(merged["functions"]["a.py"], {"f": "1", "<module>": "m", "g": "2"})
        self.assertEqual(sorted(merged["files"]), ["x.yml", "y.yml"])

    def test_a_suite_is_cut_by_what_it_took_last_time_and_not_beyond_its_classes(self):
        from unittest import mock
        real = im.read_record
        with tempfile.TemporaryDirectory() as tmp:
            maps = Path(tmp)
            im.write_record("heavy", {"functions": {}, "files": {}, "seconds": 130.0, "tests": 20, "unit_seconds": {"a": 100.0, "b": 30.0}}, maps)
            im.write_record("one_class", {"functions": {}, "files": {}, "seconds": 125.0, "tests": 3, "unit_seconds": {"only": 125.0}}, maps)
            im.write_record("quick", {"functions": {}, "files": {}, "seconds": 9.0, "tests": 3, "unit_seconds": {"a": 9.0}}, maps)
            with mock.patch.object(im, "read_record", side_effect=lambda name, map_dir=None: real(name, maps)):
                self.assertEqual(self.mc._shards_for("heavy")[0], 2, "five by seconds, two units to deal out")
                self.assertEqual(self.mc._shards_for("one_class")[0], 1)
                self.assertEqual(self.mc._shards_for("quick")[0], 1)
                self.assertEqual(self.mc._shards_for("never_ran")[0], 1)


class WhatTheGateCanMiss(unittest.TestCase):
    """Three ways a gate could be green without having looked (a review of 1e0f2ca, 2026-12-11)."""

    def test_a_module_with_a_fixture_of_its_own_is_not_cut_into_processes(self):
        import migration_checks as mc
        from unittest import mock
        self.assertTrue(mc._has_module_fixture("test_agent_flows"))
        self.assertTrue(mc._has_module_fixture("test_workspace_flows"))
        self.assertFalse(mc._has_module_fixture("test_claims"))
        with tempfile.TemporaryDirectory() as tmp:
            for body, expected in (("from base import setUpModule\n", True), ("setUpModule = lambda: None\n", True), ("import base\nbase.setUpModule()\n", False),
                                   ("def helper_setUpModule():\n    pass\n", False)):
                (Path(tmp) / "test_probe.py").write_text(body, encoding="utf-8")
                with mock.patch.object(mc, "HERE", Path(tmp)):
                    self.assertEqual(mc._has_module_fixture("test_probe"), expected, body)
        record = {"seconds": 400.0, "tests": 20, "unit_seconds": {f"t{i}": 20.0 for i in range(20)}}
        with mock.patch.object(im, "read_record", return_value=record):
            self.assertEqual(mc._shards_for("test_claims")[0], 8)
            self.assertEqual(mc._shards_for("test_agent_flows"), (1, {}))

    def test_the_cache_is_a_file_every_suite_that_uses_it_ran(self):
        self.assertIn("ad-hoc/workbench/gate_cache.py", im.RUNNER_FILES)

    def test_a_suite_that_skipped_tests_runs_again_when_the_material_named_to_the_gate_is_not_the_same(self):
        from unittest import mock
        import os
        with tempfile.TemporaryDirectory() as tmp:
            root, maps = Path(tmp), Path(tmp) / "map"
            (root / "m.py").write_text("X = 1\n", encoding="utf-8")
            with mock.patch.dict(os.environ, {}, clear=False):
                os.environ.pop("FDD_FLOW_WORKBOOK", None)
                im.write_record("s", {"functions": {}, "files": {"m.py": im.file_hash(root / "m.py")}, "skipped": 3}, maps)
                im.write_record("t", {"functions": {}, "files": {"m.py": im.file_hash(root / "m.py")}, "skipped": 0}, maps)
                self.assertEqual(im.stale_reasons("s", root, maps), [])
                os.environ["FDD_FLOW_WORKBOOK"] = "book.xlsx"
                self.assertTrue(any("skipped" in r for r in im.stale_reasons("s", root, maps)), "the tests it skipped might run now")
                self.assertEqual(im.stale_reasons("t", root, maps), [], "a suite that skipped nothing has nothing to run again")
                im.write_record("u", {"functions": {}, "files": {"m.py": im.file_hash(root / "m.py")}, "skipped": 2}, maps)
                self.assertEqual(im.stale_reasons("u", root, maps), [])
                os.environ["FDD_FLOW_WORKBOOK"] = "another.xlsx"
                self.assertTrue(any("skipped" in r for r in im.stale_reasons("u", root, maps)), "the same variable naming another book is not the same material")
                self.assertNotIn("another.xlsx", repr(im.named_material()), "values are kept as a digest, not as the path")


class LoadCache(unittest.TestCase):
    """A databook is read once per gate run and every test gets its own copy (gate_cache.py): the key is what the read depends on, a copy is not the
    object that was cached, and a copy still counts as the read in the record of the suite that got it."""

    def setUp(self):
        import gate_cache
        self.gc = gate_cache
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.book = Path(self.tmp.name) / "book.xlsx"
        self.book.write_bytes(b"one")

    def test_the_key_is_the_bytes_of_the_book_and_the_rest_of_the_arguments(self):
        first = self.gc.cache_key((str(self.book),), {"entity": "A"})
        self.assertEqual(first, self.gc.cache_key((str(self.book),), {"entity": "A"}))
        self.assertNotEqual(first, self.gc.cache_key((str(self.book),), {"entity": "B"}))
        self.assertNotEqual(first, self.gc.cache_key((str(self.book),), {"entity": "A", "sheet": "Financials"}))
        self.book.write_bytes(b"two")
        self.assertNotEqual(first, self.gc.cache_key((str(self.book),), {"entity": "A"}), "the same name with other bytes is another book")
        copy = Path(self.tmp.name) / "copy.xlsx"
        copy.write_bytes(b"two")
        self.assertNotEqual(self.gc.cache_key((str(self.book),), {}), self.gc.cache_key((str(copy),), {}),
                            "the same bytes under another path: the session names the path, and a copy of the other one's would name a file that may be gone")

    def test_a_handed_over_reading_and_a_run_folder_are_never_cached(self):
        self.assertIsNone(self.gc.cache_key((str(self.book),), {"extraction": {"key": "k", "state": object()}}))
        self.assertIsNone(self.gc.cache_key((str(self.book),), {"base_run": "somewhere"}))
        self.assertIsNone(self.gc.cache_key((str(self.book),), {"entity": object()}), "an argument that is not plain data cannot be keyed")
        self.assertIsNotNone(self.gc.cache_key((str(self.book),), {"extraction": None, "base_run": None}))

    def test_what_the_read_depends_on_besides_its_arguments_is_in_the_key(self):
        """A review of 1e0f2ca reproduced a changed FDD_* variable answered by the copy of the read made under the old one."""
        import os
        from unittest import mock
        first = self.gc.cache_key((str(self.book),), {})
        with mock.patch.dict(os.environ, {"FDD_TEST_MODE": "B"}):
            second = self.gc.cache_key((str(self.book),), {})
            with mock.patch.dict(os.environ, {"FDD_TEST_MODE": "A"}):
                third = self.gc.cache_key((str(self.book),), {})
        self.assertEqual(len({first, second, third}), 3)
        with mock.patch.dict(os.environ, {self.gc.ENV: "somewhere"}):
            self.assertEqual(first, self.gc.cache_key((str(self.book),), {}), "the cache's own folder is not an input of a read")
        fake = Path(self.tmp.name) / "root"
        (fake / "fdd_utils").mkdir(parents=True)
        (fake / "fdd_utils" / "config.yml").write_text("a: 1", encoding="utf-8")
        with mock.patch.object(self.gc, "ROOT", fake):
            one = self.gc.cache_key((str(self.book),), {})
            (fake / "fdd_utils" / "config.yml").write_text("a: 2", encoding="utf-8")
            self.assertNotEqual(one, self.gc.cache_key((str(self.book),), {}), "another config.yml is another read")

    def test_an_empty_reading_handed_over_is_not_cached_either(self):
        self.assertIsNone(self.gc.cache_key((str(self.book),), {"extraction": {}}))

    def test_a_test_that_patched_the_extraction_gets_the_real_read(self):
        from unittest import mock
        import fdd_utils.workbook as wb
        from fdd_utils.agent.session import SourceSession
        reads = []

        def real(cls, workbook, **kw):
            reads.append(workbook)
            return {"read": len(reads)}
        folder = Path(self.tmp.name) / "cache"
        folder.mkdir()
        with mock.patch.object(SourceSession, "load", classmethod(real)):
            self.gc.install(str(folder))
            SourceSession.load(str(self.book))
            SourceSession.load(str(self.book))
            self.assertEqual(len(reads), 1)
            with mock.patch.object(wb, "process_workbook_data", side_effect=lambda **kw: {}):
                SourceSession.load(str(self.book))
                SourceSession.load(str(self.book))
            self.assertEqual(len(reads), 3, "a patched extraction is run each time, and what it answered is not kept for the next test")
            SourceSession.load(str(self.book))
            self.assertEqual(len(reads), 3, "and the copy of the unpatched read is still there")

    def test_a_test_that_patched_any_function_the_read_runs_gets_the_real_read(self):
        """A review of fc289d7 patched `extract_balance_sheet_and_income_statement` (not the entry point that was watched) and got the unpatched copy."""
        from unittest import mock
        import fdd_utils.workbook as wb
        from fdd_utils.agent.session import SourceSession
        reads = []

        def real(cls, workbook, **kw):
            reads.append(workbook)
            return {"read": len(reads)}
        folder = Path(self.tmp.name) / "cache2"
        folder.mkdir()
        with mock.patch.object(SourceSession, "load", classmethod(real)):
            self.gc.install(str(folder))
            SourceSession.load(str(self.book))
            with mock.patch.object(wb, "extract_balance_sheet_and_income_statement", side_effect=lambda *a, **k: {}):
                SourceSession.load(str(self.book))
            self.assertEqual(len(reads), 2)
            SourceSession.load(str(self.book))
            self.assertEqual(len(reads), 2, "and once it is put back the copy answers again")

    def test_a_third_party_reader_a_method_a_session_function_and_a_constant_are_watched_too(self):
        """A review of 59763de patched each of these and got the copy of the unpatched read."""
        from unittest import mock
        import openpyxl
        import fdd_utils.agent.session as session_module
        import fdd_utils.keyword_registry as registry
        from fdd_utils.ai.evidence_contract import EvidenceContract
        from fdd_utils.agent.session import SourceSession
        originals = self.gc._the_extraction_as_it_is()
        self.assertFalse(self.gc._extraction_is_patched(originals))
        with mock.patch.object(SourceSession, "load", classmethod(lambda cls, *a, **k: None)):
            self.assertFalse(self.gc._extraction_is_patched(originals), "the cache replaces SourceSession.load itself: that is not a patched read")
        constant = next(n for n in dir(registry) if n.isupper() and isinstance(getattr(registry, n), (list, tuple, set, dict)))
        for what, patch in (("openpyxl.load_workbook", mock.patch.object(openpyxl, "load_workbook")),
                            ("a method of a class", mock.patch.object(EvidenceContract, "to_dict")),
                            ("a function of the session module", mock.patch.object(session_module, "find_financials_sheet")),
                            ("a constant of the keyword registry", mock.patch.object(registry, constant, []))):
            with patch:
                self.assertTrue(self.gc._extraction_is_patched(originals), what)
            self.assertFalse(self.gc._extraction_is_patched(originals), f"{what}: put back, the copy answers again")

    def test_a_lazy_submodule_a_module_the_load_calls_a_constant_changed_in_place_and_an_init_are_watched_too(self):
        """A review of 1f496ac: the cache gave the copy of the unpatched read for each of these."""
        from unittest import mock
        import fdd_utils.keyword_registry as registry
        import fdd_utils.run_identity as run_identity
        import fdd_utils.workbook.supporting as supporting
        from fdd_utils.ai.evidence_contract import EvidenceContract
        originals = self.gc._the_extraction_as_it_is()
        lazy = next(n for n in dir(supporting) if not n.startswith("_") and callable(getattr(supporting, n)) and getattr(getattr(supporting, n), "__module__", "") == supporting.__name__)
        for what, patch in (("a submodule the session imports when it needs it", mock.patch.object(supporting, lazy)),
                            ("a module SourceSession.load calls", mock.patch.object(run_identity, "build_identity")),
                            ("__init__ of a watched class", mock.patch.object(EvidenceContract, "__init__", lambda *a, **k: None))):
            with patch:
                self.assertTrue(self.gc._extraction_is_patched(originals), what)
        listed = next(getattr(registry, n) for n in dir(registry) if n.isupper() and isinstance(getattr(registry, n), list))
        listed.append("not a keyword")
        try:
            self.assertTrue(self.gc._extraction_is_patched(originals), "a list changed in place")
        finally:
            listed.pop()
        self.assertFalse(self.gc._extraction_is_patched(originals))

    def test_a_cache_the_read_fills_is_not_a_constant_changed_in_place(self):
        """The first gate run that watched constants by content took the gate from 329 s to 564 s: `visibility._CACHE` and `facts._CACHE` are filled by every
        real read, so the next test saw a "patched" read and read for real. Replacing the dict itself still counts."""
        from unittest import mock
        import fdd_utils.workbook.visibility as visibility
        originals = self.gc._the_extraction_as_it_is()
        before = dict(visibility._CACHE)
        visibility._CACHE["a-book-that-was-just-read"] = object()
        try:
            self.assertFalse(self.gc._extraction_is_patched(originals), "a read filled its cache: still the same read")
            with mock.patch.object(visibility, "_CACHE", {}):
                self.assertTrue(self.gc._extraction_is_patched(originals), "the dict itself replaced")
        finally:
            visibility._CACHE.clear()
            visibility._CACHE.update(before)

    def test_an_entry_that_cannot_be_moved_into_place_leaves_no_temporary_file(self):
        from unittest import mock
        from fdd_utils.agent.session import SourceSession

        def real(cls, workbook, **kw):
            return {"read": 1}
        folder = Path(self.tmp.name) / "cache3"
        folder.mkdir()
        with mock.patch.object(SourceSession, "load", classmethod(real)):
            self.gc.install(str(folder))
            with mock.patch.object(self.gc.os, "replace", side_effect=PermissionError("open elsewhere")):
                SourceSession.load(str(self.book))
        self.assertEqual(list(folder.glob("*.tmp")), [])

    def test_the_suites_that_patch_the_extraction_are_named(self):
        """A guard: a suite that patches the extraction and is not in gate_cache.UNCACHED_SUITES gets copies and not the call it counts."""
        import re
        patching = re.compile(r"patch[^\n]*(?:process_workbook_data|batch_extract_entity_data|extraction_key)")
        found = sorted(p.stem for p in HERE.glob("test_*.py") if p.name != Path(__file__).name and patching.search(p.read_text(encoding="utf-8", errors="replace")))
        self.assertEqual([n for n in found if n not in self.gc.UNCACHED_SUITES], [], "name them in gate_cache.UNCACHED_SUITES")

    def test_a_suite_in_that_list_is_run_without_the_cache(self):
        import migration_checks as mc
        work = Path(self.tmp.name)
        (work / "load_cache").mkdir()
        self.assertIn("FDD_GATE_LOAD_CACHE", mc._child_env(work, "test_claims"))
        self.assertNotIn("FDD_GATE_LOAD_CACHE", mc._child_env(work, "test_extraction_reuse"))
        retry = mc._child_env(work, "test_claims", "retry_cache_x_0")
        self.assertTrue(retry["FDD_GATE_LOAD_CACHE"].endswith("retry_cache_x_0") and Path(retry["FDD_GATE_LOAD_CACHE"]).is_dir(), "a retry reads cold")

    def test_the_book_is_read_once_and_each_caller_has_a_copy_of_its_own(self):
        from unittest import mock
        from fdd_utils.agent.session import SourceSession
        reads = []

        def real(cls, workbook, **kw):
            reads.append(workbook)
            return {"accounts": ["AR"], "read": len(reads)}
        folder = Path(self.tmp.name) / "cache"
        folder.mkdir()
        with mock.patch.object(SourceSession, "load", classmethod(real)):
            self.gc.install(str(folder))
            a = SourceSession.load(str(self.book))
            b = SourceSession.load(str(self.book))
            b["accounts"].append("changed by a test")
            c = SourceSession.load(str(self.book))
            other = SourceSession.load(str(self.book), entity="B")
        self.assertEqual(len(reads), 2, "once for the book, once for the same book with another entity")
        self.assertEqual((a["read"], b["read"], c["read"], other["read"]), (1, 1, 1, 2))
        self.assertEqual(c["accounts"], ["AR"], "what one test did to its copy is not in the next")
        self.assertEqual(len(list(folder.glob("*.pkl"))), 2, "left for the other processes of the run")

    @unittest.skipUnless(hasattr(sys, "monitoring"), "sys.monitoring needs Python 3.12 or later")
    def test_a_copy_counts_as_the_read_in_the_record_of_the_suite_that_got_it(self):
        from unittest import mock
        from fdd_utils.agent.session import SourceSession

        def real(cls, workbook, **kw):
            return helper_that_the_read_runs()

        def helper_that_the_read_runs():
            return {"ok": True}
        folder = Path(self.tmp.name) / "cache"
        folder.mkdir()
        with mock.patch.object(SourceSession, "load", classmethod(real)):
            self.gc.install(str(folder))
            SourceSession.load(str(self.book))                                       # the real read, in this process
            entry = next(folder.glob("*.pkl"))
            import pickle
            stored = pickle.loads(entry.read_bytes())
            self.assertTrue(any(q.endswith("helper_that_the_read_runs") for _, q in stored["codes"]), "kept with the entry")
            recorder = im.Recorder(Path(__file__).resolve().parents[2]).start()
            try:
                self.gc._tell_the_recorders(stored)
            finally:
                recorder.stop()
            self.assertTrue(any(q.endswith("helper_that_the_read_runs") for _, q in recorder.codes), "and given to the recorder of whoever got a copy")


if __name__ == "__main__":
    unittest.main()
