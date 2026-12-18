"""The Windows console guard (fdd_utils/console_guard.py): QuickEdit is switched off for the console's input, once, on Windows only, and put back at exit.

Off Windows there is no console to test against, so a fake kernel32 stands in: it holds one input mode, answers GetConsoleMode / SetConsoleMode like the real one
and records every call. What a real conhost does with the mode is NOT tested here (needs the company's machine).
"""
import ctypes
import os
import subprocess
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

from fdd_utils import console_guard as cg       # noqa: E402

QUICK = cg.ENABLE_QUICK_EDIT_MODE
EXT = cg.ENABLE_EXTENDED_FLAGS
ECHO, LINE, PROCESSED = 0x0004, 0x0002, 0x0001
DEFAULT = ECHO | LINE | PROCESSED | QUICK | 0x0010 | 0x0020 | 0x0200     # what a stock cmd window starts with: QuickEdit on, Insert on, virtual terminal input


class FakeKernel32:
    def __init__(self, mode=DEFAULT, is_console=True, refuse_set=False, raises=None):
        self.mode, self.is_console, self.refuse_set, self.raises = mode, is_console, refuse_set, raises
        self.calls = []

    def GetStdHandle(self, which):
        self.calls.append(("GetStdHandle", which))
        if self.raises:
            raise self.raises
        return 7

    def GetConsoleMode(self, handle, ref):
        self.calls.append(("GetConsoleMode", handle))
        if not self.is_console:
            return 0
        ref._obj.value = self.mode             # byref(c_uint32): what the real call writes through
        return 1

    def SetConsoleMode(self, handle, mode):
        self.calls.append(("SetConsoleMode", handle, mode))
        if self.refuse_set:
            return 0
        self.mode = mode
        return 1

    def sets(self):
        return [c for c in self.calls if c[0] == "SetConsoleMode"]


class QuickEditOff(unittest.TestCase):
    def test_quickedit_is_cleared_and_the_other_flags_stay(self):
        k = FakeKernel32()
        status, restore = cg.apply(k, {}, "nt")
        self.assertFalse(k.mode & QUICK, "QuickEdit is the bit that lets a click open a selection and pause every write")
        self.assertTrue(k.mode & EXT, "the QuickEdit bit is only read when ENABLE_EXTENDED_FLAGS is set, or the clear does nothing")
        for kept in (ECHO, LINE, PROCESSED, 0x0010, 0x0020, 0x0200):
            self.assertTrue(k.mode & kept, "flag %#x was changed" % kept)
        self.assertIn("switched off", status)
        self.assertIsNotNone(restore)
        self.assertEqual(k.calls[0], ("GetStdHandle", cg.STD_INPUT_HANDLE), "the mode lives on the INPUT handle")

    def test_the_mode_is_put_back_by_restore(self):
        k = FakeKernel32()
        _, restore = cg.apply(k, {}, "nt")
        restore()
        self.assertEqual(k.mode, DEFAULT, "the window must be the way it was for the next command")

    def test_already_off_is_not_written(self):
        k = FakeKernel32(mode=DEFAULT & ~QUICK)
        status, restore = cg.apply(k, {}, "nt")
        self.assertEqual(k.sets(), [])
        self.assertIsNone(restore)
        self.assertIn("already off", status)

    def test_input_that_is_not_a_console_is_left_alone(self):
        k = FakeKernel32(is_console=False)
        status, restore = cg.apply(k, {}, "nt")
        self.assertEqual(k.sets(), [])
        self.assertIsNone(restore)
        self.assertIn("not a console", status)

    def test_a_refused_set_is_reported_and_nothing_is_restored(self):
        k = FakeKernel32(refuse_set=True)
        status, restore = cg.apply(k, {}, "nt")
        self.assertIsNone(restore)
        self.assertIn("refused", status)

    def test_an_exception_never_stops_the_app(self):
        k = FakeKernel32(raises=OSError("no console"))
        status, restore = cg.apply(k, {}, "nt")
        self.assertIsNone(restore)
        self.assertIn("OSError", status)

    def test_off_windows_nothing_is_touched(self):
        k = FakeKernel32()
        status, restore = cg.apply(k, {}, "posix")
        self.assertEqual(k.calls, [])
        self.assertIsNone(restore)

    def test_the_escape_hatch_keeps_the_console_as_it_was(self):
        for value in ("1", "true", "YES"):
            k = FakeKernel32()
            status, restore = cg.apply(k, {cg.KEEP_ENV: value}, "nt")
            self.assertEqual(k.calls, [], value)
            self.assertEqual(k.mode, DEFAULT)
            self.assertIn(cg.KEEP_ENV, status)
        k = FakeKernel32()
        cg.apply(k, {cg.KEEP_ENV: "0"}, "nt")
        self.assertFalse(k.mode & QUICK, "FDD_KEEP_QUICKEDIT=0 must not keep it")


class OncePerProcess(unittest.TestCase):
    def test_the_entry_point_is_a_no_op_here_and_answers_the_same_twice(self):
        if os.name == "nt":
            self.skipTest("on Windows this really changes the console of the test run")
        cg._done = None
        first = cg.keep_console_running()
        self.assertEqual(first, "not a Windows console")
        self.assertIs(cg.keep_console_running(), first)

    def test_the_app_calls_it_after_the_logging_is_set_up(self):
        src = (ROOT / "fdd_app.py").read_text(encoding="utf-8")
        self.assertIn("keep_console_running", src, "without the call the guard is dead code")
        self.assertLess(src.index("logging.basicConfig"), src.index("keep_console_running()"), "its line has to reach the log")

    def test_the_module_imports_without_windows(self):
        out = subprocess.run([sys.executable, "-c", "import fdd_utils.console_guard as c; print(c.keep_console_running())"], cwd=str(ROOT),
                             capture_output=True, text=True, timeout=60)
        self.assertEqual(out.returncode, 0, out.stderr)


if __name__ == "__main__":
    unittest.main()
