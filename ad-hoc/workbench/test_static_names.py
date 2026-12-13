"""A name that is used and not defined, found without running the line (2026-12-13). Free, no workbook.

    python ad-hoc/workbench/test_static_names.py

Why this exists: the first pyflakes pass over the repo found 21 names that are not defined where they are used, and 1542 tests had not touched one of them.
The worst was `row_text` in `statements._build_financial_result`: a local of the same name, assigned further down, hid the module-level function for the whole
body, so the Income Statement fallback (`_extract_income_statement_directly`, used when the primary extraction returns None) raised UnboundLocalError on
every frame it was given. No suite reached it, and a run that needed it would have lost the income statement. The same class of mistake was made again while
this was being written (a lambda named like the function it was inside) and was found only because a test happened to run that branch.

What it holds: UndefinedName, UndefinedLocal and UndefinedExport are the only pyflakes messages that fail here. Unused imports (800 of them) are mostly the
re-exports that keep `from fdd_utils.pptx import X` working and are not looked at; other pyflakes classes are not a gate until someone decides they are.
`NameCheck.test_the_check_can_fail` runs the check on a snippet that must fail, because a gate that cannot fail is not a gate.
"""
from __future__ import annotations

import subprocess
import sys
import unittest
from pathlib import Path
from unittest import mock

import pandas as pd

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))

try:
    from pyflakes import api as _api
    from pyflakes import messages as _messages
except ImportError:                                                          # the suite says so and skips; CI installs pyflakes
    _api = _messages = None

#: what fails the gate; every other pyflakes message is left alone on purpose (see the module docstring)
FAILING = ("UndefinedName", "UndefinedLocal", "UndefinedExport")


class _Collect:
    def __init__(self):
        self.found = []

    def unexpectedError(self, filename, msg):
        self.found.append((str(filename), 0, f"could not be checked: {msg}"))

    def syntaxError(self, filename, msg, lineno, offset, text):
        self.found.append((str(filename), int(lineno or 0), f"syntax error: {msg}"))

    def flake(self, message):
        if type(message).__name__ in FAILING:
            self.found.append((str(message.filename), int(message.lineno), message.message % message.message_args))


def check_source(source: str, name: str = "<snippet>"):
    collect = _Collect()
    _api.check(source, name, collect)
    return collect.found


def python_files():
    """The files of the repo that are code: what git tracks when this is a checkout, else what the folders hold (the company folder is not a checkout)."""
    try:
        out = subprocess.run(["git", "ls-files", "*.py"], cwd=ROOT, capture_output=True, text=True, check=True).stdout.split()
        files = [ROOT / f for f in out if (ROOT / f).is_file()]
        if files:
            return files
    except (OSError, subprocess.CalledProcessError):
        pass
    files = list(ROOT.glob("*.py")) + list((ROOT / "fdd_utils").rglob("*.py")) + list((ROOT / "ad-hoc" / "workbench").glob("*.py"))
    return [f for f in files if ".venv" not in f.parts and "__pycache__" not in f.parts]


@unittest.skipUnless(_api, "needs pyflakes (pip install pyflakes)")
class NameCheck(unittest.TestCase):
    def test_the_check_can_fail(self):
        shadowed = "def f(x):\n    y = g(x)\n    g = 1\n    return y\n\ndef g(x):\n    return x\n"
        undefined = "def f():\n    return missing_name\n"
        self.assertEqual([m[2] for m in check_source(undefined)], ["undefined name 'missing_name'"])
        self.assertEqual(len(check_source(shadowed)), 1, check_source(shadowed))
        self.assertEqual(check_source("import os\n\ndef f():\n    return os.name\n"), [], "a clean snippet is clean")
        self.assertEqual(check_source("import os\n"), [], "an unused import is not what this gate is about")

    def test_no_file_of_the_repo_uses_a_name_it_does_not_define(self):
        found = []
        for path in python_files():
            for file_name, line, text in check_source(path.read_text(encoding="utf-8"), str(path.relative_to(ROOT))):
                found.append(f"{file_name}:{line}: {text}")
        self.assertEqual(found, [], "\n" + "\n".join(found))


class FoundByTheNameCheck(unittest.TestCase):
    """The three places the first pass found that were reachable by something. Each failed before its fix."""

    FRAMES = {
        "date strings": pd.DataFrame([["项目", "2024年12月31日", "2025年12月31日"], ["营业收入", 100, 120], ["营业成本", 60, 70], ["净利润", 40, 50]]),
        "iso dates": pd.DataFrame([["Description", "2024-12-31", "2025-12-31"], ["Revenue", 100, 120], ["Cost of sales", 60, 70], ["Net profit", 40, 50]]),
    }

    def test_the_income_statement_fallback_reads_a_frame_and_does_not_raise(self):
        from fdd_utils.workbook import statements as S
        for name, frame in self.FRAMES.items():
            with self.subTest(name):
                out = S._extract_income_statement_directly(frame.copy(), debug=False, multiply_values=False)
                self.assertIsNotNone(out, "the fallback found the table")
                self.assertEqual(len(out), 3, out)
                self.assertEqual(list(out["Description"]), [frame.iloc[i, 0] for i in (1, 2, 3)])

    def test_a_helper_that_lost_its_logger_in_the_split_has_one_again(self):
        from fdd_utils.pptx import helpers as H
        with self.assertLogs(H.logger, level="WARNING") as logged:
            self.assertEqual(H._process_markdown_content(""), {})
        self.assertIn("Empty content", logged.output[0])
        H._process_markdown_content("**Revenue** rose.")                     # the branch that logs at info and debug

    def test_a_shape_whose_insets_cannot_be_read_gets_the_default_inset(self):
        from types import SimpleNamespace
        from fdd_utils.pptx import helpers as H
        shape = SimpleNamespace(height=100 * 12700)
        with mock.patch("fdd_utils.text_metrics.text_box_from_shape", side_effect=RuntimeError("no bodyPr")):
            usable, inset = H._textbox_usable_and_inset_pt(shape)
        self.assertAlmostEqual(inset, 7.2, places=3)
        self.assertAlmostEqual(usable, 92.8, places=3)


if __name__ == "__main__":
    unittest.main(verbosity=1)
