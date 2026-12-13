"""prove_red.py: a test a commit adds or changes must fail on the code before it (2026-12-13). Free; the repositories are built in a temp folder.

    python ad-hoc/workbench/test_prove_red.py

Each test builds a small repository (`pkg/mod.py` and `ad-hoc/workbench/test_mod.py`), makes a second state that is the fix and the test written with it,
and asks prove_red what it sees. The tests that must come out RED are the ones that show the check can fail, which is the whole point of the check.
"""
from __future__ import annotations

import contextlib
import io
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import prove_red as P  # noqa: E402

TEST_HEAD = (
    "import sys\nimport unittest\nfrom pathlib import Path\n"
    "sys.path.insert(0, str(Path(__file__).resolve().parents[2]))\n"
    "from pkg import mod\n\n\n"
    "class T(unittest.TestCase):\n"
    "    def test_old(self):\n"
    "        self.assertEqual(mod.f(), 1)\n"
)


def git(root: Path, *args: str) -> str:
    return subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@example.invalid", "-c", "commit.gpgsign=false", *args],
                          cwd=root, check=True, capture_output=True, text=True).stdout


class Repo:
    def __init__(self, mod: str = "def f():\n    return 1\n"):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        git(self.root, "init", "-q", "-b", "main")
        self.write({"pkg/__init__.py": "", "pkg/mod.py": mod, "ad-hoc/workbench/test_mod.py": TEST_HEAD})
        git(self.root, "add", "-A")
        git(self.root, "commit", "-q", "-m", "base")

    def write(self, files: dict) -> None:
        for name, content in files.items():
            path = self.root / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(content, encoding="utf-8")

    def stage(self, files: dict) -> None:
        self.write(files)
        git(self.root, "add", "-A")

    def commit(self, message: str = "change") -> str:
        git(self.root, "commit", "-q", "-m", message)
        return git(self.root, "rev-parse", "--short", "HEAD").strip()

    def run(self, *args: str):
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = P.main([*args, "--root", str(self.root)])
        return code, out.getvalue()


def with_tests(*bodies: str) -> str:
    return TEST_HEAD + "".join("\n" + b for b in bodies)


FIXED = "def f():\n    return 2\n"
NEW_ASSERT = "    def test_new(self):\n        self.assertEqual(mod.f(), 2)\n"


class Proof(unittest.TestCase):
    def test_a_test_written_with_a_fix_fails_on_the_code_before_it(self):
        repo = Repo()
        repo.stage({"pkg/mod.py": FIXED, "ad-hoc/workbench/test_mod.py": with_tests(NEW_ASSERT).replace("mod.f(), 1", "mod.f(), 2")})
        code, out = repo.run("--staged")
        self.assertEqual(code, 0, out)
        self.assertIn("RED     ad-hoc/workbench/test_mod.py::T.test_new", out)
        self.assertIn("[behaviour differs] AssertionError", out)
        self.assertIn("ok, 2 of 2 fail", out)                        # test_old was changed too, and fails the same way on the base

    def test_a_test_that_already_passes_on_the_base_is_not_a_proof_and_the_exit_is_one(self):
        repo = Repo()
        repo.stage({"ad-hoc/workbench/test_mod.py": with_tests("    def test_pins(self):\n        self.assertEqual(mod.f(), 1)\n")})
        code, out = repo.run("--staged")
        self.assertEqual(code, 1, out)
        self.assertIn("passes  ad-hoc/workbench/test_mod.py::T.test_pins", out)
        self.assertIn("NOT PROVEN", out)

    def test_only_the_methods_the_diff_touched_are_run(self):
        repo = Repo()
        repo.stage({"ad-hoc/workbench/test_mod.py": with_tests("    def test_pins(self):\n        self.assertEqual(mod.f(), 1)\n")})
        _, out = repo.run("--staged")
        self.assertNotIn("test_old", out)                            # untouched, so neither run nor listed

    def test_a_test_that_needs_code_the_base_does_not_have_is_red_and_says_why(self):
        repo = Repo()
        repo.stage({"pkg/mod.py": "def f():\n    return 1\n\n\ndef g():\n    return 3\n",
                    "ad-hoc/workbench/test_mod.py": with_tests("    def test_g(self):\n        self.assertEqual(mod.g(), 3)\n")})
        code, out = repo.run("--staged")
        self.assertEqual(code, 0, out)
        self.assertIn("[the code is not there yet] AttributeError", out)

    def test_a_test_module_that_cannot_load_on_the_base_is_red(self):
        repo = Repo()
        new_module = "import sys\nimport unittest\nfrom pathlib import Path\nsys.path.insert(0, str(Path(__file__).resolve().parents[2]))\nfrom pkg import brand_new\n\n\nclass N(unittest.TestCase):\n    def test_x(self):\n        self.assertEqual(brand_new.v, 1)\n"
        repo.stage({"pkg/brand_new.py": "v = 1\n", "ad-hoc/workbench/test_new.py": new_module})
        code, out = repo.run("--staged")
        self.assertEqual(code, 0, out)
        self.assertIn("RED     ad-hoc/workbench/test_new.py::N.test_x", out)
        self.assertIn("ImportError", out)

    def test_a_helper_module_the_commit_adds_beside_the_test_is_not_found_in_the_repo_that_runs_the_check(self):
        """Found on 0fa4541: the child's sys.path[0] was this repo's own ad-hoc/workbench, so a sibling the base did not have was imported from there
        and the tests passed on code that never held it. privacy_check.py exists in this repo and not in the toy base."""
        repo = Repo()
        body = "import sys\nimport unittest\nfrom pathlib import Path\nsys.path.insert(0, str(Path(__file__).resolve().parent))\nimport privacy_check\n\n\nclass H(unittest.TestCase):\n    def test_h(self):\n        self.assertEqual(privacy_check.V, 1)\n"
        repo.stage({"ad-hoc/workbench/privacy_check.py": "V = 1\n", "ad-hoc/workbench/test_h.py": body})
        code, out = repo.run("--staged")
        self.assertEqual(code, 0, out)
        self.assertIn("RED     ad-hoc/workbench/test_h.py::H.test_h", out)
        self.assertIn("ModuleNotFoundError", out)

    def test_a_skipped_test_is_not_a_proof(self):
        repo = Repo()
        repo.stage({"ad-hoc/workbench/test_mod.py": with_tests("    @unittest.skip('needs a real databook')\n    def test_real(self):\n        self.fail('never runs')\n")})
        code, out = repo.run("--staged")
        self.assertEqual(code, 1, out)
        self.assertIn("skipped ad-hoc/workbench/test_mod.py::T.test_real", out)

    def test_a_failing_subtest_counts_as_red(self):
        repo = Repo()
        body = "    def test_cases(self):\n        for want in (1, 2):\n            with self.subTest(want):\n                self.assertEqual(mod.f(), want)\n"
        repo.stage({"ad-hoc/workbench/test_mod.py": with_tests(body)})
        code, out = repo.run("--staged")
        self.assertEqual(code, 0, out)
        self.assertIn("RED     ad-hoc/workbench/test_mod.py::T.test_cases", out)


class OptOutsAndNotes(unittest.TestCase):
    def test_a_skip_with_a_reason_runs_nothing_and_prints_the_reason(self):
        repo = Repo()
        repo.stage({"ad-hoc/workbench/test_mod.py": with_tests("    def test_pins(self):\n        self.assertEqual(mod.f(), 1)\n")})
        code, out = repo.run("--staged", "--skip", "pure refactor, no behaviour change")
        self.assertEqual(code, 0, out)
        self.assertIn("NOT run, skipped on purpose: pure refactor, no behaviour change", out)

    def test_a_reason_too_short_to_be_one_is_refused(self):
        repo = Repo()
        repo.stage({"ad-hoc/workbench/test_mod.py": with_tests("    def test_pins(self):\n        self.assertEqual(mod.f(), 1)\n")})
        code, out = repo.run("--staged", "--skip", "x")
        self.assertEqual(code, 1, out)

    def test_a_code_change_with_no_test_is_a_note_and_not_a_failure(self):
        repo = Repo()
        repo.stage({"pkg/mod.py": FIXED})
        code, out = repo.run("--staged")
        self.assertEqual(code, 0, out)
        self.assertIn("1 code file(s) changed and no test was added or changed with them", out)

    def test_a_test_file_changed_outside_every_method_says_so_and_does_not_claim_no_test_changed(self):
        repo = Repo()
        repo.stage({"ad-hoc/workbench/test_mod.py": TEST_HEAD.replace("from pkg import mod\n", "from pkg import mod\n\nTABLE = [1, 2]\n")})
        code, out = repo.run("--staged")
        self.assertEqual(code, 0, out)
        self.assertIn("no test method in them was touched", out)
        self.assertNotIn("no test file changed", out)

    def test_nothing_changed_is_nothing_to_prove(self):
        code, out = Repo().run("--staged")
        self.assertEqual(code, 0, out)
        self.assertIn("no test file changed", out)


class OnACommit(unittest.TestCase):
    def test_a_commit_is_judged_against_its_parent(self):
        repo = Repo()
        repo.stage({"pkg/mod.py": FIXED, "ad-hoc/workbench/test_mod.py": with_tests(NEW_ASSERT)})
        rev = repo.commit("fix f")
        code, out = repo.run("--commit", rev)
        self.assertEqual(code, 0, out)
        self.assertIn(f"{rev} against {rev}^", out)
        self.assertIn("RED     ad-hoc/workbench/test_mod.py::T.test_new", out)

    def test_the_skip_line_of_the_commit_message_is_honoured(self):
        repo = Repo()
        repo.stage({"ad-hoc/workbench/test_mod.py": with_tests("    def test_pins(self):\n        self.assertEqual(mod.f(), 1)\n")})
        rev = repo.commit("move a test\n\nProve-red: skip the test only pins what the code already does")
        code, out = repo.run("--commit", rev)
        self.assertEqual(code, 0, out)
        self.assertIn("skipped on purpose: the test only pins what the code already does", out)

    def test_a_commit_whose_tests_pass_on_the_parent_is_not_proven(self):
        repo = Repo()
        repo.stage({"ad-hoc/workbench/test_mod.py": with_tests("    def test_pins(self):\n        self.assertEqual(mod.f(), 1)\n")})
        rev = repo.commit("add a pin")
        code, _ = repo.run("--commit", rev)
        self.assertEqual(code, 1)


class Helpers(unittest.TestCase):
    def test_touched_tests_maps_changed_lines_to_the_methods_that_hold_them(self):
        source = "import unittest\n\n\nclass A(unittest.TestCase):\n    def test_a(self):\n        x = 1\n        y = 2\n\n    def test_b(self):\n        pass\n\n    def helper(self):\n        pass\n"
        self.assertEqual(P.touched_tests(source, [(6, 6)]), ["A.test_a"])
        self.assertEqual(P.touched_tests(source, [(10, 10)]), ["A.test_b"])
        self.assertEqual(P.touched_tests(source, [(13, 13)]), [], "a helper is not a test")
        self.assertEqual(P.touched_tests(source, [(1, 13)]), ["A.test_a", "A.test_b"])
        self.assertEqual(P.touched_tests("def broken(:\n", [(1, 1)]), [])


if __name__ == "__main__":
    unittest.main(verbosity=1)
