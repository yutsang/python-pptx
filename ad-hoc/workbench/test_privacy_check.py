"""privacy_check.py: what a public repo must never hold, found in tracked files and in history (2026-12-13). Free; the repositories are built in a temp folder.

    python ad-hoc/workbench/test_privacy_check.py

A gate that cannot fail is not a gate, so most of this builds a small repository that breaks each rule and asserts the check names the rule and the place and
never the text that matched. The last test runs the check on this repository's own tracked files (skipped where there is no git checkout).
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import privacy_check as P  # noqa: E402


def git(root: Path, *args: str) -> None:
    subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@example.invalid", "-c", "commit.gpgsign=false", *args], cwd=root, check=True, capture_output=True)


class Repo:
    def __init__(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        git(self.root, "init", "-q", "-b", "main")

    def commit(self, files: dict, message: str = "x") -> None:
        for name, content in files.items():
            path = self.root / name
            path.parent.mkdir(parents=True, exist_ok=True)
            if isinstance(content, bytes):
                path.write_bytes(content)
            else:
                path.write_text(content, encoding="utf-8")
        git(self.root, "add", "-A")
        git(self.root, "commit", "-q", "-m", message)

    def remove(self, name: str) -> None:
        git(self.root, "rm", "-q", name)
        git(self.root, "commit", "-q", "-m", "remove")


class Rules(unittest.TestCase):
    def test_a_clean_repository_has_no_findings(self):
        repo = Repo()
        repo.commit({"a.py": "x = 1\n", "docs/readme.md": "hello\n", ".env.example": "KEY=\n", "fdd_utils/config.example.yml": "agent:\n  api_key: \"\"\n"})
        self.assertEqual(P.check_tracked(repo.root), [])
        self.assertEqual(P.check_history(repo.root), [])

    def test_each_forbidden_path_is_named_by_its_rule(self):
        repo = Repo()
        paths = ["client/book.xlsx", "deck.pptx", "scan.PDF", "photo.jpg", "fdd_utils/config.yml", ".env", ".env.local", "fdd_utils/output/run/x.txt",
                 "out/deck.pptx.delivery.json", "out/deck.pptx.lineage.json", "fdd_utils/output/usage.jsonl", "old_product/data/sessions/a/session.json",
                 "old_product/data/sessions/a/page_key", "old_product/data/sessions/a/events.jsonl", "old_product/config.yml"]
        repo.commit({p: b"x" for p in paths})
        found = {line.split(":")[0]: line for line in P.check_tracked(repo.root)}
        self.assertEqual(sorted(found), sorted(paths))
        self.assertIn("client-material file type", found["client/book.xlsx"])
        self.assertIn("per-machine config", found["fdd_utils/config.yml"])
        self.assertIn("environment file", found[".env.local"])

    def test_a_credential_is_found_by_place_and_kind_and_its_text_is_never_printed(self):
        repo = Repo()
        secret = "sk-" + "Q9x7LmZ2" * 4
        repo.commit({"module.py": f"import os\nTOKEN = '{secret}'\n", "notes.md": "-----BEGIN " + "RSA PRIVATE KEY-----\n"})   # split: this file is tracked and is read by the check too
        found = P.check_tracked(repo.root)
        self.assertEqual(sorted(found), ["module.py:2: an OpenAI-style key", "notes.md:1: a private key"])
        self.assertFalse(any(secret in line for line in found))

    def test_the_fake_values_the_tests_write_do_not_count_and_a_real_looking_neighbour_does(self):
        repo = Repo()
        fake = P.FAKE_VALUES[0]
        repo.commit({"test_a.py": f'TEXT = "api_key: {fake}"\nX = "{fake}"\nY = "api_key: {P.FAKE_VALUES[1]}"\n'})
        self.assertEqual(P.check_tracked(repo.root), [])
        repo.commit({"test_b.py": f'X = "{fake}" + "sk-' + "Zq8" * 10 + '"\n'})
        self.assertEqual(P.check_tracked(repo.root), ["test_b.py:1: an OpenAI-style key"])

    def test_a_binary_file_that_is_not_of_a_forbidden_type_is_not_read_as_text(self):
        repo = Repo()
        repo.commit({"data.bin": bytes(range(256)) * 4})
        self.assertEqual(P.check_tracked(repo.root), [])

    def test_history_finds_what_was_added_and_removed_again_and_tracked_files_do_not(self):
        repo = Repo()
        repo.commit({"keep.py": "x = 1\n"})
        repo.commit({"client/book.xlsx": b"x", "leak.py": "K = 'AKIA" + "ABCDEFGHIJKLMNOP" + "'\n"})
        repo.remove("client/book.xlsx")
        repo.remove("leak.py")
        self.assertEqual(P.check_tracked(repo.root), [])
        history = P.check_history(repo.root)
        self.assertEqual(len(history), 2, history)
        self.assertTrue(any(h.startswith("history, client/book.xlsx: a client-material") for h in history), history)
        self.assertTrue(any("leak.py" in h and "an AWS access key id" in h and "first seen in" in h for h in history), history)

    def test_the_command_line_exits_one_on_a_finding_and_zero_on_a_clean_repository(self):
        clean, dirty = Repo(), Repo()
        clean.commit({"a.py": "x = 1\n"})
        dirty.commit({"a.py": "x = 1\n", "b.xlsx": b"x"})
        self.assertEqual(P.main(["--root", str(clean.root)]), 0)
        self.assertEqual(P.main(["--root", str(dirty.root), "--history"]), 1)

    def test_a_folder_that_is_not_a_checkout_is_not_a_failure(self):
        with tempfile.TemporaryDirectory() as folder:
            self.assertEqual(P.main(["--root", folder]), 0)


class BeforeACommit(unittest.TestCase):
    def test_a_file_it_must_not_hold_is_stopped_at_the_commit(self):
        repo = Repo()
        here = Path("ad-hoc/workbench")
        (repo.root / here / "hooks").mkdir(parents=True)
        for name in ("privacy_check.py", "hooks/pre-commit"):
            shutil.copy(HERE / name, repo.root / here / name)
        repo.commit({"a.py": "x = 1\n"})
        git(repo.root, "config", "core.hooksPath", here.as_posix() + "/hooks")
        repo.commit({"b.py": "x = 2\n"})
        with self.assertRaises(subprocess.CalledProcessError) as stopped:
            repo.commit({"old_product/config.yml": "a: 1\n"})
        self.assertIn(b"old_product/config.yml: a per-machine config", stopped.exception.stdout + stopped.exception.stderr)
        self.assertEqual(len(P._git(repo.root, "log", "--oneline").splitlines()), 2)


class ThisRepository(unittest.TestCase):
    def test_the_product_before_this_one_is_ignored_wherever_a_machine_still_has_it(self):
        """The review of e49c431: its folder's own .gitignore went with the folder, and `git add -A` took in the config.yml with the key."""
        if not (P.ROOT / ".git").exists():
            self.skipTest("not a git checkout (the company folder is a copy)")
        for path in ("fdd_agentic_v2/config.yml", "fdd_agentic_v2/data/sessions/a/session.json", "zz_fdd_utils/config.yml", "fdd_utils/config.yml", "fdd_utils/data/sessions/a/session.json"):
            self.assertEqual(subprocess.run(["git", "check-ignore", "-q", path], cwd=P.ROOT).returncode, 0, path)

    def test_the_files_this_repository_tracks_hold_nothing_it_must_not(self):
        if not (P.ROOT / ".git").exists():
            self.skipTest("not a git checkout (the company folder is a copy)")
        self.assertEqual(P.check_tracked(P.ROOT), [])


if __name__ == "__main__":
    unittest.main(verbosity=1)
