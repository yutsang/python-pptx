"""CODEBASE.md names only what exists (2026-12-13). Free.

    python ad-hoc/workbench/test_codebase_index.py

The index is hand-written and carries no line numbers, which would be wrong after the next edit. What can still go wrong is a path or a name that was moved or
renamed, and an index that points at nothing is worse than none: the reader trusts it. So every path in the part above "## Module notes" must exist, and every
name in the table must be defined (a class, a function or a module-level assignment) in the file beside it. The module notes are history and are not checked.
"""
from __future__ import annotations

import ast
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
INDEX = ROOT / "CODEBASE.md"
ROW = re.compile(r"^\| `([^`]+)` \| (`([^`]+)`|-) \| .+ \|$")


def _index_part() -> str:
    text = INDEX.read_text(encoding="utf-8")
    return text.split("\n## Module notes", 1)[0]


def _defined(path: Path) -> set:
    tree = ast.parse(path.read_text(encoding="utf-8"))
    names = set()
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            names.add(node.name)
        elif isinstance(node, ast.Assign):
            names.update(t.id for t in node.targets if isinstance(t, ast.Name))
        elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
            names.add(node.target.id)
    return names


@unittest.skipUnless(INDEX.exists(), "CODEBASE.md is not in this copy of the repo")
class Index(unittest.TestCase):
    def test_the_table_has_rows(self):
        rows = [ROW.match(line) for line in _index_part().splitlines() if ROW.match(line)]
        self.assertGreaterEqual(len(rows), 20)

    def test_every_row_names_a_file_that_exists_and_a_name_that_is_defined_in_it(self):
        problems = []
        for line in _index_part().splitlines():
            m = ROW.match(line)
            if not m:
                continue
            path, name = m.group(1), m.group(3)
            full = ROOT / path
            if not full.is_file():
                problems.append(f"{path}: no such file")
            elif name and name not in _defined(full):
                problems.append(f"{path}: `{name}` is not defined at the top level of the file")
        self.assertEqual(problems, [], "\n" + "\n".join(problems))

    def test_every_path_written_in_the_index_part_exists(self):
        problems = []
        for token in re.findall(r"`([^`\s]+)`", _index_part()):
            looks_like_path = ("/" in token or token.endswith((".py", ".yml", ".md"))) and not token.startswith(("python", "--", "<")) and "*" not in token
            if looks_like_path and not (ROOT / token).exists():
                problems.append(token)
        self.assertEqual(problems, [], "a path in CODEBASE.md that is not in the repo: " + ", ".join(problems))

    def test_the_check_can_fail(self):
        self.assertFalse(ROW.match("| `a.py` | `x` | missing the last cell"))
        self.assertTrue(ROW.match("| `a.py` | - | a file only |"))
        self.assertNotIn("not_a_real_name_zz", _defined(ROOT / "fdd_agent.py"))
        self.assertIn("main", _defined(ROOT / "fdd_agent.py"))


if __name__ == "__main__":
    unittest.main(verbosity=1)
