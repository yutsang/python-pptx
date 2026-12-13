"""Free. Does the test a commit adds or changes fail on the code from before the commit? (2026-12-13)

    python ad-hoc/workbench/prove_red.py --staged             the tests in the index, against HEAD (run it before `git commit`)
    python ad-hoc/workbench/prove_red.py --commit 70d43a5     the tests of that commit, against its parent
    python ad-hoc/workbench/prove_red.py --staged --skip "pure rename, no behaviour change"

Why: a test that has never failed has not shown it can. Every fix round of this repo did the check by hand (unpack HEAD, put the new test over it, watch
it fail); this does it the same way and prints what it saw. It unpacks the base into a temp folder, puts only the changed test files over it, and runs
only the test METHODS the diff touched (an added line inside the method, found with the ast), with the offline provider block on.

Each touched test is one of:
  RED     failed or errored on the base. The reason is printed: "the code is not there yet" (ImportError, AttributeError, NameError: right for a new
          feature, weak for a bug fix) or "behaviour differs" (an assertion or another error: the proof a bug fix wants).
  passes  passed on the base: it pins what already worked. Fine for a refactor, no proof for a fix.
  skipped it needs material this machine does not have, so nothing is proven here.
Exit 1 when tests were touched and none is RED; 0 when one is, when nothing was touched (a note says so), or when a skip reason was given:
--skip "reason" (at least 8 characters), or in --commit mode a `Prove-red: skip <reason>` line in the commit message.

Limits, on purpose: only the changed test files go over the base, so a test that needs a sibling helper changed in the same commit is RED for that reason
(the kind says "not there yet"); a touched test that depends on a gitignored file is `skipped`, as it is in a clean clone. Not a flake detector.
"""
from __future__ import annotations

import argparse
import ast
import contextlib
import importlib.util
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile
import unittest
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple

ROOT = Path(__file__).resolve().parents[2]
MISSING_CODE = ("ImportError", "ModuleNotFoundError", "AttributeError", "NameError")
SKIP_RE = re.compile(r"(?mi)^Prove-red:\s*skip\b[\s:\-\u2014]*(\S.{7,})$")
CHILD_TIMEOUT = 900


def _git(root: Path, *args: str) -> bytes:
    return subprocess.run(["git", *args], cwd=root, capture_output=True, check=True).stdout


def _text(raw: bytes) -> str:
    return raw.decode("utf-8", errors="replace")


def is_test_file(path: str) -> bool:
    name = path.rsplit("/", 1)[-1]
    return name.startswith("test_") and name.endswith(".py")


def _diff_args(base: str, head: Optional[str]) -> List[str]:
    return ["diff", "--cached", "--no-renames"] if head is None else ["diff", "--no-renames", base, head]


def changed_paths(root: Path, base: str, head: Optional[str]) -> List[str]:
    out = _git(root, *_diff_args(base, head), "--name-only", "--diff-filter=AM", "-z")
    return [p for p in _text(out).split("\0") if p]


def added_ranges(root: Path, base: str, head: Optional[str], path: str) -> List[Tuple[int, int]]:
    """The line ranges, in the new file, that the diff added or changed."""
    out = _text(_git(root, *_diff_args(base, head), "-U0", "--", path))
    ranges = []
    for match in re.finditer(r"^@@ -\S+ \+(\d+)(?:,(\d+))? @@", out, re.M):
        start, count = int(match.group(1)), int(match.group(2) if match.group(2) is not None else 1)
        if count:
            ranges.append((start, start + count - 1))
    return ranges


def new_source(root: Path, head: Optional[str], path: str) -> bytes:
    return _git(root, "show", (":" + path) if head is None else f"{head}:{path}")


def touched_tests(source: str, ranges: Iterable[Tuple[int, int]]) -> List[str]:
    """`Class.method` of every test method of a top-level class that holds a line the diff added or changed."""
    ranges = list(ranges)
    try:
        tree = ast.parse(source)
    except SyntaxError:
        return []
    found = []
    for node in tree.body:
        if not isinstance(node, ast.ClassDef):
            continue
        for item in node.body:
            if isinstance(item, (ast.FunctionDef, ast.AsyncFunctionDef)) and item.name.startswith("test"):
                first = min([item.lineno] + [d.lineno for d in item.decorator_list])
                if any(a <= item.end_lineno and b >= first for a, b in ranges):
                    found.append(f"{node.name}.{item.name}")
    return found


def build_tree(root: Path, base: str, overlay: Dict[str, bytes], dest: Path) -> None:
    raw = _git(root, "archive", "--format=tar", base)
    with tarfile.open(fileobj=io.BytesIO(raw)) as tar:
        tar.extractall(dest)                                         # noqa: S202 -- our own repo's archive, into a folder this run made
    for path, blob in overlay.items():
        target = dest / path
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(blob)


# --------------------------------------------------------------------------- the child: runs in the unpacked tree, never in this repo

def _child(tree: str, spec_path: str, out_path: str) -> int:
    sys.path.insert(0, tree)
    spec = json.loads(Path(spec_path).read_text(encoding="utf-8"))
    try:
        from fdd_utils import run_identity
        block = run_identity.offline_provider_block()
    except Exception:                                                # noqa: BLE001 -- a base without it (or a toy tree) runs without the block
        block = contextlib.nullcontext()
    results: Dict[str, List[str]] = {}

    class Result(unittest.TestResult):
        status: List[str] = ["passes", ""]

        def _bad(self, test, err):
            lines = [line for line in self._exc_info_to_string(err, test).strip().splitlines() if line.strip()]
            self.status = ["red", lines[-1][:200] if lines else "failed"]

        def addFailure(self, test, err):                             # noqa: N802
            super().addFailure(test, err); self._bad(test, err)

        def addError(self, test, err):                               # noqa: N802
            super().addError(test, err); self._bad(test, err)

        def addSubTest(self, test, subtest, err):                    # noqa: N802
            super().addSubTest(test, subtest, err)
            if err is not None:
                self._bad(test, err)

        def addSkip(self, test, reason):                             # noqa: N802
            super().addSkip(test, reason); self.status = ["skipped", str(reason)[:120]]

    with block:
        for path, names in spec.items():
            full = Path(tree) / path
            sys.path.insert(0, str(full.parent))
            try:
                module_spec = importlib.util.spec_from_file_location(full.stem, full)
                module = importlib.util.module_from_spec(module_spec)
                sys.modules[full.stem] = module
                module_spec.loader.exec_module(module)
            except BaseException as exc:                             # noqa: BLE001 -- a test module that cannot load on the base is the strongest red there is
                for name in names:
                    results[f"{path}::{name}"] = ["red", f"{type(exc).__name__}: {str(exc)[:150]}"]
                continue
            for name in names:
                cls_name, method = name.split(".", 1)
                result = Result()
                try:
                    unittest.TestSuite([getattr(module, cls_name)(method)]).run(result)
                except BaseException as exc:                         # noqa: BLE001
                    result.status = ["red", f"{type(exc).__name__}: {str(exc)[:150]}"]
                results[f"{path}::{name}"] = result.status
    Path(out_path).write_text(json.dumps(results), encoding="utf-8")
    return 0


def run_on_base(root: Path, base: str, overlay: Dict[str, bytes], spec: Dict[str, List[str]]) -> Dict[str, List[str]]:
    work = Path(tempfile.mkdtemp(prefix="prove_red_"))
    try:
        tree = work / "tree"
        tree.mkdir()
        build_tree(root, base, overlay, tree)
        (work / "spec.json").write_text(json.dumps(spec), encoding="utf-8")
        env = {k: v for k, v in os.environ.items() if k != "PYTHONPATH"}
        # -I: this script lives in the REAL repo's ad-hoc/workbench, and without it that folder is sys.path[0] of the child, so a sibling module that the
        # base does not have (privacy_check.py, added by the very commit under test) is found there and the test passes on code that never had it.
        # Found by running it on 0fa4541: 9 tests "passed on the base" that could not even be imported there. -X utf8 because -I ignores PYTHONUTF8.
        proc = subprocess.run([sys.executable, "-I", "-X", "utf8", str(Path(__file__).resolve()), "--child", str(tree), str(work / "spec.json"), str(work / "out.json")],
                              cwd=tree, env=env, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=CHILD_TIMEOUT)
        if not (work / "out.json").exists():
            raise RuntimeError("the child run produced no result: " + (proc.stderr or proc.stdout)[-400:])
        return json.loads((work / "out.json").read_text(encoding="utf-8"))
    finally:
        shutil.rmtree(work, ignore_errors=True)


def judge(results: Dict[str, List[str]]) -> Tuple[List[str], int]:
    lines, red = [], 0
    for key in sorted(results):
        status, why = results[key]
        if status == "red":
            red += 1
            kind = "the code is not there yet" if why.split(":")[0].rsplit(".", 1)[-1] in MISSING_CODE else "behaviour differs"
            lines.append(f"  RED     {key}    [{kind}] {why}")
        elif status == "skipped":
            lines.append(f"  skipped {key}    ({why}) nothing proven here")
        else:
            lines.append(f"  passes  {key}    (it passed on the base: it pins what already worked)")
    return lines, red


def main(argv: Optional[Iterable[str]] = None) -> int:
    argv = list(argv) if argv is not None else sys.argv[1:]
    if argv[:1] == ["--child"]:
        return _child(*argv[1:4])
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    which = parser.add_mutually_exclusive_group(required=True)
    which.add_argument("--staged", action="store_true", help="the tests in the index, against HEAD")
    which.add_argument("--commit", metavar="REV", help="the tests of REV, against its parent")
    parser.add_argument("--skip", metavar="REASON", default="", help="no proof wanted for this change (a refactor); the reason is printed")
    parser.add_argument("--root", default=str(ROOT))
    args = parser.parse_args(argv)
    root = Path(args.root)
    if args.staged:
        base, head, message = "HEAD", None, ""
    else:
        base, head = args.commit + "^", args.commit
        message = _text(_git(root, "log", "-1", "--format=%B", args.commit))
    skip = args.skip.strip() or (SKIP_RE.search(message).group(1).strip() if SKIP_RE.search(message) else "")

    paths = changed_paths(root, base, head)
    spec: Dict[str, List[str]] = {}
    overlay: Dict[str, bytes] = {}
    for path in paths:
        if not is_test_file(path):
            continue
        blob = new_source(root, head, path)
        names = touched_tests(_text(blob), added_ranges(root, base, head, path))
        if names:
            spec[path], overlay[path] = names, blob
    code = [p for p in paths if p.endswith(".py") and not is_test_file(p)]
    count = sum(len(v) for v in spec.values())
    label = "index" if head is None else head
    if not spec:
        test_files = [p for p in paths if is_test_file(p)]
        if test_files:
            note = (f"{len(test_files)} test file(s) changed but no test method in them was touched: a row of a table, a fixture or a helper is not judged here, "
                    "so it is not proven by this check")
        else:
            note = f"{len(code)} code file(s) changed and no test was added or changed with them" if code else "no test file changed"
        print(f"prove_red: {label}: nothing to prove ({note})")
        return 0
    if skip:
        if len(skip) < 8:
            print("prove_red: the skip reason is too short to be one (8 characters at least)")
            return 1
        print(f"prove_red: {label}: {count} touched test(s) NOT run, skipped on purpose: {skip}")
        return 0
    results = run_on_base(root, base, overlay, spec)
    lines, red = judge(results)
    print(f"prove_red: {label} against {base}: {count} touched test(s) in {len(spec)} file(s)")
    print("\n".join(lines))
    if red:
        print(f"prove_red: ok, {red} of {count} fail on the code before the change")
        return 0
    print(f"prove_red: NOT PROVEN, none of the {count} touched test(s) fails on the code before the change (--skip \"reason\" if that is the point)")
    return 1


if __name__ == "__main__":
    sys.exit(main())
