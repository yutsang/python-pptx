"""Free. What a public repo must never hold, found in the files git tracks and, with --history, in everything it has ever held (2026-12-13).

    python ad-hoc/workbench/privacy_check.py              the files tracked now: forbidden types and paths, credential patterns in their text
    python ad-hoc/workbench/privacy_check.py --history    also every path ever added on any branch, and the credential patterns in every diff

Why: the repo is public. A client workbook, a deck, config.yml or a key that is pushed once stays in the history for whoever cloned it, so what protects
it has to be more than one machine's hook. This is the part of the check that a public repo can carry and a stranger's clone can run. It cannot carry a
list of client names (the list would be the leak), so that check stays in the maintainer's local hook. In CI it runs after a push, so there it finds a leak and
does not stop one. Before a commit it does, once a clone has been told so (the files looked at are those in the index):

    git config core.hooksPath ad-hoc/workbench/hooks

GitHub's own secret scanning and push protection (Settings > Code security) are the layer behind both.

It prints the rule and the place (path, or path:line for a pattern), never the text that matched. Exit 1 when anything is found.
"""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
from pathlib import Path
from typing import Iterable, List, Optional, Tuple

ROOT = Path(__file__).resolve().parents[2]

#: types that carry a client's material (the .gitignore holds the same list; this holds it where a clone that has no .gitignore of ours would not)
FORBIDDEN_SUFFIXES = (".xlsx", ".xlsm", ".xls", ".pptx", ".ppt", ".pdf", ".docx", ".doc", ".jpg", ".jpeg", ".png", ".gif", ".heic", ".zip",
                      ".pkl", ".pickle", ".bak", ".db", ".sqlite")
#: the maintainer's per-machine files and the run's outputs
#: (session.json holds a report with its figures, page_key opens it on the page; both were unknown here until the review of e49c431, which found them in a folder no rule ignored)
FORBIDDEN_NAMES = ("config.yml", "config.json", "usage.jsonl", "activity.jsonl", "events.jsonl", "page_errors.jsonl", "session.json", "page_key")
FORBIDDEN_SUFFIXES_OF_RUN_FILES = (".delivery.json", ".lineage.json", ".reexport.json")
FORBIDDEN_FOLDERS = ("fdd_utils/output/", "fdd_utils/data/", "fdd_utils/logs/")
ALLOWED_PATHS: Tuple[str, ...] = ()               # a path that must be here on purpose: name it exactly, with the reason beside it

#: credential shapes. The values are never printed.
SECRET_PATTERNS = {
    "an OpenAI-style key": re.compile(r"sk-[A-Za-z0-9_-]{20,}"),
    "an AWS access key id": re.compile(r"AKIA[0-9A-Z]{16}"),
    "a private key": re.compile(r"-----BEGIN [A-Z ]*PRIVATE KEY-----"),
    "an api_key with a value": re.compile(r"api_key: *\"?[A-Za-z0-9_-]{24,}"),
    "a bearer token": re.compile(r"Bearer [A-Za-z0-9._-]{24,}"),
    "a GitHub token": re.compile(r"gh[pousr]_[A-Za-z0-9]{30,}"),
    "a Slack token": re.compile(r"xox[baprs]-[A-Za-z0-9-]{10,}"),
    "a Google API key": re.compile(r"AIza[0-9A-Za-z_-]{35}"),
}
#: the values the tests write on purpose to prove a key is redacted. Exact strings, so a real key cannot hide behind a test's file name.
FAKE_VALUES = ("sk-THISISASECRETKEYVALUE0123456789", "nothing-secret-here-but-it-is-a-config")
MAX_TEXT_BYTES = 2_000_000


def _git(root: Path, *args: str) -> str:
    return subprocess.run(["git", *args], cwd=root, capture_output=True, text=True, encoding="utf-8", errors="replace", check=True).stdout


def forbidden_path(path: str) -> Optional[str]:
    """The rule a path breaks, or None."""
    if path in ALLOWED_PATHS:
        return None
    low = path.lower()
    name = low.rsplit("/", 1)[-1]
    if low.endswith(FORBIDDEN_SUFFIXES):
        return "a client-material file type (" + low.rsplit(".", 1)[-1] + ")"
    if name in FORBIDDEN_NAMES:
        return "a per-machine config or log (" + name + ")"
    if name == ".env" or (name.startswith(".env.") and name != ".env.example"):
        return "an environment file"
    if low.endswith(FORBIDDEN_SUFFIXES_OF_RUN_FILES):
        return "a run output (" + name.rsplit(".", 2)[-2] + "." + name.rsplit(".", 1)[-1] + ")"
    if any(low.startswith(f) or ("/" + f) in low for f in FORBIDDEN_FOLDERS):
        return "a file under the run's output folder"
    return None


def secret_in(line: str) -> Optional[str]:
    """The kind of credential a line holds, or None. A value in FAKE_VALUES does not count."""
    for kind, pattern in SECRET_PATTERNS.items():
        for match in pattern.finditer(line):
            if not any(fake in match.group(0) for fake in FAKE_VALUES):
                return kind
    return None


def check_tracked(root: Path = ROOT) -> List[str]:
    findings: List[str] = []
    for path in _git(root, "ls-files", "-z").split("\0"):
        if not path:
            continue
        rule = forbidden_path(path)
        if rule:
            findings.append(f"{path}: {rule}")
            continue
        full = root / path
        try:
            if not full.is_file() or full.stat().st_size > MAX_TEXT_BYTES:
                continue
            text = full.read_text(encoding="utf-8")
        except (OSError, UnicodeDecodeError):
            continue                                                  # a binary file that is not of a forbidden type: its type is the check
        for number, line in enumerate(text.splitlines(), 1):
            kind = secret_in(line)
            if kind:
                findings.append(f"{path}:{number}: {kind}")
    return findings


def check_history(root: Path = ROOT) -> List[str]:
    """Every path ever added on any branch, and every added line of every diff."""
    findings: List[str] = []
    seen = set()
    for path in _git(root, "log", "--all", "--diff-filter=A", "--name-only", "--format=", "-z").split("\0"):
        if path and path not in seen:
            seen.add(path)
            rule = forbidden_path(path)
            if rule:
                findings.append(f"history, {path}: {rule}")
    commit, current = "", ""
    patch = _git(root, "log", "--all", "-p", "--no-color", "--format=COMMIT %h")
    reported = set()
    for line in patch.splitlines():
        if line.startswith("COMMIT "):
            commit = line.split(" ", 1)[1]
        elif line.startswith("+++ b/"):
            current = line[6:]
        elif line.startswith("+") and not line.startswith("+++"):
            kind = secret_in(line)
            if kind and (current, kind) not in reported:
                reported.add((current, kind))
                findings.append(f"history, {current} (first seen in {commit}): {kind}")
    return findings


def main(argv: Optional[Iterable[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--history", action="store_true", help="also every path ever added and every added line of every diff")
    parser.add_argument("--root", default=str(ROOT), help="the repository to check (default: this one)")
    args = parser.parse_args(list(argv) if argv is not None else None)
    root = Path(args.root)
    try:
        findings = check_tracked(root) + (check_history(root) if args.history else [])
    except (OSError, subprocess.CalledProcessError) as exc:
        print(f"privacy_check: not a git checkout, nothing to check ({type(exc).__name__})")
        return 0
    for item in findings:
        print("FOUND  " + item)
    print(f"privacy_check: {len(findings)} finding(s) in the {'tracked files and the history' if args.history else 'tracked files'}")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
