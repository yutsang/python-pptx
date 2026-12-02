"""Free; no model call. One command to run after a new version has been copied over this folder, and one block to paste back.

    python ad-hoc/workbench/verify_update.py                       the folder is complete and clean, and the gate is green (about 3 minutes)
    python ad-hoc/workbench/verify_update.py --since ship-20261120  and what the agent path does is what it did at that tag (5 to 15 minutes more)
    python ad-hoc/workbench/verify_update.py --since TAG --deck     and the scripted whole deck of every book, slide by slide (hours)
    python ad-hoc/workbench/verify_update.py --styles --no-gate     only: does processing.read_cell_styles (on or off) change what any book gives

What each step is:
    FOLDER  stale_files.py: .py/.yml files here that main does not have, files of main that are not here, and files that are here with
            other content than main's (a copy laid over an older folder keeps what main deleted, and a partial copy lacks what it did not
            carry, or leaves an older version of a file whose name is the same)
    GATE    migration_checks.py: the whole offline test gate
    STYLES  baseline_snapshot.py twice on the same code, once with the cell-style pass off and once on (the environment variable is set for
            those two commands only, nothing is left set in your window): contracts, the verdict on every generated sentence and the
            saved sessions of every book, and what differs is named by book and account
    SINCE   slim_compare.py: the code of tag TAG is built next to this folder, both snapshot the databooks, and the two are compared
            (contracts, the verdict on every generated sentence, the saved paid sessions; with --deck also the decks). A change that was
            meant to alter what the verifier says shows up here as differences; say so when you paste it back.

The full output of every step goes to fdd_utils/output/verify_<time>.log; what is printed is the part that answers.
"""
from __future__ import annotations

import argparse
import subprocess
import sys
import time
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))


def run_and_show(cmd: List[str], cwd: Path, show: Callable[[str], bool], log, env_extra: Optional[Dict[str, str]] = None) -> Tuple[int, List[str]]:
    """Run cmd, write every line to `log`, print the lines `show` accepts as they come, and return (exit code, all lines).
    `env_extra` is set for this command alone."""
    import os
    env = dict(os.environ)
    env.update(env_extra or {})
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    proc = subprocess.Popen(cmd, cwd=str(cwd), env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8",
                            errors="replace", bufsize=1)
    lines: List[str] = []
    assert proc.stdout is not None
    for raw in proc.stdout:
        line = raw.rstrip("\n").split("\r")[-1]
        if not line.strip():
            continue
        lines.append(line)
        log.write(line + "\n")
        log.flush()
        if show(line):
            print(line, flush=True)
    return proc.wait(), lines


def show_gate(line: str) -> bool:
    return line.startswith(("FAIL", "NOT GREEN", "ALL GREEN")) or line.startswith("      x")


def show_compare(line: str) -> bool:
    """A book being read (` name ...`), the result block, and the lines that say what differs."""
    if line.startswith(" ") and not line.startswith("  ") and line.rstrip().endswith("..."):
        return True
    if "==== RESULT ====" in line or " DIFFERENCE LINE(S)" in line:
        return True
    return line.startswith(("code that took", "books compared", "IDENTICAL", "NOT A COMPARISON", "no verdict", "PROBLEM")) or (
        line.startswith("  ") and ("differ" in line or " was " in line))


def show_styles(line: str) -> bool:
    """A book being read (`  name ...`), the verdict, and the lines that say what differs."""
    if line.startswith("  ") and line.rstrip().endswith("...") and "contracts" not in line:
        return True
    return line.startswith(("IDENTICAL", "snapshot code", "no snapshot")) or " DIFFERENCE LINE" in line or (
        line.startswith("  ") and ("differ" in line or " was " in line or "ERROR" in line))


def styles_verdict(lines: List[str]) -> Tuple[bool, str]:
    """The cell-style comparison from the lines of `baseline_snapshot.py check` (it prints IDENTICAL, or the count of difference lines
    and then the lines, and the per-book table only when there is no difference)."""
    books = sum(1 for l in lines if " contracts " in l and " sentences " in l)
    if any(l.startswith("IDENTICAL") for l in lines):
        return True, f"the cell-style pass on or off changes nothing on the {books} books read (contracts, sentence verdicts, saved sessions)"
    head = next((l.strip() for l in lines if " DIFFERENCE LINE" in l), "")
    if head:
        return False, head + ": the lines below name the book and the account"
    return False, "no verdict: the comparison did not finish (see the log)"


def gate_verdict(lines: List[str]) -> Tuple[bool, str]:
    last = next((l for l in reversed(lines) if l.startswith(("ALL GREEN", "NOT GREEN"))), "")
    return last.startswith("ALL GREEN"), last or "the gate printed no verdict"


def compare_verdict(lines: List[str]) -> Tuple[bool, str]:
    after = lines[next((i for i, l in enumerate(lines) if "==== RESULT ====" in l), len(lines)):]
    text = " | ".join(l.strip() for l in after[1:6])
    if any(l.startswith("IDENTICAL") for l in after):
        return True, text
    return False, text or "no result block: the comparison did not finish (see the log)"


def folder_verdict() -> Tuple[bool, List[str]]:
    import stale_files as sf
    manifest = sf.manifest_paths(sf.MANIFEST.read_text(encoding="utf-8"))
    extra, missing = sf.compare(ROOT, manifest)
    differ = sf.changed(ROOT, sf.hash_manifest(sf.HASHES.read_text(encoding="utf-8"))) if sf.HASHES.exists() else []
    lines = [f"NOT IN MAIN: {len(extra)}   IN MAIN, NOT HERE: {len(missing)}   DIFFERENT FROM MAIN: {len(differ)}"]
    lines += [f"    not in main: {p}" for p in extra[:15]] + [f"    missing here: {p}" for p in missing[:15]] + [f"    not main's version: {p}" for p in differ[:15]]
    if len(extra) > 15 or len(missing) > 15 or len(differ) > 15:
        lines.append("    ... (python ad-hoc/workbench/stale_files.py lists all)")
    return not extra and not missing and not differ, lines


def fingerprints() -> str:
    try:
        sys.path.insert(0, str(ROOT))
        import entity_trial
        from fdd_utils.agent import book
        return f"code {entity_trial.code_fingerprint()['short']}   product {book.code_fingerprint()['short']}"
    except Exception as exc:                                              # noqa: BLE001
        return f"fingerprint unavailable ({type(exc).__name__})"


def main(argv: Optional[List[str]] = None) -> int:
    try:
        sys.stdout.reconfigure(errors="replace")                         # type: ignore[attr-defined]
    except Exception:                                                    # noqa: BLE001
        pass
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--since", default="", metavar="TAG", help="also compare what the agent path does with the code of this tag")
    ap.add_argument("--deck", action="store_true", help="with --since: the scripted whole deck of every book too (hours)")
    ap.add_argument("--dir", default="", help="with --since: the folder of databooks (default: databooks if it exists)")
    ap.add_argument("--old", default="", help="with --since: where the old code is built (default: next to this folder)")
    ap.add_argument("--styles", action="store_true", help="also: does processing.read_cell_styles (on or off) change what any book gives")
    ap.add_argument("--no-gate", action="store_true", help="leave out the gate (about 3 minutes), for a run that is only the comparison")
    args = ap.parse_args(argv)
    sys.path.insert(0, str(ROOT))
    out = ROOT / "fdd_utils" / "output"
    out.mkdir(parents=True, exist_ok=True)
    log_path = out / f"verify_{time.strftime('%Y%m%d_%H%M%S')}.log"
    results: Dict[str, Tuple[bool, str]] = {}
    with log_path.open("w", encoding="utf-8") as log:
        print(f"VERIFY UPDATE  {time.strftime('%Y-%m-%d %H:%M')}   {fingerprints()}", flush=True)
        print("\n=== 1  FOLDER: complete, and nothing in it that main does not have", flush=True)
        ok, lines = folder_verdict()
        print("\n".join(lines))
        results["FOLDER"] = (ok, lines[0])
        if not args.no_gate:
            print("\n=== 2  GATE: the offline tests (about 3 minutes)", flush=True)
            code, lines = run_and_show([sys.executable, str(HERE / "migration_checks.py")], ROOT, show_gate, log)
            results["GATE"] = gate_verdict(lines)
        if args.styles:
            books = Path(args.dir).resolve() if args.dir else ((ROOT / "databooks") if (ROOT / "databooks").exists() else ROOT)
            snap = [sys.executable, str(HERE / "baseline_snapshot.py")]
            flags = ["--no-deck", "--dir", str(books)]
            print("\n=== 3  STYLES: every book read with the cell-style pass off, then on", flush=True)
            code, lines = run_and_show(snap + ["save", "styles-off"] + flags, ROOT, show_styles, log, {"FDD_READ_CELL_STYLES": "0"})
            if code != 0:
                results["STYLES"] = (False, "the snapshot with the pass off did not finish (see the log)")
            else:
                code, lines = run_and_show(snap + ["check", "styles-off"] + flags, ROOT, show_styles, log, {"FDD_READ_CELL_STYLES": "1"})
                results["STYLES"] = styles_verdict(lines)
        if args.since:
            slim = [sys.executable, str(HERE / "slim_compare.py")]
            print(f"\n=== 4  SINCE {args.since}: the old code is built next to this folder", flush=True)
            code, lines = run_and_show(slim + ["prepare", "--tag", args.since, "--again"] + (["--old", args.old] if args.old else []), ROOT,
                                       lambda l: l.startswith(("OLD TREE", "  files of tag", "PROBLEM", "OK.", "the download", "put the zip")), log)
            if code != 0:
                problem = next((l for l in lines if l.startswith(("PROBLEM", "the download", "put the zip"))), "see the log")
                results["SINCE"] = (False, f"the old code of {args.since} could not be built: {problem}")
            else:
                print(f"=== 4  SINCE {args.since}: both sides read the databooks (a book per line)", flush=True)
                flags = (["--deck"] if args.deck else []) + (["--dir", args.dir] if args.dir else []) + (["--old", args.old] if args.old else [])
                code, lines = run_and_show(slim + ["run"] + flags, ROOT, show_compare, log)
                results["SINCE"] = compare_verdict(lines)
        print(f"\n==== VERIFY UPDATE RESULT   {fingerprints()}")
        for name, (ok, text) in results.items():
            print(f"{name:7s} {'PASS' if ok else 'FAIL'}   {text}")
        if args.styles and results.get("STYLES", (False, ""))[0]:
            print("to turn the pass on: python ad-hoc\\workbench\\config_report.py --set processing.read_cell_styles=true")
        if not args.since:
            print("SINCE   not run (add --since TAG to compare with an earlier version)")
        else:
            import slim_compare
            print(f"the old code stays in {args.old or slim_compare.default_old_tree()} and holds a copy of your config.yml: delete that folder when you are done")
        print(f"full output: {log_path}")
    return 0 if all(ok for ok, _ in results.values()) else 1


if __name__ == "__main__":
    raise SystemExit(main())
