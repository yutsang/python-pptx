"""The one acceptance run of step 4 with agent.explore (paid): key findings on books the work was not tuned on, judged against a line written
before the run. Written 2026-12-07 after seven runs on the same two books; the owner asked what the testing was for and when it ends.

    python ad-hoc/workbench/acceptance_findings.py --dir databooks --exclude <book used before> --exclude <another> [--comments 12]

It picks two Portfolio II entity books and one Portfolio I entity book (the first by name, the books named in --exclude left out; --books picks
by part of a name instead), reads a Portfolio I book with its roll-up as the app does, and runs `fdd_agent.py findings --explore` on each, without
the survey. Each run is kept as acceptance_<n>.txt/.json in the folder it is run from. acceptance_summary.txt says, book by book, Python's part
of the line:

    every area answered (none not_looked), the run not stopped by an error, at least one finding, and no finding left with a figure or words
    that Python flagged (a figure that does not recompute, mixes a part-year with a full year or gives a number the other sign; words with a
    rise or fall the wrong way, a number not worked out or a sign put on).

The last part of the line is a person's: of the findings in the three files, at least half could go into the report as they stand. Pass, and
step 4 with agent.explore is turned on; fail, and it stays off and the work stops.

--comments N also writes the first N accounts of the first book with the adviser's writer (book --buyside --no-deck), each paragraph with how its
sentences were judged, to acceptance_comments.txt: the owner reads them for whether they still read as a template, restate the figures or are
worded stiffly (2026-12-07). The files hold the workbooks' text: they stay on the machine that ran them.

--only-comments skips the findings; --before also writes the same accounts with the writer as it is, without --buyside, to
acceptance_comments_before.txt, so the two are read side by side on one book read the same way (2026-12-07, after the acceptance:
three paragraphs of twelve ended with their balance again, fixed in the controller).
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(HERE))


def pick(books: Sequence[Path], rollups: set, exclude: Sequence[str] = (), only: Sequence[str] = (), from_two: int = 2, from_one: int = 1) -> List[Path]:
    """The books to run: those named by --books, or the first `from_two` Portfolio II and `from_one` Portfolio I entity books by name, a roll-up
    and a book whose name holds an --exclude left out."""
    import inspect_databook as I
    entities = [p for p in sorted(books) if p not in rollups and (I.parse_portfolio_filename(p.name) or {}).get("entity_name")
                and not any(x and x in p.name for x in exclude)]
    if only:
        return [p for p in entities if any(x and x in p.name for x in only)]
    of = lambda n: [p for p in entities if (I.parse_portfolio_filename(p.name) or {}).get("portfolio") == n]   # noqa: E731
    return of("II")[:from_two] + of("I")[:from_one]


def verdict(result: Dict[str, Any]) -> Tuple[bool, List[str]]:
    """Python's part of the line for one run (findings_run.json): (passed, what failed)."""
    failed: List[str] = []
    if result.get("error"):
        failed.append(f"stopped: {str(result['error'])[:80]}")
    not_looked = [k for k, a in (result.get("areas") or {}).items() if a.get("state") == "not_looked"]
    if not_looked:
        failed.append("not looked at: " + ", ".join(not_looked))
    findings = result.get("findings") or []
    if not findings:
        failed.append("no finding")
    flagged = [f"“{f.get('title')}”" for f in findings if f.get("wording") or any(c.get("status") != "ok" for c in f.get("checks") or [])]
    if flagged:
        failed.append(f"{len(flagged)} finding(s) with a figure or words Python flagged: " + ", ".join(flagged)[:200])
    return not failed, failed


def _run(argv: List[str]) -> int:
    import fdd_agent
    return fdd_agent.main(argv)


def main(argv: Optional[Sequence[str]] = None) -> int:
    from binding_probe import _utf8_out, pairing
    from tqdm import tqdm
    _utf8_out()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dir", required=True, help="the folder of databooks")
    ap.add_argument("--exclude", action="append", default=[], help="leave out a book whose name holds this (repeatable)")
    ap.add_argument("--books", action="append", default=[], help="run the books whose names hold this instead of picking (repeatable)")
    ap.add_argument("--comments", type=int, default=0, metavar="N", help="also write the first N accounts of the first book with the adviser's writer")
    ap.add_argument("--only-comments", action="store_true", help="no findings: only the comments of --comments")
    ap.add_argument("--before", action="store_true", help="also write the same accounts with the writer as it is (no --buyside), for comparison")
    args = ap.parse_args(argv)
    every = sorted(p for p in Path(args.dir).glob("*.xlsx") if not p.name.startswith("~$"))
    targets, rollups = pairing(every)
    books = pick(every, rollups, args.exclude, args.books)
    if not books:
        print("no book to run: check --dir, --exclude and --books")
        return 2
    print("books: " + "; ".join(f"{n}. {p.name}" for n, p in enumerate(books, 1)))
    lines = []
    for n, path in enumerate(tqdm([] if args.only_comments else books, desc="acceptance books"), 1):
        financials_from, sheet = targets.get(path, (None, ""))
        pair = ["--financials-from", str(financials_from), "--financials-sheet", sheet] if financials_from else []
        for ext in ("txt", "json"):                 # an earlier run's file is never read as this book's
            for name in (f"findings_run.{ext}", f"acceptance_{n}.{ext}"):
                if os.path.exists(name):
                    os.remove(name)
        try:
            _run(["findings", str(path), "--explore"] + pair)
        except Exception as exc:                    # noqa: BLE001  one book that raises does not stop the others
            lines.append(f"{n}. {path.name}: FAIL: the run raised {type(exc).__name__}: {str(exc)[:160]}")
            continue
        for ext in ("txt", "json"):
            if os.path.exists(f"findings_run.{ext}"):
                shutil.copyfile(f"findings_run.{ext}", f"acceptance_{n}.{ext}")
        try:
            with open(f"acceptance_{n}.json", encoding="utf-8") as fh:
                result = json.load(fh)
        except (OSError, ValueError) as exc:
            lines.append(f"{n}. {path.name}: FAIL: no result ({type(exc).__name__})")
            continue
        passed, failed = verdict(result)
        usage = (result.get("usage") or {}).get("charged_tokens")
        lines.append(f"{n}. {path.name}: {'PASS' if passed else 'FAIL'} (Python's part)  findings {len(result.get('findings') or [])}, "
                     f"replies {result.get('model_calls')}" + (f", tokens {usage:,}" if isinstance(usage, int) else ""))
        lines += [f"   {x}" for x in failed]
    if not args.only_comments:
        lines.append("Your part: read the findings in acceptance_1.txt to acceptance_%d.txt and count those that could go into the report as they stand "
                     "(at least half passes)." % len(books))
    if args.comments:
        path = books[0]
        financials_from, sheet = targets.get(path, (None, ""))
        pair = ["--financials-from", str(financials_from), "--financials-sheet", sheet] if financials_from else []
        runs = [("acceptance_comments.txt", ["--buyside"], "the adviser's writer")] + ([("acceptance_comments_before.txt", [], "the writer as it is")] if args.before else [])
        for name, flag, who in runs:
            _run(["book", str(path)] + flag + ["--no-deck", "--limit", str(args.comments), "--paragraphs", name] + pair)
            lines.append(f"Comments: {name}, the first {args.comments} accounts of {path.name} with {who}" + (f" (Financials from {financials_from.name})" if financials_from else "") + ".")
    with open("acceptance_summary.txt", "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    print("\nACCEPTANCE\n" + "\n".join(lines))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
