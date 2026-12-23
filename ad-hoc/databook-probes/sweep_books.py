#!/usr/bin/env python3
"""Every tool that reads, over every visible sheet of every databook in a folder. Free: no model is called.

    python ad-hoc/databook-probes/sweep_books.py FOLDER              FOLDER holds .xlsx files (its own, not its subfolders')
    python ad-hoc/databook-probes/sweep_books.py FOLDER --jobs 4

The gate runs on the synthetic databook, and a real one has shapes nobody thought to put into it: on 2026-12-22 read_cells, search_workbook and
pin_evidence raised on most real tabs while the gate was green. Run this before a push that changes a tool, sources/ or workbook/. What it
prints is counts, tool names and exception types: no name, figure or sheet of a workbook, so its output can be pasted anywhere.

Each databook is read once for each answer a person can give to whose its tables are: the company it settles on by itself or would suggest,
none of the names on them, and all of them. It fails when a tool raises, or when the task or any answer holds a text or a figure that stands
only in cells left out of that reading (tests/left_out.py). `not evidence` counts the rows that read as another company's."""
from __future__ import annotations

import argparse
import collections
import json
import os
import sys
import tempfile
import time
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
from typing import Any, Dict, List, Tuple

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
READ_AS = ("the company it names", "none of its names", "all of its names")


def one(job: Tuple[int, str, str]) -> Dict[str, Any]:
    number, book, label = job
    with tempfile.TemporaryDirectory(prefix="fdd-sweep-") as data:
        os.environ.update(FDD_AGENTIC_OFFLINE="1", FDD_AGENTIC_DATA=data, FDD_AGENTIC_CONFIG=os.path.join(data, "none.yml"))
        sys.stdout = sys.stderr = open(os.devnull, "w", encoding="utf-8")     # what the reader prints can name a sheet
        try:
            return _sweep(number, book, label)
        finally:
            sys.stdout, sys.stderr = sys.__stdout__, sys.__stderr__


def _sweep(number: int, book: str, label: str) -> Dict[str, Any]:
    from fdd_utils import product
    from fdd_utils.runtime.brief import task_text
    from fdd_utils.runtime.provider import ToolCall
    from fdd_utils.sources import entities, explore
    from fdd_utils.tools import build_registry
    from tests.left_out import left_out, sent
    out: Dict[str, Any] = {"book": number, "as": label, "ok": 0, "refused": collections.Counter(), "broke": collections.Counter(), "note": "", "rows": 0, "theirs": 0, "left": 0, "sent": 0}
    started = time.time()
    info = product.open_workbook(book)
    if not info["financials_sheets"]:
        return {**out, "note": "no Financials sheet, skipped"}
    asked = product.names_in(book)
    names = [c["name"] for c in asked["names"]]
    if label != READ_AS[0] and not names:
        return {**out, "note": "its tables name nobody: read once"}
    own = {READ_AS[0]: [asked["suggested"] or names[0]] if asked["ask"] else None, READ_AS[1]: [], READ_AS[2]: names}[label]
    try:
        session = product.start_report(book, entity="Project Sweep" if own == [] else "", own=own, sheet=asked["financials"] or info["financials_sheets"][0], include_bridges=True)
    except product.ProductError as exc:                    # said to the person in plain words: which company, which sheet
        return {**out, "note": f"the person is told why not ({type(exc.__cause__ or exc).__name__})"}
    except RuntimeError as exc:
        return {**out, "note": f"not read as a databook ({type(exc).__name__})"}
    registry, calls, said = build_registry(), 0, [task_text(session)]

    def go(name: str, /, **args: Any) -> None:
        nonlocal calls
        calls += 1
        result = registry.run(session, ToolCall(id=f"s{calls}", name=name, args=args), turn=1)
        said.append(json.dumps(result.wire(), ensure_ascii=False))
        if result.ok:
            out["ok"] += 1
        else:
            (out["broke"] if result.code == "TOOL_FAILED" else out["refused"])[
                f"{name}: {result.message.split('(', 1)[-1].split(':', 1)[0]}" if result.code == "TOOL_FAILED" else f"{name} {result.code}"] += 1
    go("book_map")
    go("list_accounts")
    for sheet in explore.visible(session.source):
        frame = explore.frames(session.source).get(sheet)
        height = 0 if frame is None else frame.shape[0]
        for cells in ("A1", "A1:M20", "A1:Z60"):
            go("read_cells", sheet=sheet, cells=cells)
        go("read_cells", sheet=sheet, cells="A1:Z60", formulas=True)
        for row in range(10, height, 40):
            go("read_cells", sheet=sheet, row=row)
        for query in ("a", "-", "\u7684"):
            go("search_workbook", query=query, sheet=sheet)
        numbers = (explore.visible(session.source)[sheet].get("cells") or {}).get("v") or []
        for value in [v for v in numbers if abs(v) >= 100][:3]:
            go("search_workbook", number=value, sheet=sheet)
        go("pin_evidence", sheet=sheet, cells="B2:C6", what="text")
        go("pin_evidence", sheet=sheet, cells="C6")
        out["rows"] += height
        out["theirs"] += len(entities.other_entity(session.source, sheet, 0, height - 1)[1])
    for account in session.source.contracts or {}:
        go("get_account_evidence", account=account)
        go("read_playbook", name=f"account:{account}")
    what = left_out(session.source)
    found = sent(what, said)
    out["left"], out["sent"] = len(what.texts) + len(what.figures), len(found.texts) + len(found.figures)
    out["seconds"] = round(time.time() - started, 1)
    return out


def main(argv: List[str] = None) -> int:
    parser = argparse.ArgumentParser(description="Every reading tool over every sheet of the databooks in a folder (free: no model call).")
    parser.add_argument("folder")
    parser.add_argument("--jobs", type=int, default=max(1, min(5, (os.cpu_count() or 2) - 2)))
    args = parser.parse_args(argv)
    books = sorted(str(p) for p in Path(args.folder).glob("*.xls[xm]") if not p.name.startswith("~$"))
    if not books:
        print(f"no .xlsx in {args.folder}")
        return 1
    jobs = [(i, book, label) for i, book in enumerate(books, 1) for label in READ_AS]
    broke, escaped = collections.Counter(), 0
    started = time.time()
    with ProcessPoolExecutor(max(1, args.jobs)) as pool:
        results = pool.map(one, jobs)
        try:
            from tqdm import tqdm
            results = tqdm(results, total=len(jobs), desc="sweep", unit="reading", file=sys.stderr)
        except ImportError:
            pass
        rows = list(results)
    for r in rows:
        broke.update(r["broke"])
        escaped += r["sent"]
        told = r["note"] or (f"{r['ok']:>5} calls answered, {sum(r['refused'].values()):>4} refused, {sum(r['broke'].values()):>3} broke; "
                             f"not evidence {r['theirs']} of {r['rows']} rows; left out {r['left']} texts and figures, {r['sent']} of them sent")
        print(f"databook {r['book']}  {r['as']:<24} {told}")
    for what, n in broke.most_common():
        print(f"  BROKE {n:>4}  {what}")
    failed = bool(broke or escaped)
    print(f"{'SWEEP FAILED' if failed else 'SWEEP PASSED'}  {len(books)} databooks in {time.time() - started:.0f}s")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
