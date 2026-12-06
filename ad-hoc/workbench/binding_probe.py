"""How much room the agent has to find things Python did not read, on the local books (PLAN_agent_state.md S0). Free; no model.

    python ad-hoc/workbench/binding_probe.py                 every .xlsx databook in the repo root
    python ad-hoc/workbench/binding_probe.py --books Gold    only the books whose name contains this
    python ad-hoc/workbench/binding_probe.py --dir D:\\databooks   every .xlsx in another folder (any name)
    python ad-hoc/workbench/binding_probe.py --dir databooks --books <part of a name> --lines    one block a book: every line, where it is read, where grep finds it

One line a book:
    lines         Financials lines to report on, and how many have a tab
    col>10        lines whose headline columns (the stage Python projected) lie past the tenth column: what read_source_block's ten-column
                  window never showed the agent
    multi-stage   tabs whose columns carry two stages or more (audited, adjusted...), and tabs with two stage rows or more (blocks)
    outside       non-zero numbers on visible sheets (the Financials left out) that sit on no row any contract read, and their share
    grep          Financials lines whose latest balance, grepped as a number, is found outside the Financials; of those, found in the preferred
                  stage (示意性调整后); the median number of cells it is found in
    fin           the Financials sheet the book was read with (and the roll-up file it came from)
and the file's whole name last.

A portfolio's entity file that has no Financials of its own is read with its roll-up (the "...Portfolio X...主表...xlsx" beside it), as the app
and inspect_databook.py's folder mode do (resolve_auto_rollup_targets: the same matcher, only a confident match); the roll-up file itself is a
line that says so. 2026-12-05: the first run on the company's folder read the seven Portfolio I entity files without it (0 lines each) and the
roll-up as a databook ("No eligible accounts").

--lines (with --books): for each line, its value, its tab and that tab's sheet (hidden or not), the headline range and stage Python reads, and
the cells grep finds its latest balance in, counted by stage; over them, the Financials sheet and the sheets the contracts read rows on (hidden
or not). Written to look at the books where 'preferred' is low or 'outside' is 100%.
"""
from __future__ import annotations

import argparse
import statistics
import sys
from collections import Counter
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))


def _load(path: Path, financials_from: Path = None, financials_sheet: str = ""):
    import contextlib
    import io
    from fdd_utils.agent import state as S
    from fdd_utils.agent.session import SourceSession
    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
        if financials_from:
            source = SourceSession.load(str(path), financials_from=str(financials_from), financials_sheet=financials_sheet)
        else:
            source = SourceSession.load(str(path))
        book = S.build(source)
    return source, book


def _fin(source, financials_from: Path = None) -> str:
    sheet = getattr(source, "financials_sheet", None) or getattr(source, "selected_sheet", None) or "?"
    return f"{sheet}" + (f" (from {financials_from.name})" if financials_from else "")


def probe(path: Path, financials_from: Path = None, financials_sheet: str = "") -> str:
    from fdd_utils.agent import explore as X
    from fdd_utils.agent import state as S
    source, book = _load(path, financials_from, financials_sheet)
    lines = [x for x in book.lines if x.status != S.SKIPPED]
    with_tab = [x for x in lines if x.tab and x.tab in source.dfs]
    wide = 0
    for x in with_tab:
        attrs = source.dfs[x.tab].attrs
        stage = attrs.get("prompt_analysis_stage")
        cols = [int(c["col_idx"]) for c in attrs.get("normalized_columns") or [] if c.get("stage") == stage]
        if cols and max(cols) >= 10:
            wide += 1
    fin = X.financial_sheets(source)
    mapped = sorted({str(source.dfs[x.tab].attrs.get("source_sheet_name") or "") for x in with_tab} - {""})
    multi_stage = multi_block = 0
    for sheet in mapped:
        try:
            blocks = X.stage_columns(source, sheet)["blocks"]
        except Exception:                                                    # noqa: BLE001
            continue
        multi_stage += int(len({c["stage"] for b in blocks for c in b["columns"]}) >= 2)
        multi_block += int(len(blocks) >= 2)
    read_rows = {(str(f.get("sheet")), int(f["row"])) for c in source.contracts.values() for f in c.facts if f.get("row") is not None and f.get("sheet")}
    nonzero = outside = 0
    for name, s in X.visible(source).items():
        if name in fin:
            continue
        cells = s.get("cells") or {}
        for r, v in zip(cells.get("r") or [], cells.get("v") or []):
            if v:
                nonzero += 1
                outside += int((name, int(r)) not in read_rows)
    found = preferred = 0
    counts = []
    for x in lines:
        if x.value is None or abs(x.value) < X.MIN_NUMBER:
            continue
        try:
            hits = X.grep(source, number=round(x.value, 2), unit="yuan", max_hits=60)
        except Exception:                                                    # noqa: BLE001
            continue
        counts.append(hits["total"])
        if hits["total"]:
            found += 1
            preferred += int(any(h["stage"] == X.PREFERRED_STAGE for h in hits["hits"]))
    median = statistics.median(counts) if counts else 0
    return (f"lines {len(lines):>3} ({len(with_tab)} with a tab)  col>10 {wide:>3}  multi-stage {multi_stage:>3} tabs, "
            f"{multi_block:>2} with 2+ blocks  outside {outside:>6} of {nonzero:>6} ({outside / max(nonzero, 1):.0%})  "
            f"grep found {found:>3}/{len(counts):<3} preferred {preferred:>3}  median hits {median:g}  fin {_fin(source, financials_from)}  | {path.name}")


def lines_of(path: Path, financials_from: Path = None, financials_sheet: str = "") -> str:
    """One block a book: every line, where Python reads it, where grep finds its latest balance (by stage)."""
    from fdd_utils.agent import explore as X
    from fdd_utils.agent import state as S
    from fdd_utils.workbook.visibility import sheet_states
    source, book = _load(path, financials_from, financials_sheet)
    states = sheet_states(str(path)) or {}
    hidden = lambda sheet: "" if states.get(sheet, "visible") == "visible" else f" [{states.get(sheet)}]"   # noqa: E731
    read = Counter(str(f.get("sheet")) for c in source.contracts.values() for f in c.facts if f.get("row") is not None and f.get("sheet"))
    visible = sum(1 for v in states.values() if v == "visible")
    out = [f"== {path.name}",
           f"   Financials: {_fin(source, financials_from)}   sheets {visible} visible, {len(states) - visible} hidden   contracts {len(source.contracts)}",
           "   the contracts read rows on: " + (", ".join(f"{s}{hidden(s)} {n}" for s, n in read.most_common(8)) or "(no row with a sheet)")]
    for x in [x for x in book.lines if x.status != S.SKIPPED]:
        sheet = str(source.dfs[x.tab].attrs.get("source_sheet_name") or "") if x.tab and x.tab in source.dfs else ""
        head = book.headline_of(x)
        where = f"{head.sheet}!{head.range} {head.stage or 'no stage'}" if head else "(no headline)"
        grep = ""
        if x.value is not None and abs(x.value) >= X.MIN_NUMBER:
            try:
                hits = X.grep(source, number=round(x.value, 2), unit="yuan", max_hits=60)
                by_stage = Counter(h.get("stage") or "no stage" for h in hits["hits"])
                first = next((h for h in hits["hits"] if h.get("stage") == X.PREFERRED_STAGE), hits["hits"][0] if hits["hits"] else None)
                grep = (f"grep {hits['total']}: " + ", ".join(f"{k} {n}" for k, n in by_stage.most_common(4))
                        + (f"  e.g. {first.get('sheet')}!{first.get('cell')}{hidden(first.get('sheet'))}" if first else ""))
            except Exception as exc:                                         # noqa: BLE001
                grep = f"grep failed: {type(exc).__name__}"
        value = "-" if x.value is None else f"{x.value / 10000:,.1f}"
        out.append(f"   {x.name[:28]:<28} {value:>12}  tab {x.tab or '-'}" + (f" ({sheet}{hidden(sheet)})" if sheet and sheet != x.tab else hidden(sheet))
                   + f"  read {where}  {grep}")
    return "\n".join(out)


def pairing(books):
    """{entity file: (roll-up file, its sheet)} and the roll-up files, as inspect_databook.py's folder mode pairs them; ({}, set()) when it cannot."""
    try:
        import contextlib
        import io
        sys.path.insert(0, str(ROOT))
        with contextlib.redirect_stdout(io.StringIO()):
            import inspect_databook as I
            targets = I.resolve_auto_rollup_targets(list(books))
        rollups = {p for p in books if (I.parse_portfolio_filename(p.name) or {}).get("is_rollup")}
        return targets, rollups
    except Exception as exc:                                                 # noqa: BLE001
        print(f"(no roll-up pairing: {type(exc).__name__}: {str(exc)[:120]})")
        return {}, set()


def _utf8_out() -> None:
    """Chinese names to a file: on Windows a redirected stdout is the locale's code page (cp1252), and the first Chinese name raised
    UnicodeEncodeError (2026-12-06, binding_probe ... > probe_lines.txt). A console is UTF-8 already; this only changes a file or a pipe."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def main(argv=None) -> int:
    _utf8_out()
    from tqdm import tqdm
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--books", default="", help="only books whose file name contains this")
    ap.add_argument("--dir", default="", help="a folder of databooks (every .xlsx in it); default: the repo root, files with 'databook' in the name")
    ap.add_argument("--lines", action="store_true", help="one block a book, every line (use with --books)")
    args = ap.parse_args(argv)
    folder = Path(args.dir) if args.dir else ROOT
    every = sorted(p for p in folder.glob("*.xlsx") if (args.dir or "databook" in p.name.lower()) and not p.name.startswith("~$"))
    books = [p for p in every if args.books.lower() in p.name.lower()]
    targets, rollups = pairing(every)
    out = []
    for path in tqdm(books, desc="books", leave=False):
        if path in rollups:
            n = sum(1 for r, _ in targets.values() if r == path)
            out.append(f"roll-up: its sheets are the Financials of {n} entity file(s) here, read with each of them  | {path.name}")
            continue
        financials_from, sheet = targets.get(path, (None, ""))
        try:
            out.append((lines_of if args.lines else probe)(path, financials_from, sheet))
        except Exception as exc:                                             # noqa: BLE001 -- one book that cannot be read is a line, not a stop
            out.append(f"could not be probed: {type(exc).__name__}: {str(exc)[:120]}  | {path.name}")
    print("\n".join(out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
