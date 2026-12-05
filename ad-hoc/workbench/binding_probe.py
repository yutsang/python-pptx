"""How much room the agent has to find things Python did not read, on the local books (PLAN_agent_state.md S0). Free; no model.

    python ad-hoc/workbench/binding_probe.py                 every .xlsx databook in the repo root
    python ad-hoc/workbench/binding_probe.py --books Gold    only the books whose name contains this
    python ad-hoc/workbench/binding_probe.py --dir D:\\databooks   every .xlsx in another folder (any name)

One line a book:
    lines         Financials lines to report on, and how many have a tab
    col>10        lines whose headline columns (the stage Python projected) lie past the tenth column: what read_source_block's ten-column
                  window never showed the agent
    multi-stage   tabs whose columns carry two stages or more (audited, adjusted...), and tabs with two stage rows or more (blocks)
    outside       non-zero numbers on visible sheets (the Financials left out) that sit on no row any contract read, and their share
    grep          Financials lines whose latest balance, grepped as a number, is found outside the Financials; of those, found in the preferred
                  stage (示意性调整后); the median number of cells it is found in
"""
from __future__ import annotations

import argparse
import statistics
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))


def probe(path: Path) -> str:
    import contextlib
    import io
    from fdd_utils.agent import explore as X
    from fdd_utils.agent import state as S
    from fdd_utils.agent.session import SourceSession
    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
        source = SourceSession.load(str(path))
        book = S.build(source)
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
    return (f"{path.name[:34]:<34} lines {len(lines):>3} ({len(with_tab)} with a tab)  col>10 {wide:>3}  multi-stage {multi_stage:>3} tabs, "
            f"{multi_block:>2} with 2+ blocks  outside {outside:>6} of {nonzero:>6} ({outside / max(nonzero, 1):.0%})  "
            f"grep found {found:>3}/{len(counts):<3} preferred {preferred:>3}  median hits {median:g}")


def main(argv=None) -> int:
    from tqdm import tqdm
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--books", default="", help="only books whose file name contains this")
    ap.add_argument("--dir", default="", help="a folder of databooks (every .xlsx in it); default: the repo root, files with 'databook' in the name")
    args = ap.parse_args(argv)
    folder = Path(args.dir) if args.dir else ROOT
    books = sorted(p for p in folder.glob("*.xlsx") if (args.dir or "databook" in p.name.lower()) and args.books.lower() in p.name.lower()
                   and not p.name.startswith("~$"))
    out = []
    for path in tqdm(books, desc="books", leave=False):
        try:
            out.append(probe(path))
        except Exception as exc:                                             # noqa: BLE001 -- one book that cannot be read is a line, not a stop
            out.append(f"{path.name[:34]:<34} could not be probed: {type(exc).__name__}: {str(exc)[:120]}")
    print("\n".join(out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
