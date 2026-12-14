"""Which databooks carry a QoE or NAV bridge table, and what the reader makes of it.

    python ad-hoc/databook-probes/probe_bridges.py <folder or .xlsx> [<folder or .xlsx> ...]
    python ad-hoc/databook-probes/probe_bridges.py <folder> --names     # also print sheet names (they may carry a client's name: do not paste them)

Free and quick (no model): shortlists by labels over the frames of each workbook, reads only the shortlisted tabs, and holds each to its CHECK row
(workbook/bridges.py, agent.nav_qoe phase 1). Prints one line per book, the book by its number and never its file name, and no row label and no figure:
candidates with the label classes that made them one, the tables that passed (rows, hidden rows with figures, value columns, CHECK, how many tabs the
formulas read from) and the tabs that passed together (ambiguous). Then the counts. The seconds are the whole cost of the search for that book.
"""
from __future__ import annotations

import os
import sys
import time

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))

from fdd_utils.workbook import bridges as B  # noqa: E402


def books(args):
    out = []
    for a in args:
        if os.path.isdir(a):
            for root, _dirs, files in os.walk(a):
                out += [os.path.join(root, f) for f in sorted(files) if f.lower().endswith((".xlsx", ".xlsm")) and not f.startswith("~$")]
        elif os.path.isfile(a):
            out.append(a)
    return out


def main(argv):
    names = "--names" in argv
    paths = books([a for a in argv if not a.startswith("--")])
    if not paths:
        print(__doc__)
        return 1
    try:
        from tqdm import tqdm
        walk = tqdm(list(enumerate(paths, 1)), desc="books", unit="book")
    except Exception:                                                                  # noqa: BLE001
        walk = list(enumerate(paths, 1))
    counts = {"books": 0, "unreadable": 0, "candidate": 0, "QoE": 0, "NAV": 0, "both": 0, "ambiguous": 0, "no_check": 0}
    lines = []
    for i, path in walk:
        started = time.time()
        counts["books"] += 1
        try:
            found = B.locate(path)
        except Exception as exc:                                                       # noqa: BLE001
            counts["unreadable"] += 1
            lines.append(f"{i:>3}  UNREADABLE {type(exc).__name__}")
            continue
        parts = []
        for c in found.candidates:
            parts.append(f"candidate {c.kind} classes={'+'.join(c.classes)} rows={c.rows}" + (f" tab={c.sheet!r}" if names else ""))
        for kind, br in found.bridges.items():
            parts.append(f"{kind}: rows={len(br.rows)} hidden_with_figures={len(br.hidden_with_values())} value_cols={len(br.value_cols)} "
                         f"check={br.check_ok} reads_from={len(br.ties_to)} tab(s)" + (f" tab={br.sheet!r}" if names else ""))
            counts[kind] += 1
        for kind, sheets in found.ambiguous.items():
            parts.append(f"AMBIGUOUS {kind}: {len(sheets)} tabs passed")
            counts["ambiguous"] += 1
        counts["candidate"] += 1 if found.candidates else 0
        counts["both"] += 1 if len(found.bridges) == 2 else 0
        counts["no_check"] += sum(1 for c in found.candidates if c.kind not in found.bridges and c.kind not in found.ambiguous)
        lines.append(f"{i:>3}  {time.time() - started:5.1f}s  " + ("; ".join(parts) if parts else "none"))
    print("\n".join(lines))
    print("\n" + ", ".join(f"{k}={v}" for k, v in counts.items()))
    print("no_check = shortlisted tabs that did not become a bridge (no CHECK row, or one that does not read 0)")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
