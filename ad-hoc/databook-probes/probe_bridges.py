"""Which databooks carry a QoE or NAV bridge table, and what the reader makes of it.

    python ad-hoc/databook-probes/probe_bridges.py <folder or .xlsx> [<folder or .xlsx> ...]
    python ad-hoc/databook-probes/probe_bridges.py <folder> --names     # also print sheet names (they may carry a client's name: do not paste them)
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --why <tab name>   # for one tab: which label matched which class, which had none (labels, no figures)
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --contract         # what the evidence contract makes of each table found (2026-12-14): headers, unit, checks, issues; no row label, no figure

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


def frames_of(path):
    from fdd_utils.workbook.inspector import load_workbook_frames
    return load_workbook_frames(path)


def explain(path, tab):
    from fdd_utils.workbook.inspector import load_workbook_frames
    report = B.why(load_workbook_frames(path), tab)
    if not report:
        print(f"no tab named {tab!r}")
        return 1
    print(f"tab has {report['rows']} rows")
    for kind, info in report["kinds"].items():
        print(f"\n{kind}: key class '{info['key']}', a candidate needs {info['needs']} classes; no label for: {', '.join(info['missing']) or 'none'}")
        for cls, labels in info["matched"].items():
            print(f"   {cls}: " + " | ".join(labels[:4]))
    print("\nlabels that matched no class (first 40):")
    print("   " + " | ".join(report["unmatched"]))
    return 0


def contract_lines(found):
    """One block per table found: how its column headers and unit were read, what became facts, and what stops the page. Row labels and figures are never printed."""
    from fdd_utils.ai import bridge_contract as BC
    out = []
    for kind, br in found.bridges.items():
        contract = BC.build_bridge_contract(br, kind)
        out.append(f"{kind}: unit text={br.unit!r} -> x{BC.unit_multiplier(br.unit)} yuan per figure; value columns={len(br.value_cols)}")
        for col in br.value_cols:
            header = br.periods.get(col, "")
            out.append(f"   column {col}: header {header!r} -> {BC.period_of(header)}")
        roles = {}
        for f in contract.facts:
            roles[f["role"]] = roles.get(f["role"], 0) + 1
        out.append(f"   facts={len(contract.facts)} by role {roles}; notes={len(contract.notes)}; derived={len(contract.derived)}; visible rows={len(br.visible_rows())} of {len(br.rows)}")
        # which row became the total, and where the "other considerations" heading, the subtotals and the per cent rows are: sheet row numbers, to be read against the tab (no labels)
        total = next((f for f in contract.facts if f["role"] == "total"), None)
        shown = br.visible_rows()
        heading = br.consideration_heading()
        out.append(f"   total row: {total['row'] if total else None}; 'other considerations' heading row: {heading if heading else 'none found'}; "
                   f"subtotal rows: {[r.row for r in shown if r.kind == 'subtotal']}; per cent rows: {[r.row for r in shown if any('%' in f for f in (r.formats or {}).values())]}; "
                   f"notes: {sorted({n['kind'] for n in contract.notes})}")
        out.append("   checks: " + ", ".join(f"{k['kind']}@{k['period']}={k['status']}" for k in contract.checks))
        out.append("   permissions: " + ", ".join(f"{p}: detail={v.get('detail_basis')} movement={v.get('compute_movement')}" for p, v in contract.permissions.items()))
        for issue in contract.issues:
            # the ratio rows' message names the rows (labels of the databook): not printed, the row numbers above say which they are
            message = "(row names withheld; see 'per cent rows' above)" if issue["code"] == "BRIDGE_RATIO_ROWS_NOT_CITABLE" else str(issue["message"])[:160]
            out.append(f"   issue {issue['severity']} {issue['code']}: {message}")
        if not contract.issues:
            out.append("   issues: none")
    return out


def main(argv):
    if "--why" in argv:
        i = argv.index("--why")
        return explain(argv[0], " ".join(argv[i + 1:]))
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
        near = {}
        for c in B.near_misses(frames_of(path)):
            if c.kind not in found.bridges:
                near.setdefault((c.kind, "+".join(c.classes), c.rows), []).append(c.sheet)
        for (kind, classes, rows), sheets in near.items():
            parts.append(f"near {kind} (not enough labels) classes={classes} rows={rows}" + (f" x{len(sheets)}" if len(sheets) > 1 else "")
                         + (f" tab={sheets[0]!r}" if names else ""))
        for kind, sheets in found.ambiguous.items():
            parts.append(f"AMBIGUOUS {kind}: {len(sheets)} tabs passed")
            counts["ambiguous"] += 1
        counts["candidate"] += 1 if found.candidates else 0
        counts["both"] += 1 if len(found.bridges) == 2 else 0
        counts["no_check"] += sum(1 for c in found.candidates if c.kind not in found.bridges and c.kind not in found.ambiguous)
        lines.append(f"{i:>3}  {time.time() - started:5.1f}s  " + ("; ".join(parts) if parts else "none"))
    print("\n".join(lines))
    if "--contract" in argv:
        for i, path in enumerate(paths, 1):
            try:
                block = contract_lines(B.locate(path))
            except Exception as exc:                                                    # noqa: BLE001
                block = [f"UNREADABLE {type(exc).__name__}"]
            print(f"\nbook {i} contract:\n" + ("\n".join(block) if block else "  no table found"))
    print("\n" + ", ".join(f"{k}={v}" for k, v in counts.items()))
    print("no_check = shortlisted tabs that did not become a bridge (no CHECK row, or one that does not read 0)")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
