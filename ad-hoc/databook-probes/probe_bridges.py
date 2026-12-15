"""Which databooks carry a QoE or NAV bridge table, and what the reader makes of it.

    python ad-hoc/databook-probes/probe_bridges.py <folder or .xlsx> [<folder or .xlsx> ...]
    python ad-hoc/databook-probes/probe_bridges.py <folder> --names     # also print sheet names (they may carry a client's name: do not paste them)
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --why <tab name>   # for one tab: which label matched which class, which had none (labels, no figures)
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --contract         # what the evidence contract makes of each table found (2026-12-14): headers, unit, checks, issues; no row label, no figure
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --layout [--language english] [--template T.pptx]   # the body of each page without a model (2026-12-15): the schedule of items the page lists from the cells, and how many pages it takes in the template's box. Prints row labels and figures: read it on the machine, do not paste it
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --deck [--language english] [--template T.pptx]   # no model: writes fdd_pages_nomodel.pptx next to the book: the template's own slides, then the two pages drawn from the tables, with the schedule and the "not generated yet" line where the model's sentences go. Open it in PowerPoint to see the table and the body; the model's sentences are the only thing missing
    python ad-hoc/databook-probes/probe_bridges.py <folder or book.xlsx> --review # the one command for a reviewer: the code version, --contract, and a verdict per table (exit 0 = nothing to report)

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
        ratios = [d for d in contract.derived if d["kind"] == "ratio"]
        out.append(f"   stated ratios: {len(ratios)} figure(s) from per cent rows; worked again from two rows: {sum(1 for d in ratios if d['inputs'])}; not valid: {sum(1 for d in ratios if not d['valid'])}")
        by_id = {f["ref"]: f for f in contract.facts}
        parts_of: dict = {}
        for f in contract.facts:
            if f.get("nested_in") in by_id:
                parts_of.setdefault(by_id[f["nested_in"]]["row"], set()).add(f["row"])
        out.append(f"   listed items that are the sum of the items under them (row: its parts' rows): {({k: sorted(v) for k, v in sorted(parts_of.items())}) or 'none'}")
        components = sorted({f["row"] for f in contract.facts if f["role"] == "component"})
        out.append(f"   component rows: {components}; supporting rows: {sorted({f['row'] for f in contract.facts if f['role'] == 'supporting'})}")
        # what each formula of the table reads on its own sheet (row numbers only: no label, no figure, no other sheet's name): the structure the contract's components follow
        reads = []
        for r in shown:
            rows_read = sorted({n for f in (r.formulas or {}).values() for n in B.local_rows(f) if n != r.row})
            if rows_read:
                reads.append(f"{r.row}({r.kind}, {len(r.formulas)} of {len(br.value_cols)} columns) reads {rows_read}")
        out.append("   formulas: " + ("; ".join(reads) if reads else "none that read this sheet"))
        out.append("   checks: " + ", ".join(f"{k['kind']}@{k['period']}={k['status']}" for k in contract.checks))
        out.append("   permissions: " + ", ".join(f"{p}: detail={v.get('detail_basis')} movement={v.get('compute_movement')}" for p, v in contract.permissions.items()))
        for issue in contract.issues:
            out.append(f"   issue {issue['severity']} {issue['code']}: {str(issue['message'])[:160]}")
        if not contract.issues:
            out.append("   issues: none")
    return out


def verdicts(found):
    """[(kind, [problem], [note])] for each table found: what a reviewer would otherwise check by eye against the sheet. A problem is something the page's commentary would
    suffer from (blocked, no total, the lines do not add up to it, the CHECK row's tie missing); a note is something to read against the tab and not wrong in itself."""
    from fdd_utils.ai import bridge_contract as BC
    out = []
    for kind, br in found.bridges.items():
        contract = BC.build_bridge_contract(br, kind)
        problems, notes = [], []
        for issue in contract.issues:
            if issue["severity"] == "blocked":
                problems.append(f"blocked {issue['code']}" + (" (see the column lines above)" if "PERIOD" in issue["code"] else ""))
        if not problems:
            if not any(f["role"] == "total" for f in contract.facts):
                problems.append("no row became the total")
            if not any(f["role"] == "component" for f in contract.facts):
                problems.append("no row is a component of the total")
            for check in contract.checks:
                if check["kind"] == "detail_vs_total" and check["status"] != "pass":
                    problems.append(f"the lines above the total do not add up to it at {check['period']}: {check['status']}")
                if check["kind"] == "total_vs_financials" and check["status"] != "pass":
                    problems.append(f"the CHECK row does not tie the total at {check['period']}: {check['status']}")
            if br.consideration_heading() is None:
                notes.append("no 'other considerations' heading found: the last total of the table is taken as the total, read it against the tab")
            above = [r.row for r in br.visible_rows() if r.kind == "subtotal" and any(f["role"] == "total" and f["row"] > r.row for f in contract.facts)]
            if above:
                notes.append(f"subtotal rows above the total: {above} (they are supporting lines; the lines they add are components)")
        hidden = len(br.hidden_with_values())
        if hidden:
            notes.append(f"{hidden} hidden row(s) hold a figure (not on the page; the detail check says whether the drawn lines still tie)")
        out.append((kind, problems, notes))
    return out


def code_line():
    """Which code this ran on: the commit, whether the tree is clean, and the code fingerprint the repo's own tools use."""
    import subprocess
    root = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
    try:
        commit = subprocess.run(["git", "rev-parse", "--short", "HEAD"], capture_output=True, text=True, cwd=root, timeout=20).stdout.strip() or "unknown"
        dirty = subprocess.run(["git", "status", "--porcelain", "--untracked-files=no"], capture_output=True, text=True, cwd=root, timeout=20).stdout.strip()
    except Exception:                                                                  # noqa: BLE001
        commit, dirty = "unknown", ""
    try:
        sys.path.insert(0, os.path.join(root, "ad-hoc", "workbench"))
        import entity_trial
        fingerprint = entity_trial.code_fingerprint()["short"]
    except Exception:                                                                  # noqa: BLE001
        fingerprint = "unknown"
    return f"code: commit {commit}{' (files changed in the working tree)' if dirty else ''}, fingerprint {fingerprint}"


def review(paths):
    """The reviewer's one command: where it ran, what the contract made of each table, and a verdict. Returns 0 when no table has a problem."""
    print(code_line())
    bad = 0
    for i, path in enumerate(paths, 1):
        try:
            found = B.locate(path)
            block = contract_lines(found)
            results = verdicts(found)
        except Exception as exc:                                                       # noqa: BLE001
            print(f"\nbook {i}: UNREADABLE {type(exc).__name__}: {str(exc)[:160]}")
            bad += 1
            continue
        print(f"\nbook {i}:")
        print("\n".join(block) if block else "  no table found")
        for kind in ("QoE", "NAV"):
            if kind not in found.bridges:
                print(f"VERDICT {kind}: NOT FOUND" + (f" (AMBIGUOUS: {len(found.ambiguous[kind])} tabs passed)" if kind in found.ambiguous else ""))
                bad += 1
        for kind, problems, notes in results:
            print(f"VERDICT {kind}: " + ("OK" if not problems else "PROBLEMS: " + "; ".join(problems)))
            for note in notes:
                print(f"   note: {note}")
            bad += 1 if problems else 0
    print("\nREVIEW " + ("OK: nothing to report" if not bad else f"PROBLEMS: {bad} (paste this whole output back)"))
    return 1 if bad else 0


def layout(paths, language, template=None):
    """What the page's body is from the databook alone: every item the page lists (bold name, figures per period, children) and the pages the template's commentary box
    holds them in, before a sentence of the model is added. Free. Prints labels and figures."""
    from pptx import Presentation
    from fdd_utils.pptx import bridge_slides as BS
    chinese = BS._chinese(language)
    template = template or os.path.join(os.path.dirname(__file__), "..", "..", "fdd_utils", "template.pptx")          # the machine's own, which is not in the repo
    box = next(shape for shape in Presentation(template).slides[0].shapes if shape.name == "textMainBullets")
    for i, path in enumerate(paths, 1):
        try:
            found = B.locate(path)
        except Exception as exc:                                                       # noqa: BLE001
            print(f"book {i}: UNREADABLE {type(exc).__name__}: {str(exc)[:160]}")
            continue
        for kind, bridge in found.bridges.items():
            schedule = BS.item_schedule(bridge, language)
            print(f"book {i} {kind}: unit {bridge.unit!r}, {sum(1 for part in schedule if part['type'] == 'item')} item(s)")
            for part in schedule:
                head = {"heading": "", "note": "  ", "item": "  ", "child": "      "}[part["type"]]
                print(f"  {head}[{part['type']}] " + (part["no"] + ". " if part["no"] else "") + part["lead"] + ("：" if chinese else ": ") * bool(part["lead"] and part["text"]) + part["text"]
                  + (("。" if chinese else ". ") + part["why"] if part.get("why") else ""))
            plan = BS._plan([], schedule, chinese)
            pages, left_out = BS._paginate(plan, box, chinese)
            heights = BS._paragraph_heights_pt(plan, box, chinese)
            room = BS._room_pt(box)
            used, at = [], 0
            for page in pages:
                used.append(sum(heights[at:at + len(page)]))
                at += len(page)
            print(f"  the schedule alone: {len(pages)} page(s), {', '.join(f'{u:.0f} of {room:.0f} pt' for u in used)} (the model's sentences come before it and take room of their own)"
                  + (f"; left out: {left_out}" if left_out else ""))


def deck(paths, language, template=None):
    """The pages of a book as a deck, with no model (2026-12-15, the gateway was down): the template, then the QoE and NAV pages drawn from the tables, the schedule of items
    in the commentary box and the placeholder line where the model's sentences go. Written next to the book. Free."""
    import shutil
    from fdd_utils.pptx import bridge_slides as BS
    template = template or os.path.join(os.path.dirname(__file__), "..", "..", "fdd_utils", "template.pptx")
    for i, path in enumerate(paths, 1):
        try:
            found = B.locate(path)
        except Exception as exc:                                                       # noqa: BLE001
            print(f"book {i}: UNREADABLE {type(exc).__name__}: {str(exc)[:160]}")
            continue
        out = os.path.join(os.path.dirname(os.path.abspath(path)), "fdd_pages_nomodel.pptx" if len(paths) == 1 else f"fdd_pages_nomodel_{i}.pptx")
        shutil.copy(template, out)
        added = BS.append_bridge_slides(out, template, found.bridges, language=language)
        print(f"book {i}: {out}: " + (", ".join(f"{a['kind']} on slide(s) {', '.join(map(str, a['slides']))}" for a in added) or "no table found, nothing added"))


def main(argv):
    if "--deck" in argv:
        language = argv[argv.index("--language") + 1] if "--language" in argv else "chinese"
        template = argv[argv.index("--template") + 1] if "--template" in argv else None
        return deck(books([a for a in argv if not a.startswith("--") and a not in (language, template)]), language, template) or 0
    if "--layout" in argv:
        language = argv[argv.index("--language") + 1] if "--language" in argv else "chinese"
        template = argv[argv.index("--template") + 1] if "--template" in argv else None
        return layout(books([a for a in argv if not a.startswith("--") and a not in (language, template)]), language, template) or 0
    if "--why" in argv:
        i = argv.index("--why")
        return explain(argv[0], " ".join(argv[i + 1:]))
    names = "--names" in argv
    paths = books([a for a in argv if not a.startswith("--")])
    if not paths:
        print(__doc__)
        return 1
    if "--review" in argv:
        return review(paths)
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
