"""Which databooks carry a QoE or NAV bridge table, and what the reader makes of it.

    python ad-hoc/databook-probes/probe_bridges.py <folder or .xlsx> [<folder or .xlsx> ...]
    python ad-hoc/databook-probes/probe_bridges.py <folder> --names     # also print sheet names (they may carry a client's name: do not paste them)
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --why <tab name>   # for one tab: which label matched which class, which had none (labels, no figures)
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --contract         # what the evidence contract makes of each table found (2026-12-14): headers, unit, checks, issues; no row label, no figure
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --layout [--language english] [--template T.pptx]   # the body of each page without a model (2026-12-15): the schedule of items the page lists from the cells, and how many pages it takes in the template's box. Prints row labels and figures: read it on the machine, do not paste it
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --deck [--language english] [--template T.pptx]   # no model: writes fdd_pages_nomodel.pptx next to the book: the template's own slides, then the two pages drawn from the tables, with the schedule and the "not generated yet" line where the model's sentences go. Open it in PowerPoint to see the table and the body; the model's sentences are the only thing missing
    python ad-hoc/databook-probes/probe_bridges.py <book.xlsx> --trace           # no model (2026-12-15): is a cause of each item in the databook? text beside/under the table, cell comments, and where else each item's figure or wording appears (tab, cell, the text in that row)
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
    for i, path in enumerate(paths, 1):
        try:
            found = B.locate(path)
        except Exception as exc:                                                       # noqa: BLE001
            print(f"book {i}: UNREADABLE {type(exc).__name__}: {str(exc)[:160]}")
            continue
        for kind, bridge in found.bridges.items():
            schedule = BS.item_schedule(bridge, language)
            print(f"book {i} {kind}: unit {bridge.unit!r}, {sum(1 for part in schedule if part['type'] == 'item')} item(s)")
            # what the page draws (2026-12-17: the figures of the table are no longer copied into the box; an item says why it is there, or that nothing says)
            for part, paragraph in zip(schedule, BS._plan([], schedule, chinese)):
                head = {"heading": "", "note": "  ", "item": "  ", "child": "      "}[part["type"]]
                print(f"  {head}[{part['type']}] " + "".join(run[0] for run in paragraph["runs"]))
            missing = [part["lead"] for part in schedule if part["type"] == "item" and not part.get("why")]
            if missing:
                print(f"  reasons to add ({len(missing)}): " + "; ".join(missing))
            for number, label, note, why in BS.rows_not_drawn(bridge):                 # 2026-12-17: a row of the sheet with a note number or a dash that the page does not draw
                print(f"  row not drawn: row {number} ({label}{', note ' + note if note else ''}): {why}")
            shapes = {shape.name: shape for shape in Presentation(template).slides[0].shapes}
            if len(bridge.value_cols) == 1:                        # 2026-12-16: a one-period table is the narrow column and its commentary box the wide one
                BS._narrow_layout(shapes)
            box = shapes["textMainBullets"]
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
            for number, label, why in BS.unshown_remarks(bridge, schedule):            # 2026-12-16: a remark the sheet has and the page lacks is said here, free, with the row
                print(f"  remark not shown: row {number} ({label}): {why}")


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


def _col_index(letter):
    from openpyxl.utils import column_index_from_string
    return column_index_from_string(letter) - 1


def _col_letter(index):
    from openpyxl.utils import get_column_letter
    return get_column_letter(index + 1)


def comment_counts(path):
    """{tab: number of cell comments (notes) it carries}, from the file's own parts: no workbook load, so a big book costs milliseconds. Tabs with none are not listed."""
    import re
    import zipfile
    from xml.etree import ElementTree as ET
    main_ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel_id = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    out = {}
    try:
        z = zipfile.ZipFile(path)
    except Exception:                                                                  # noqa: BLE001
        return out
    with z:
        names = set(z.namelist())

        def rels(part):
            base, name = part.rsplit("/", 1)
            rels_part = f"{base}/_rels/{name}.rels"
            if rels_part not in names:
                return {}
            found = {}
            for r in ET.fromstring(z.read(rels_part)):
                target = r.get("Target", "")
                found[r.get("Id")] = (target.lstrip("/") if target.startswith("/") else os.path.normpath(f"{base}/{target}").replace("\\", "/"), r.get("Type", ""))
            return found

        sheets = ET.fromstring(z.read("xl/workbook.xml")).find(f"{main_ns}sheets")
        workbook_rels = rels("xl/workbook.xml")
        for sheet in sheets if sheets is not None else []:
            part = workbook_rels.get(sheet.get(rel_id), ("", ""))[0]
            count = 0
            for target, kind in (rels(part).values() if part in names else []):
                if target in names and kind.endswith("/comments"):
                    count += len(re.findall(rb"<comment[ >]", z.read(target)))
                elif target in names and kind.endswith("threadedComment"):
                    count += len(re.findall(rb"<threadedComment[ >]", z.read(target)))
            if count:
                out[sheet.get("name")] = count
    return out


def _numbers(frame):
    import pandas as pd
    return frame.apply(pd.to_numeric, errors="coerce").to_numpy(dtype=float)


def _row_text(frame, r, skip=None, limit=3, width=22):
    """The text cells of one row of a tab (left to right), cut: what a reader sees beside a figure."""
    out = []
    for c in range(frame.shape[1]):
        v = frame.iat[r, c]
        if isinstance(v, str) and len(v.strip()) >= 2 and c != skip:
            out.append(v.strip()[:width])
        if len(out) >= limit:
            break
    return out


def find_figure(frames, yuan, table_multiplier, exclude=(), limit=4, numbers=None):
    """Cells of other tabs that hold `yuan` (as yuan, thousand or ten thousand, within the rounding of the table's unit and of the other tab's): [(tab, address, text of the row)].
    Under 10,000 yuan only an exact yuan figure counts (a small figure is in every tab)."""
    import numpy as np
    hits, seen = [], set()
    scales = (1.0, 1000.0, 10000.0) if yuan >= 10000 else (1.0,)
    for name, frame in frames.items():
        if name in exclude:
            continue
        values = numbers.get(name) if numbers is not None else None
        if values is None:
            values = _numbers(frame)
            if numbers is not None:
                numbers[name] = values
        for scale in scales:
            tol = 0.5 if yuan < 10000 else 0.5 * max(table_multiplier or 1.0, scale)
            shown = np.abs(values * scale)
            for r, c in np.argwhere((np.abs(shown - yuan) <= tol) & (shown >= min(yuan, 10000.0))):
                if (name, r, c) in seen:
                    continue
                seen.add((name, r, c))
                hits.append((name, f"{_col_letter(int(c))}{int(r) + 1}", _row_text(frame, int(r))))
                if len(hits) >= limit:
                    return hits
    return hits


def find_wording(strings, label, exclude=(), limit=3):
    """Cells of other tabs whose text holds the item's own words: [(tab, address, the text, cut)]. `strings` is {tab: [(row, col, text)]}."""
    needle = label.strip().lower()
    hits = []
    for name, cells in strings.items():
        if name in exclude:
            continue
        for r, c, text in cells:
            if needle and needle in text.lower():
                hits.append((name, f"{_col_letter(c)}{r + 1}", text.strip()[:70]))
                if len(hits) >= limit:
                    return hits
    return hits


def trace(paths, language):
    """Is a cause of each item of the QoE and NAV pages in the databook? No model, no write. Per book: the cell comments of each tab; per table: the text cells beside the table (columns
    that are neither the label, the note number nor a period) and under it; per item the page lists: the cells of other tabs that hold its latest figure (with the text of their row: a
    counterparty, an age, a remark), the cells that hold its own words, and the tabs whose name the label contains. Prints labels, tab names and figures: read it on the machine that has the book."""
    from fdd_utils.ai.bridge_contract import unit_multiplier
    from fdd_utils.pptx import bridge_slides as BS
    for i, path in enumerate(paths, 1):
        try:
            found = B.locate(path)
            frames = frames_of(path)
        except Exception as exc:                                                       # noqa: BLE001
            print(f"book {i}: UNREADABLE {type(exc).__name__}: {str(exc)[:160]}")
            continue
        comments = comment_counts(path)
        print(f"book {i}: {len(frames)} visible tab(s); cell comments: " + (", ".join(f"{k} {v}" for k, v in comments.items()) or "none"))
        numbers, strings = {}, {}
        for name, frame in frames.items():
            strings[name] = [(r, c, v) for r in range(frame.shape[0]) for c in range(frame.shape[1]) if isinstance((v := frame.iat[r, c]), str) and len(v.strip()) >= 4]
        for kind, bridge in found.bridges.items():
            frame = frames.get(bridge.sheet)
            used = {_col_index(c) for c in [bridge.label_col, bridge.note_col, *bridge.value_cols] if c}
            rows = [r.row for r in bridge.rows]
            labels = {r.row: r.label for r in bridge.rows}
            first, last = (min(rows), max(rows)) if rows else (0, 0)
            beside, below = [], []
            if frame is not None and rows:
                for r in range(first, min(last, frame.shape[0]) + 1):
                    for c in range(frame.shape[1]):
                        v = frame.iat[r - 1, c]
                        if c not in used and isinstance(v, str) and len(v.strip()) >= 2:
                            beside.append((r, c, v.strip()))
                for r in range(last + 1, min(last + 31, frame.shape[0] + 1)):
                    for c in range(frame.shape[1]):
                        v = frame.iat[r - 1, c]
                        if isinstance(v, str) and len(v.strip()) >= 6:
                            below.append((r, c, v.strip()))
            print(f"{kind} (tab {bridge.sheet!r}, unit {bridge.unit!r}): {len(beside)} text cell(s) beside the table, {len(below)} under it, {comments.get(bridge.sheet, 0)} cell comment(s)")
            for r, c, v in beside[:12]:
                print(f"   beside, row {r} [{labels.get(r, '')[:24]}] col {_col_letter(c)}: {v[:80]}")
            for r, c, v in below[:8]:
                print(f"   under, row {r} col {_col_letter(c)}: {v[:80]}")
            schedule = BS.item_schedule(bridge, language)
            leads = [p["lead"] for p in schedule if p["type"] in ("item", "child")]
            multiplier = unit_multiplier(getattr(bridge, "unit", ""))
            tally = {"figure": 0, "wording": 0, "tab": 0, "none": 0}
            tabs = [n for n in frames if n != bridge.sheet and len(n.strip()) >= 2]
            for row in BS.display_rows(bridge):
                if row.label not in leads:
                    continue
                value = next((row.values[c] for c in reversed(bridge.value_cols) if row.values.get(c)), None)
                yuan = abs(value) * multiplier if value and multiplier else None
                hits = find_figure(frames, yuan, multiplier, exclude=(bridge.sheet,), numbers=numbers) if yuan else []
                words = find_wording(strings, row.label, exclude=(bridge.sheet,))
                named = [n for n in tabs if n.strip() in row.label]
                tally["figure"] += bool(hits)
                tally["wording"] += bool(words)
                tally["tab"] += bool(named)
                tally["none"] += not (hits or words or named)
                print(f"  {row.note + '. ' if row.note else ''}{row.label}" + (f"  (latest {BS._amount_text(yuan)})" if yuan else ("  (a figure, but the table's unit is not known: not searched)" if value and not multiplier else "  (no figure)")))
                for name, address, text in hits:
                    print(f"      figure also at {name}!{address}  | " + " | ".join(text))
                for name, address, text in words:
                    print(f"      wording also at {name}!{address}  | {text}")
                if named:
                    print(f"      tab named in the label: {', '.join(named)}")
                if not (hits or words or named):
                    print("      no other cell holds this figure or these words")
            print(f"  {kind}: {len(leads)} item(s): figure found elsewhere for {tally['figure']}, own words for {tally['wording']}, a tab named in the label for {tally['tab']}, nothing for {tally['none']}")


def main(argv):
    if "--trace" in argv:
        language = argv[argv.index("--language") + 1] if "--language" in argv else "chinese"
        return trace(books([a for a in argv if not a.startswith("--") and a != language]), language) or 0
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
