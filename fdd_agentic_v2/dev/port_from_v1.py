"""Copy the proven deterministic layers of the first product into this one, and keep the record of it (development tool, not shipped).

    python dev/port_from_v1.py            # copies what is not here yet (run once, at the start)
    python dev/port_from_v1.py --check    # says which copied files were changed here since
    python dev/port_from_v1.py --record   # writes docs/PROVENANCE.json again from the files as they stand

Read from git at BASE, never from the working tree: the first product's tree holds its owner's uncommitted work, which is not this product's to take.
Every `.py` has `fdd_utils` renamed to `fdd_agentic` and the six source-layer modules moved from `agent/` to `sources/`. Nothing here imports the first
product: the copy is the point.

docs/PROVENANCE.json says, for every file of the package, where it came from: copied and untouched, copied and changed here (with the reason, from
CHANGED below), cut out of a first-product file (DERIVED), or written here. It also lists what was copied at first and then removed (DROPPED).
tests/test_independent.py holds the record to the files, with no git and no first product beside it, so a copied file edited without a reason
written down fails there. After such an edit: add the reason to CHANGED and run `--record` (needs git and the first product's history).
"""
from __future__ import annotations

import hashlib
import json
import re
import subprocess
import sys
from pathlib import Path

BASE = "94c7f03"
V2 = Path(__file__).resolve().parents[1]
REPO = V2.parent
PACKAGE = V2 / "fdd_agentic"
RECORD = V2 / "docs" / "PROVENANCE.json"

WHOLE_PACKAGES = ("workbook", "pptx")
ROOT_MODULES = ("financial_common.py", "financial_display_format.py", "keyword_registry.py", "console_guard.py", "delivery.py", "usage_ledger.py",
                "run_identity.py", "text_metrics.py", "mappings.yml", "report_lengths.yml", "font_metrics/arial_eng.json", "font_metrics/msyh_chi.json")
AI_MODULES = ("config.py", "client.py", "response_cache.py", "evidence_contract.py", "bridge_contract.py", "facts.py", "validator.py")
#: agent/<name>.py of the first product is sources/<name>.py here: what reads a workbook, with no model in it
SOURCE_MODULES = ("session.py", "layout.py", "tab_context.py", "explore.py", "state.py", "investigate.py")
UI_MODULES = ("views.py",)

_MOVED = "|".join(name[:-3] for name in SOURCE_MODULES)

#: copied, then changed in this product: what changed and why. One line per file; the hunks themselves are `--check` away.
CHANGED = {
    "fdd_agentic/ai/bridge_contract.py":
        "imports ai/figures.py, the part of the first product's ai/claims.py this product kept; a remark beside a row of the bridge is a note of its contract",
    "fdd_agentic/ai/client.py":
        "a second door, chat(messages, tools): the provider-specific part of _request moved into _send so both doors share it; _send is the one "
        "place the SDK is called and reports each attempt to offline.py, which refuses it when the run is offline; the reply's finish_reason and "
        "reasoning_content are returned so the loop can tell a cut reply and echo a provider's reasoning (dev/patch_client.py); the provider's "
        "SDK (openai, httpx) is imported when a client is built, not when the module is: a machine without it still starts, runs the offline "
        "model and is told what to install when a real model is asked for",
    "fdd_agentic/ai/config.py":
        "a local provider block with no model name is listed as 'Local model' (the first product printed the name of one specific model)",
    "fdd_agentic/ai/evidence_contract.py":
        "what a schedule hides leaves the contract once its checks are made (workbook/schedules.py says which rows and periods): no fact of a "
        "hidden row or column, a total hidden with its row or its column is the Financials' figure, in the sign the tab writes the account "
        "with, and an issue says what is hidden",
    "fdd_agentic/delivery.py":
        "the code is identified by the package's own fingerprint (version.py): this product is delivered as a folder with no git in it",
    "fdd_agentic/financial_display_format.py":
        "an example quoted in a comment uses a placeholder; no code changed",
    "fdd_agentic/financial_common.py":
        "package_file_path routes config.yml, template.pptx, logs and output to this product's own locations (paths.py); a machine with no "
        "config.yml yet reads an empty config instead of failing, so the offline model and the demo run before any key exists",
    "fdd_agentic/pptx/bridge_slides.py":
        "imports ai/figures.py; the NAV page's opening paragraph and the split between the band and the box are the writer's when it wrote them "
        "(own_opening, bands), Python's wording stays the default for a page nobody wrote; an example label quoted in a comment uses a "
        "placeholder; a row the sheet hides is drawn where a total adds it and is no item, no line of the opening or the band, and the fixed "
        "sentence on a tax exposure names no tax when one of the lines it is made of is hidden; a paragraph that says the databook's remark on an item "
        "again is known (says_again, remarks_of), a remark that ends in a bracket after its full stop gets no second one, a subtotal listed for its "
        "remark lists none of the lines already listed, and the Chinese lines of these pages carry the line-break rules, the language and the East "
        "Asian font the other pages have",
    "fdd_agentic/pptx/exporters.py":
        "a statement with no paragraph written gives up its spare template pages, so the trial deck of a half-written report is not padded "
        "with empty pages; the breakdown tables the packer refused for want of room are handed to the caller in the delivery's extras "
        "(tables_refused), where they were in the log only",
    "fdd_agentic/pptx/gen_packing.py":
        "the packing report is written to data/logs, not to whichever folder the product was started from; a paragraph pulled back across a "
        "cut between two slots gets back the white space the cut took (_cut_between: the bare join printed '...2023.The balance...' in English "
        "decks, text that was not the paragraph Python checked), and that pass says nothing moved when only that space was taken; the verdict "
        "of the check that an account and its breakdown table fit no slot is kept on the generator (_tables_refused), because it went to the log "
        "only and the preview told the agent the table was drawn",
    "fdd_agentic/pptx/gen_tables.py":
        "the unit written over the statement tables is read from the first rows of the report's own statements (unit_rows of workbook/flow.py), not "
        "from the first rows of the sheet in the file: those are another company's when its statements stand first",
    "fdd_agentic/pptx/helpers.py":
        "a marked clause is still found when the renderer dropped the sentence-ending mark at the end of the commentary (the mark's colour was "
        "lost on such a sentence)",
    "fdd_agentic/pptx/payloads.py":
        "the six rewrites that repaired figures and phrases a model had typed are not applied: every figure here is printed by Python from the "
        "evidence and the paragraph was checked as printed, so a rewrite after the check would put unchecked text on the slide; "
        "keep_without_balance: an account the agent wrote is not left out for failing _has_significant_balance (on a real databook that test "
        "read False for an account with 29 non-zero component facts); the default keeps the first product's behaviour; an example code quoted in a "
        "comment keeps its shape with placeholder letters",
    "fdd_agentic/pptx/generation.py":
        "the heading over a column with nothing in it is made invisible where it stands (_hide_label_band)",
    "fdd_agentic/run_identity.py":
        "config, template and log locations come from paths.py; code_revision is the package's fingerprint (version.py) and git is not asked: "
        "from a folder inside another repository git answers with that repository's commit",
    "fdd_agentic/sources/explore.py":
        "a tool's refusal is errors.ToolError; a text cell is shown to 240 characters (60 cut a remark mid-sentence); a numeric cell is shown "
        "as a number whatever its digits; every read is of the report's own frames as the sheet shows them (workbook/scope.py, "
        "visibility.shown) and says what was left out of it; the stage and the period of a column are read from the header rows whole; a read "
        "can give the cells' formulas beside the values the workbook stored, at the sheet's own addresses",
    "fdd_agentic/sources/layout.py":
        "a tab is read from the report's own frames (sources/explore.py::frames), not from the workbook's",
    "fdd_agentic/sources/session.py":
        "cut down to the reading of one workbook: the candidate paragraphs of the claim verifier, the base run, the overview's bookkeeping and "
        "add_related_evidence (a fixed list of account pairs) were left with the first product; which of the workbook's names are the report's "
        "company is settled, by a person where it is open, before anything is read (workbook/scope.py::settle, kept as ours and read_as); the "
        "Financials sheet that names the company is the one taken, and one no account comes to in any period is refused; the tables beside an "
        "account's own are read from the report's own frames, and an account's schedule goes down to its last row, hidden or not",
    "fdd_agentic/sources/state.py":
        "imports sources/survey.py, the part of the first product's agent/graph.py this product kept",
    "fdd_agentic/sources/tab_context.py":
        "a candidate table is no longer asked whether it is another company's: the frame it is read from holds none; the context the first "
        "product's prepared write was given (source_context and what used it, the text read off a tab's pictures in it) was cut out: nothing "
        "here called it",
    "fdd_agentic/text_metrics.py":
        "the template's location comes from paths.py",
    "fdd_agentic/usage_ledger.py":
        "the ledger's paths are worked out when used, so the data folder can be moved by an environment variable after import",
    "fdd_agentic/workbook/__init__.py":
        "does not export what is gone: text_export.py, and the match of a block's title with the company in schedules.py",
    "fdd_agentic/workbook/bridges.py":
        "a header cell Excel holds as a date is read as the label it is (the page drew the date row twice and headed the column with a timestamp); "
        "what the tab hides and what is another company's come with its frame (visibility.LeftOut) and are asked of the caller, where this "
        "module read the hidden rows from the XML by itself and knew of no hidden column; a hidden row gives no label, header, unit or remark; "
        "read_range, a block an agent bound, is gone with the agent that bound it",
    "fdd_agentic/workbook/databook.py":
        "the accounts are read from the report's own frames (workbook/scope.py), the cells of other companies emptied: a tab was read from the "
        "first table on it, a sister company's; a tab that holds nothing of the report's company is listed with that reason",
    "fdd_agentic/workbook/digest.py":
        "a sheet is indexed as the report is shown it (_shown_sheet): the titles, labels and units every reader takes from here were read from "
        "the whole frame, hidden rows and other companies' tables with it",
    "fdd_agentic/workbook/flow.py":
        "the statements are read from the report's own frame of the Financials sheet, in this workbook or in another file (scope.statements), and "
        "the first rows of that frame are handed on for the unit of the tables (unit_rows)",
    "fdd_agentic/workbook/inspector.py":
        "the caches of a workbook's frames and profile are keyed by the file's modification time and size as well as its path: a databook saved "
        "again at the same path was read as a mix of the old and the new; each frame carries the rows and columns its sheet hides "
        "(workbook/visibility.py::mark_hidden); a frame whose first rows were emptied is profiled from its first filled one (profile_own_rows); "
        "the semantic profile asks for the frames and does not open the file when it is given none",
    "fdd_agentic/workbook/reconcile.py":
        "the default mappings file is the package's own, not a path relative to the launch folder",
    "fdd_agentic/workbook/resolver.py":
        "the statements the mapping is made against are read from the frames it is given, not from the file again, and it asks for them: with none "
        "given it opened the file",
    "fdd_agentic/workbook/schedules.py":
        "the style and indent indexes use the same file-keyed cache as inspector.py; the total row of an account's second table is known by its "
        "label lowered, as the main schedule's rows are (matched as written, a row 'Total' was counted as a component, the block tied to no "
        "period, and an English-labelled tab had no breakdown table); titles, notes, remarks and the second table are read from the tab as the "
        "sheet shows it, a hidden column gives no figure, a hidden row's figure counts in the checks only (unseen_rows, unseen_periods), and "
        "the stage and date of a column are read from the header rows whole; a tab's own first block is read, where the one whose title names "
        "the company was preferred; a tab's frame is asked of the caller, where the file was read again when none was given",
    "fdd_agentic/workbook/statements.py":
        "takes the Financials sheet as a frame and opens no file: a sheet with the statements of two companies was read from the first",
    "fdd_agentic/workbook/supporting.py":
        "does not ask by itself whose a table is (_names_another_entity went by a word shared with the company's name): the frame it is given "
        "holds the report's own; where a table is, is asked of the whole frame, and what it says of the shown cells, for two hidden rows cut a "
        "table in two; a stage is not carried over a hidden column of the header",
    "fdd_agentic/workbook/visibility.py":
        "besides the hidden sheets it already listed, it reads which rows and columns each sheet hides (hidden_cells, with an XML parser), marks "
        "each frame with what it leaves out (LeftOut) and gives a frame as the sheet shows it (shown)",
}

#: cut out of a first-product file rather than copied whole: which file, and what was left behind
DERIVED = {
    "fdd_agentic/ai/figures.py": {
        "from": "fdd_utils/ai/claims.py",
        "how": "dev/treeshake.py kept the derived figures (movement, share, sum, difference, annualised flow, ratio) and how a period, an amount "
               "and a percentage are read from prose; the part that guessed which figure, period, subject and cause a free sentence meant was "
               "left behind, because a sentence here names its figures by handle"},
    "fdd_agentic/sources/survey.py": {
        "from": "fdd_utils/agent/graph.py",
        "how": "the inventory of the Financials' lines and their support was kept; Python's own search for every line with no tab, and the second "
               "model that supervised it, were left behind"},
}

#: copied at first and removed since: where the need went
DROPPED = {
    "fdd_agentic/ui/bottom.py": {"from": "fdd_utils/ui/bottom.py", "why": "the page's lower half is ui/page.py, written for the report session"},
    "fdd_agentic/ui/processed.py": {"from": "fdd_utils/ui/processed.py", "why": "its tables are drawn by ui/page.py from ui/views.py"},
    "fdd_agentic/ui/sidebar.py": {"from": "fdd_utils/ui/sidebar.py", "why": "the controls are ui/page.py's, over product.py"},
    "fdd_agentic/ui/state.py": {"from": "fdd_utils/ui/state.py", "why": "what the page remembers is the saved report session"},
    "dev/v1_make_demo_databook.py": {"from": "make_demo_databook.py", "why": "read once as a reference; demo/databook.py was written here"},
    "fdd_agentic/sources/investigate.py": {
        "from": "fdd_utils/agent/investigate.py",
        "why": "nothing here used it, and it opened the workbook by itself: a reader that asks nobody which cells are the report's is a way round "
               "workbook/scope.py. The agent reads and searches through sources/explore.py"},
    "fdd_agentic/workbook/text_export.py": {
        "from": "fdd_utils/workbook/text_export.py",
        "why": "nothing here used it, and it wrote whole tabs out as text, the hidden rows and other companies' tables with them"},
    "fdd_agentic/workbook/image_support.py": {
        "from": "fdd_utils/workbook/image_support.py",
        "why": "nothing here used it, and it read the pictures of a whole tab, whosever the rows are that they stand on. Pictures are not read here "
               "(docs/LIMITS.md)"},
}


def git(*args: str) -> bytes:
    return subprocess.run(["git", "-C", str(REPO), *args], capture_output=True, check=True).stdout


def manifest() -> list:
    """(file of the first product, file here) of everything taken from it and still here: what was DROPPED since is not in it."""
    out = []
    for package in WHOLE_PACKAGES:
        for path in git("ls-tree", "-r", "--name-only", BASE, f"fdd_utils/{package}").decode().split():
            out.append((path, "fdd_agentic/" + path[len("fdd_utils/"):]))
    out += [(f"fdd_utils/{name}", f"fdd_agentic/{name}") for name in ROOT_MODULES]
    out += [(f"fdd_utils/ai/{name}", f"fdd_agentic/ai/{name}") for name in AI_MODULES]
    out += [(f"fdd_utils/agent/{name}", f"fdd_agentic/sources/{name}") for name in SOURCE_MODULES]
    out += [(f"fdd_utils/ui/{name}", f"fdd_agentic/ui/{name}") for name in UI_MODULES]
    out.append(("inspect_pptx.py", "fdd_agentic/inspect_pptx.py"))
    return [(source, target) for source, target in out if target not in DROPPED]


def rewrite(text: str, target: str) -> str:
    text = text.replace("fdd_utils", "fdd_agentic")
    # the moved modules, absolute and relative
    text = re.sub(rf"fdd_agentic\.agent\.({_MOVED})\b", r"fdd_agentic.sources.\1", text)
    text = re.sub(rf"from \.\.agent\.({_MOVED}) import", r"from ..sources.\1 import", text)
    text = re.sub(rf"from \.\.agent import ({_MOVED})\b", r"from ..sources import \1", text)
    return text


def as_copied(source: str, target: str) -> bytes:
    """The bytes a file had when it was copied: the first product's blob at BASE, with the renames."""
    data = git("show", f"{BASE}:{source}")
    if source.endswith(".py"):
        data = rewrite(data.decode("utf-8"), target).encode("utf-8")
    return data


def digest(data: bytes) -> str:
    """sha256 with the line endings of a Mac: a checkout on Windows may hold the same file with CRLF, and it is the same file."""
    return hashlib.sha256(data.replace(b"\r\n", b"\n")).hexdigest()


def package_files() -> list:
    """Every file of the package the record has to account for, as posix paths from the product's folder."""
    return sorted(p.relative_to(V2).as_posix() for p in PACKAGE.rglob("*")
                  if p.is_file() and "__pycache__" not in p.parts and p.suffix in (".py", ".yml", ".md", ".json"))


def record() -> int:
    copied, problems = {}, []
    for source, target in manifest():
        path = V2 / target
        if not path.exists():
            problems.append(f"{target}: in the manifest and not here (add it to DROPPED, with the reason)")
            continue
        before, now = digest(as_copied(source, target)), digest(path.read_bytes())
        entry = {"from": source, "blob": git("rev-parse", f"{BASE}:{source}").decode().strip(), "copied_sha256": before, "sha256": now,
                 "state": "as copied" if before == now else "changed here"}
        if before != now:
            if target not in CHANGED:
                problems.append(f"{target}: changed here and CHANGED gives no reason")
                continue
            entry["why"] = CHANGED[target]
        elif target in CHANGED:
            problems.append(f"{target}: CHANGED gives a reason and the file is as it was copied")
        copied[target] = entry
    derived = {}
    for target, entry in DERIVED.items():
        path = V2 / target
        if not path.exists():
            problems.append(f"{target}: in DERIVED and not here")
            continue
        derived[target] = dict(entry, sha256=digest(path.read_bytes()))
    for target in DROPPED:
        if (V2 / target).exists():
            problems.append(f"{target}: in DROPPED and still here")
    if problems:
        print("the record was not written:")
        for line in problems:
            print("  " + line)
        return 1
    written_here = [name for name in package_files() if name not in copied and name not in derived]
    out = {
        "base": BASE,
        "what": "Where every file of the package fdd_agentic came from. 'copied' files were taken from the first product (fdd_utils) at the base "
                "commit with the package renamed; 'derived' files were cut out of a first-product file; 'written_here' is this product's own code. "
                "sha256 is of the file with LF line endings. Nothing at runtime reads the first product.",
        "counts": {"copied": len(copied), "as_copied": sum(1 for e in copied.values() if e["state"] == "as copied"),
                   "changed_here": sum(1 for e in copied.values() if e["state"] == "changed here"),
                   "derived": len(derived), "written_here": len(written_here), "dropped": len(DROPPED)},
        "copied": copied, "derived": derived, "dropped": DROPPED, "written_here": written_here,
    }
    RECORD.parent.mkdir(parents=True, exist_ok=True)
    RECORD.write_text(json.dumps(out, indent=1, sort_keys=True, ensure_ascii=False) + "\n", encoding="utf-8")
    print(f"record written: {RECORD.relative_to(V2)}  {out['counts']}")
    return 0


def main() -> int:
    if "--record" in sys.argv:
        return record()
    if "--check" in sys.argv:
        changed = []
        for source, target in manifest():
            path = V2 / target
            if path.exists() and digest(path.read_bytes()) != digest(as_copied(source, target)):
                changed.append(target)
        print(f"{len(manifest())} files copied from {BASE}; {len(changed)} changed here since:")
        for name in changed:
            print(f"  {name}{'' if name in CHANGED else '   (no reason in CHANGED)'}")
        return 0
    written = 0
    for source, target in manifest():
        path = V2 / target
        if path.exists() and "--force" not in sys.argv:
            continue
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(as_copied(source, target))
        written += 1
    print(f"copied {written} files from {BASE}; now run the patch scripts, then --record")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
