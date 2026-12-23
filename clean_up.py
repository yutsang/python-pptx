#!/usr/bin/env python3
"""Leaves the product in this folder and nothing else, after a year of files laid over each other.

    python clean_up.py

It shows what it is about to do and asks once. Old code, which git has, is deleted. Everything else that is no part of the product (databooks, decks, notes,
the old product's folder) may be the only copy there is: it is moved to a folder beside this one, <this folder>_old, to be looked through or deleted there.
fdd_utils/ is not touched. In a git checkout it does nothing."""
from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path
from typing import List

ROOT = Path(__file__).resolve().parent
KEPT = ("fdd_app.py", "fdd_utils", "readme.md", "run_app.bat", "make_deploy_package.py", "clean_up.py", "fdd_deploy.zip", "venv")
OLD_CODE = ("requirements.txt", "run_gate.py", "make_package.py", "admin_code.py", "apply_private_settings.py", "check_config_path.py", "deploy_check.py",
            "diagnose_capacity_gap.py", "diagnose_summary.py", "fdd_agent.py", "inspect_databook.py", "inspect_evidence.py", "inspect_pptx.py", "inspect_render_truth.py",
            "inspect_single_slot.py", "inspect_table_bands.py", "inspect_table_height.py", "make_demo_databook.py", "measure_boundheight.bas", "methods.md",
            "verify_packing_cfg.py", ".gitignore")
OLD_CODE_FOLDERS = ("fdd_agentic_v2", "ad-hoc", "tests", "font_metrics", ".github", "__pycache__")
#: what is code in those folders; a deck, a workbook, a note, a config.yml or a data/ found there is moved like the rest
CODE = (".py", ".pyc", ".bas", ".bat", ".command", ".toml", ".yml", ".json", ".txt")


def is_code(path: Path) -> bool:
    inside = path.relative_to(ROOT).parts
    return (path.suffix.lower() in CODE or path.name == ".gitignore") and path.name.lower() not in ("config.yml", "config.json") and "data" not in inside


def plan() -> tuple:
    """(the files to delete, the files and folders to move)"""
    delete: List[Path] = []
    move: List[Path] = []
    for path in sorted(ROOT.iterdir()):
        name = path.name.lower()
        if name in OLD_CODE_FOLDERS and path.is_dir():
            for file in sorted(p for p in path.rglob("*") if p.is_file()):
                (delete if is_code(file) else move).append(file)
        elif name in OLD_CODE and path.is_file():
            delete.append(path)
        elif name not in KEPT and not name.startswith("."):
            move.append(path)
    return delete, move


def free(path: Path) -> Path:
    """`path`, or the first "path (2)" that is not there yet."""
    n, out = 2, path
    while out.exists():
        out = path.with_name(f"{path.stem} ({n}){path.suffix}")
        n += 1
    return out


def main() -> int:
    if (ROOT / ".git").exists() or not (ROOT / "fdd_utils" / "cli.py").is_file():
        print("Nothing done: this is a git checkout, or a folder without the product in it")
        return 1
    delete, move = plan()
    old = ROOT.with_name(ROOT.name + "_old")
    if not delete and not move:
        print("Nothing to do: only the product is here")
        return 0
    print(f"Move to {old}:")
    for path in move:
        print(f"  {path.relative_to(ROOT)}{os.sep if path.is_dir() else ''}")
    tops = sorted({path.relative_to(ROOT).parts[0] for path in delete})
    print(f"Delete {len(delete)} files of old code, in: {', '.join(tops) or '-'}")
    if input("Go on? y / n: ").strip().lower() not in ("y", "yes"):
        print("Nothing done")
        return 1
    failed = []

    def done(path: Path, act) -> None:
        try:
            act()
        except OSError as exc:
            failed.append(f"  {path.relative_to(ROOT)}: {exc.strerror or exc}")

    for path in move:
        target = free(old / path.relative_to(ROOT))
        done(path, lambda: (target.parent.mkdir(parents=True, exist_ok=True), shutil.move(str(path), str(target))))
    for path in delete:
        done(path, path.unlink)
    for name in OLD_CODE_FOLDERS:                                            # the folders are empty now, but for what could not be moved
        for folder in sorted((p for p in (ROOT / name).rglob("*") if p.is_dir()), reverse=True) + [ROOT / name]:
            if folder.is_dir() and not any(folder.iterdir()):
                folder.rmdir()
    if failed:
        print("Left where they are (open in another program?). Close it and run this again:")
        print("\n".join(failed))
        return 1
    print(f"Done. Here: {', '.join(sorted(p.name for p in ROOT.iterdir()))}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
