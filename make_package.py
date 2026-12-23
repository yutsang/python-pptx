#!/usr/bin/env python3
"""The product as it is put on a machine: fdd_app.py and fdd_utils/, in one .zip (or a folder).

    python make_package.py                  dist/fdd-agent-<version>-<code>.zip
    python make_package.py --folder DIR     the same files put into DIR (DIR must be empty or absent)
    python make_package.py --list           what would go in; nothing is written
    python make_package.py --record         after a file of the package was added or taken away: write fdd_utils/files.json again

What goes in is a list, not "everything except": the page's entry, and the package's code, settings example and documents. A machine's own files stand in
the package's folder too (config.yml, template.pptx, data/) and are not chosen. What can never go in is checked a second time on the files chosen (a
config.yml, a template or a deck, a workbook, a session, a log, anything under data/, a string shaped like a key): the build stops and names the file.

The zip is the same bytes for the same files (fixed order, fixed timestamps), so the sha256 printed here identifies a package."""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import List, Tuple

ROOT = Path(__file__).resolve().parent
PACKAGE = "fdd_utils"
SUFFIXES = (".py", ".yml", ".md", ".json", ".txt")

#: what a machine keeps in the package's folder: never chosen (config.json, logs/ and output/ are the ones of the product before 2.0)
_OF_THE_MACHINE = ("config.yml", "config.json", "data", "logs", "output", "__pycache__")
_NEVER_NAMES = ("config.yml", "config.json", "session.json", "events.jsonl", "usage.jsonl", "activity.jsonl")
_NEVER_SUFFIXES = (".pptx", ".potx", ".xlsx", ".xlsm", ".xls", ".csv", ".jsonl", ".log", ".pdf", ".png", ".jpg", ".jpeg", ".zip", ".pyc")
_NEVER_PARTS = ("data", "logs", "output", "dist", "__pycache__", ".git")
#: a credential written into a file: an OpenAI-style key, a bearer token, or a non-empty api_key value in YAML
_KEY_SHAPES = (re.compile(rb"sk-[A-Za-z0-9_\-]{20,}"), re.compile(rb"Bearer\s+[A-Za-z0-9_\-\.]{24,}"),
               re.compile(rb"""^\s*api_key\s*:\s*["']?(?!not-needed)[A-Za-z0-9_\-\.]{12,}["']?\s*(?:#.*)?$""", re.M))


def chosen() -> List[Path]:
    base = ROOT / PACKAGE
    out = [ROOT / "fdd_app.py"]
    for part in base.iterdir():
        if part.name not in _OF_THE_MACHINE:
            out += [part] if part.is_file() else part.rglob("*")
    return sorted((p for p in out if p.is_file() and p.suffix in SUFFIXES and "__pycache__" not in p.parts), key=lambda p: p.relative_to(ROOT).as_posix())


def refused(paths: List[Path]) -> List[Tuple[str, str]]:
    """(file, why) for every chosen file that must not leave the machine."""
    bad: List[Tuple[str, str]] = []
    for path in paths:
        rel = path.relative_to(ROOT)
        name = rel.as_posix()
        if rel.name in _NEVER_NAMES:
            bad.append((name, "a private or per-machine file"))
        elif rel.suffix.lower() in _NEVER_SUFFIXES:
            bad.append((name, f"a {rel.suffix} file (workbooks, decks, templates, logs and images stay on the machine)"))
        elif any(part in _NEVER_PARTS for part in rel.parts[:-1]):
            bad.append((name, "inside a folder that is never packaged"))
        elif any(shape.search(path.read_bytes()) for shape in _KEY_SHAPES):
            bad.append((name, "holds a string shaped like a credential"))
    return bad


def code_files() -> List[str]:
    """The names files.json holds: what the package's fingerprint is made of."""
    sys.path.insert(0, str(ROOT))
    from fdd_utils import version
    base = ROOT / PACKAGE
    return sorted({p.relative_to(base).as_posix() for p in version._files(base)} | {version.LISTED})


def write_zip(paths: List[Path], target: Path) -> str:
    target.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as archive:
        for path in paths:
            info = zipfile.ZipInfo(f"{target.stem}/{path.relative_to(ROOT).as_posix()}", date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            archive.writestr(info, path.read_bytes())
    return hashlib.sha256(target.read_bytes()).hexdigest()


def write_folder(paths: List[Path], target: Path) -> None:
    if target.exists() and any(target.iterdir()):
        raise SystemExit(f"{target} is not empty: give a new folder")
    for path in paths:
        out = target / path.relative_to(ROOT)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_bytes(path.read_bytes())


def main(argv: List[str] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--folder", help="put the files into this folder instead of writing a zip")
    parser.add_argument("--out", help="the zip to write (default: dist/fdd-agent-<version>-<code>.zip)")
    parser.add_argument("--list", action="store_true", help="print what would go in and stop")
    parser.add_argument("--record", action="store_true", help="write fdd_utils/files.json from the files that are there")
    args = parser.parse_args(argv)
    names = code_files()
    from fdd_utils import version
    listed = ROOT / PACKAGE / version.LISTED
    if args.record:
        listed.write_text(json.dumps(names, indent=0) + "\n", encoding="utf-8")
        print(f"{len(names)} files listed in {PACKAGE}/{version.LISTED}")
        return 0
    if not listed.is_file() or json.loads(listed.read_text(encoding="utf-8")) != names:
        print(f"NOT PACKAGED. {PACKAGE}/{version.LISTED} does not list the files that are there: look at what was added or taken away, then run with --record")
        return 1
    paths = chosen()
    bad = refused(paths)
    if bad:
        print("NOT PACKAGED. These files must not leave the machine:")
        for name, why in bad:
            print(f"  {name}: {why}")
        return 1
    code = version.code_fingerprint()
    if args.list:
        for path in paths:
            print(path.relative_to(ROOT).as_posix())
        print(f"{len(paths)} files, code {code}")
        return 0
    if args.folder:
        write_folder(paths, Path(args.folder).resolve())
        print(f"folder   {Path(args.folder).resolve()}")
    else:
        target = Path(args.out).resolve() if args.out else ROOT / "dist" / f"fdd-agent-{version.__version__}-{code}.zip"
        digest = write_zip(paths, target)
        print(f"package  {target}")
        print(f"sha256   {digest}")
    print(f"files    {len(paths)}  (code {code}, version {version.__version__})")
    print("left out config.yml, template.pptx, data/  (private or made on the machine)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
