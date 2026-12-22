#!/usr/bin/env python3
"""The deployable copy of FDD Agent 2.0: a .zip (or a folder) that runs on its own.

    python make_package.py                  dist/fdd-agent-<version>-<code>.zip
    python make_package.py --folder DIR     the same files unpacked into DIR (DIR must be empty or absent)
    python make_package.py --list           what would go in; nothing is written

What goes in is a list, not "everything except": the two entries, the package, the tests and the gate, the requirements, config.example.yml,
the page's theme, the README and docs, and the note that says where the company template goes. What can never go in is checked a second time on the files chosen
(a config.yml, a template or a deck, a workbook, a session, a log, anything under data/, a string shaped like a key): the build stops and names
the file. The private template and config.yml are copied onto the machine by hand, once (README, "First time on a machine").

The zip is the same bytes for the same files (fixed order, fixed timestamps), so the sha256 printed here identifies a package."""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple

ROOT = Path(__file__).resolve().parent

#: single files of the product folder. .gitignore goes along: a copy put under version control on another machine keeps its config.yml, its
#: template and its data/ out of it the same way.
FILES = ("fdd_app.py", "fdd_agent.py", "run_gate.py", "make_package.py", "requirements.txt", "config.example.yml", "README.md",
         "start_app.bat", "start_app.command", "templates/README.md", ".gitignore", ".streamlit/config.toml")
#: folders, with the suffixes taken from each
TREES = (("fdd_agentic", (".py", ".yml", ".md", ".json")), ("tests", (".py",)), ("docs", (".md", ".json")))

_NEVER_NAMES = ("config.yml", "session.json", "events.jsonl", "usage.jsonl", "activity.jsonl")
_NEVER_SUFFIXES = (".pptx", ".potx", ".xlsx", ".xlsm", ".xls", ".csv", ".jsonl", ".log", ".pdf", ".png", ".jpg", ".jpeg", ".zip", ".pyc")
_NEVER_PARTS = ("data", "dist", "__pycache__", ".git", "dev")
#: a credential written into a file: an OpenAI-style key, a bearer token, or a non-empty api_key value in YAML
_KEY_SHAPES = (re.compile(rb"sk-[A-Za-z0-9_\-]{20,}"), re.compile(rb"Bearer\s+[A-Za-z0-9_\-\.]{24,}"),
               re.compile(rb"""^\s*api_key\s*:\s*["']?(?!not-needed)[A-Za-z0-9_\-\.]{12,}["']?\s*(?:#.*)?$""", re.M))


def chosen() -> List[Path]:
    out: List[Path] = []
    for name in FILES:
        path = ROOT / name
        if path.is_file():
            out.append(path)
    for folder, suffixes in TREES:
        base = ROOT / folder
        if base.is_dir():
            out.extend(p for p in base.rglob("*") if p.is_file() and p.suffix in suffixes and "__pycache__" not in p.parts)
    return sorted(set(out), key=lambda p: p.relative_to(ROOT).as_posix())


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
        else:
            data = path.read_bytes()
            for shape in _KEY_SHAPES:
                if shape.search(data):
                    bad.append((name, "holds a string shaped like a credential"))
                    break
    return bad


def missing() -> List[str]:
    return [name for name in FILES if not (ROOT / name).is_file()]


def manifest(paths: List[Path]) -> Dict[str, object]:
    sys.path.insert(0, str(ROOT))
    from fdd_agentic import version
    files = {p.relative_to(ROOT).as_posix(): hashlib.sha256(p.read_bytes().replace(b"\r\n", b"\n")).hexdigest() for p in paths}
    return {"product": "FDD Agent", "version": version.__version__, "code": version.code_fingerprint(), "base_revision": version.BASE_REVISION,
            "files": files, "not_included": ["config.yml (copy config.example.yml and fill it in)", "templates/template.pptx (the company template)",
                                             "data/ (sessions, uploads, output, logs: made on first use)"]}


def write_zip(paths: List[Path], target: Path, listing: Dict[str, object]) -> str:
    target.parent.mkdir(parents=True, exist_ok=True)
    top = target.stem
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as archive:
        def put(name: str, data: bytes) -> None:
            info = zipfile.ZipInfo(f"{top}/{name}", date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = (0o755 if name.endswith((".command", ".sh")) else 0o644) << 16
            archive.writestr(info, data)
        for path in paths:
            put(path.relative_to(ROOT).as_posix(), path.read_bytes())
        put("MANIFEST.json", json.dumps(listing, indent=1, sort_keys=True).encode("utf-8"))
    return hashlib.sha256(target.read_bytes()).hexdigest()


def write_folder(paths: List[Path], target: Path, listing: Dict[str, object]) -> None:
    if target.exists() and any(target.iterdir()):
        raise SystemExit(f"{target} is not empty: give a new folder")
    for path in paths:
        out = target / path.relative_to(ROOT)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_bytes(path.read_bytes())
    (target / "MANIFEST.json").write_text(json.dumps(listing, indent=1, sort_keys=True), encoding="utf-8")


def main(argv: List[str] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--folder", help="unpack into this folder instead of writing a zip")
    parser.add_argument("--out", help="the zip to write (default: dist/fdd-agent-<version>-<code>.zip)")
    parser.add_argument("--list", action="store_true", help="print what would go in and stop")
    args = parser.parse_args(argv)
    paths = chosen()
    absent = missing()
    if absent:
        print("not in the product folder, so the package would be incomplete: " + ", ".join(absent))
        return 1
    bad = refused(paths)
    if bad:
        print("NOT PACKAGED. These files must not leave the machine:")
        for name, why in bad:
            print(f"  {name}: {why}")
        return 1
    listing = manifest(paths)
    if args.list:
        for name in listing["files"]:                                        # type: ignore[union-attr]
            print(name)
        print(f"{len(paths)} files, code {listing['code']}")
        return 0
    if args.folder:
        write_folder(paths, Path(args.folder).resolve(), listing)
        print(f"folder   {Path(args.folder).resolve()}")
    else:
        target = Path(args.out).resolve() if args.out else ROOT / "dist" / f"fdd-agent-{listing['version']}-{listing['code']}.zip"
        digest = write_zip(paths, target, listing)
        print(f"package  {target}")
        print(f"sha256   {digest}")
    print(f"files    {len(paths)}  (code {listing['code']}, version {listing['version']})")
    print("left out config.yml, templates/template.pptx, data/  (private or made on the machine)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
