"""Which code wrote a report. The product is delivered as a folder, usually with no git beside it, so the code is identified by a fingerprint of
its own files: two machines that print the same fingerprint run the same package."""
from __future__ import annotations

import hashlib
import json
from functools import lru_cache
from pathlib import Path
from typing import Tuple

__version__ = "2.0.0a1"
#: the commit of the first product the deterministic layers were copied from (docs/PROVENANCE.json lists every file)
BASE_REVISION = "94c7f03"

_SUFFIXES = (".py", ".yml", ".md", ".json")


def left_over() -> Tuple[str, ...]:
    """Files in the package's folder that this version does not have (docs/PROVENANCE.json lists the ones it has), as they stay behind when a copy is laid
    over an older one: named by the path from fdd_agentic/. 2026-12-22, the company's machine: three of them, one of which no longer imported, so `check`
    said there was a problem and printed a fingerprint nobody had given out."""
    root = Path(__file__).resolve().parent
    try:
        listed = json.loads((root.parent / "docs" / "PROVENANCE.json").read_text(encoding="utf-8"))
        known = {*listed["copied"], *listed["derived"], *listed["written_here"]}
    except (OSError, ValueError, KeyError):
        return ()
    names = (p.relative_to(root).as_posix() for p in _files(root))
    return tuple(name for name in names if f"{root.name}/{name}" not in known)


def _files(root: Path) -> list:
    return sorted(p for p in root.rglob("*") if p.is_file() and p.suffix in _SUFFIXES and "__pycache__" not in p.parts)


@lru_cache(maxsize=2)
def code_fingerprint(without: Tuple[str, ...] = ()) -> str:
    root = Path(__file__).resolve().parent
    digest = hashlib.sha256()
    for path in (p for p in _files(root) if p.relative_to(root).as_posix() not in without):
        digest.update(str(path.relative_to(root)).replace("\\", "/").encode("utf-8"))
        # line endings differ between a checkout on Windows and one on a Mac; the code does not
        digest.update(path.read_bytes().replace(b"\r\n", b"\n"))
    return digest.hexdigest()[:12]


def describe() -> str:
    return f"fdd_agentic {__version__} ({code_fingerprint()})"
