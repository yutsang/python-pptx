"""Which code wrote a report. The product is a folder, usually with no git beside it, so the code is identified by a fingerprint of
its own files: two machines that print the same fingerprint run the same package."""
from __future__ import annotations

import hashlib
import json
from functools import lru_cache
from pathlib import Path
from typing import Tuple

__version__ = "2.0.0"

_SUFFIXES = (".py", ".yml", ".md", ".json")
#: the files of this version, by their path in the package's folder (`python make_package.py --record` writes it, and a test holds it to the files)
LISTED = "files.json"
#: what stands in the package's folder and is no code: a machine's own files, the pages about the product, and what the product before this one left there
_NOT_CODE = ("data", "docs", "logs", "output", "__pycache__")
_PRIVATE = ("config.yml", "config.json")


def left_over() -> Tuple[str, ...]:
    """Files in the package's folder that this version does not have (files.json lists the ones it has), as they stay behind when a copy is laid
    over an older one: named by the path from fdd_utils/. 2026-12-22, the company's machine: three of them, one of which no longer imported, so `check`
    said there was a problem and printed a fingerprint nobody had given out."""
    root = Path(__file__).resolve().parent
    try:
        known = set(json.loads((root / LISTED).read_text(encoding="utf-8")))
    except (OSError, ValueError):
        return ()
    return tuple(name for name in (p.relative_to(root).as_posix() for p in _files(root)) if name not in known)


def _files(root: Path) -> list:
    found = [p for part in root.iterdir() if part.name not in _NOT_CODE + _PRIVATE for p in ([part] if part.is_file() else part.rglob("*"))]
    return sorted(p for p in found if p.is_file() and p.suffix in _SUFFIXES and "__pycache__" not in p.parts)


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
    return f"fdd_utils {__version__} ({code_fingerprint()})"
