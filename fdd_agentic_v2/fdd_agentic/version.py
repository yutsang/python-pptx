"""Which code wrote a report. The product is delivered as a folder, usually with no git beside it, so the code is identified by a fingerprint of
its own files: two machines that print the same fingerprint run the same package."""
from __future__ import annotations

import hashlib
from functools import lru_cache
from pathlib import Path

__version__ = "2.0.0a1"
#: the commit of the first product the deterministic layers were copied from (docs/PROVENANCE.json lists every file)
BASE_REVISION = "94c7f03"

_SUFFIXES = (".py", ".yml", ".md", ".json")


@lru_cache(maxsize=1)
def code_fingerprint() -> str:
    root = Path(__file__).resolve().parent
    digest = hashlib.sha256()
    for path in sorted(p for p in root.rglob("*") if p.is_file() and p.suffix in _SUFFIXES and "__pycache__" not in p.parts):
        digest.update(str(path.relative_to(root)).replace("\\", "/").encode("utf-8"))
        # line endings differ between a checkout on Windows and one on a Mac; the code does not
        digest.update(path.read_bytes().replace(b"\r\n", b"\n"))
    return digest.hexdigest()[:12]


def describe() -> str:
    return f"fdd_agentic {__version__} ({code_fingerprint()})"
