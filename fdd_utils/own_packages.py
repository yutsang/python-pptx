"""lxml where the machine's own copy does not load, from a folder of this product and without touching anybody else's.

2026-12-23, a server several apps share: its lxml folder had no compiled part for the Python that ran the page. Everything else imported, so the page
opened, and the first workbook was called unreadable and its reader told to save it again in Excel. The deck needs lxml as well (python-pptx is built
on it), so it cannot be done without. `data/packages/` is used only where the machine's lxml does not load, and an update leaves it where it is."""
from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

from . import paths


def folder() -> Path:
    return paths.data_dir() / "packages"


def fault() -> str:
    """Why nothing can be read or written on this machine, and the command that puts it right. '' where lxml loads."""
    try:
        from lxml import etree  # noqa: F401
    except ImportError as exc:
        return (f"this is not about the workbook: the Python package lxml does not load in this machine's Python {sys.version.split()[0]} ({str(exc)[:240]}). Run  "
                f"\"{sys.executable}\" -m pip install --upgrade --no-deps --target \"{folder()}\" lxml  and start the page again")
    return ""


def use() -> None:
    """lxml alone is pointed at the folder; the import path stays as it is, so no other package can come from there."""
    own = folder() / "lxml"
    if (own / "__init__.py").is_file() and fault():
        for name in [n for n in sys.modules if n.split(".")[0] == "lxml"]:   # the half that did load would be found before the new one
            del sys.modules[name]
        spec = importlib.util.spec_from_file_location("lxml", own / "__init__.py", submodule_search_locations=[str(own)])
        sys.modules["lxml"] = module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
