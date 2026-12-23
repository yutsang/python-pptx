"""Where this product keeps its own files. Nothing in the package looks outside these.

    <home>/config.yml                 providers and keys (private, per machine; start from config.example.yml)
    <home>/template.pptx              the company's deck template (private, per machine)
    <home>/data/sessions/             report sessions (a workbook's figures and commentary)
    <home>/data/output/               decks, each with its .delivery.json and .lineage.json
    <home>/data/logs/                 the usage ledger and the response cache
    <home>/data/uploads/              workbooks the page received
    <home>/data/packages/             an lxml of our own, only where the machine's does not load (own_packages.py)

`<home>` is this package's own folder: the product is `fdd_utils/` and `fdd_app.py`, and nothing else. Each location can be moved with an environment
variable, which is how a test or a second copy of the product keeps its files apart:

    FDD_AGENTIC_HOME  FDD_AGENTIC_CONFIG  FDD_AGENTIC_TEMPLATE  FDD_AGENTIC_DATA
"""
from __future__ import annotations

import os
from pathlib import Path

PACKAGE = Path(__file__).resolve().parent


def home() -> Path:
    return Path(os.environ.get("FDD_AGENTIC_HOME") or PACKAGE).resolve()


def config_path() -> Path:
    return Path(os.environ.get("FDD_AGENTIC_CONFIG") or home() / "config.yml")


def config_example_path() -> Path:
    return home() / "config.example.yml"


def template_path() -> Path:
    return Path(os.environ.get("FDD_AGENTIC_TEMPLATE") or home() / "template.pptx")


def data_dir() -> Path:
    return Path(os.environ.get("FDD_AGENTIC_DATA") or home() / "data")


def _made(path: Path) -> Path:
    path.mkdir(parents=True, exist_ok=True)
    return path


def logs_dir() -> Path:
    return _made(data_dir() / "logs")


def output_dir() -> Path:
    return _made(data_dir() / "output")


def sessions_dir() -> Path:
    return _made(data_dir() / "sessions")


def uploads_dir() -> Path:
    return _made(data_dir() / "uploads")


def package_file(name: str) -> Path:
    """A data file that ships inside the package (mappings.yml, report_lengths.yml, font_metrics/, playbooks/)."""
    return PACKAGE / name


#: names the copied modules ask `financial_common.package_file_path` for, and where each lives in this product
_ROUTED = {
    "config.yml": config_path,
    "config.example.yml": config_example_path,
    "template.pptx": template_path,
    "logs": logs_dir,
    "output": output_dir,
}


def routed(name: str) -> str:
    """`package_file_path` for the names above: config, template, logs and output are where this module says; anything else is a file of the package."""
    head, _, rest = str(name).replace("\\", "/").partition("/")
    if head in _ROUTED:
        base = _ROUTED[head]()
        return str(base / rest) if rest else str(base)
    return str(PACKAGE / name)
