"""The agent's tools, all of them local. `build_registry()` is the whole list: there is no other way for the agent to act."""
from __future__ import annotations

from ..runtime.registry import Registry


def build_registry() -> Registry:
    from . import finish, report, workbook
    return Registry(list(workbook.TOOLS) + list(report.TOOLS) + list(finish.TOOLS))
