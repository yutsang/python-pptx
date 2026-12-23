"""Whose the cells of a range are: this report's own company's, or another's (2026-12-22).

Only the report's own company is evidence. Whose a cell is was decided when the workbook was read (workbook/scope.py), and the frames the tools read
already leave another company's cells out; what is asked here is what to tell the agent about them."""
from __future__ import annotations

from typing import Any, List, Optional, Tuple

#: how a tool speaks of cells whose company's name is not given: a total over several companies, or a name that stands on hidden cells only
SEVERAL = "another company, or several together"


def own_names(source: Any) -> Tuple[str, ...]:
    """Every name the report's company goes by, as the workbook was read under them (workbook/scope.py::settle)."""
    from ..workbook.titles import names_as_one
    ours = getattr(source, "ours", None)
    return names_as_one(ours if ours is not None else str(getattr(source, "entity_name", "") or "").strip())


def other_entity(source: Any, sheet: str, first: int, last: Optional[int] = None, left: int = 0, right: Optional[int] = None) -> Tuple[str, List[int]]:
    """The other company whose cells a range takes in, and the rows (0-based) it does so on; ('', []) when it takes in none. A range is asked cell by
    cell: one that begins in this company's table and ends in a sister's, below it or beside it, was read as this one's when only its first row
    was asked (the review of 054aca1)."""
    from ..workbook.visibility import left_out
    from .explore import frames
    last = first if last is None else last
    found = [(row, whose) for row, a, b, whose in left_out(frames(source).get(sheet)).theirs if first <= row <= last and left <= b and (right is None or a <= right)]
    if not found:
        return "", []
    return next((whose for _row, whose in found if whose), SEVERAL), sorted({row for row, _whose in found})
