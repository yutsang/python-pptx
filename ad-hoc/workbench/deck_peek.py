"""Free; no model call. What the first slides of a deck hold in the places that were hard to judge from a paste: the corner cell of each
table, a few of its rows, how large its figures are, and the text boxes that are empty or carry type smaller than the rest.

    python ad-hoc/workbench/deck_peek.py                 the newest deck in fdd_utils/output
    python ad-hoc/workbench/deck_peek.py NAME           the newest deck there whose file name holds NAME
    python ad-hoc/workbench/deck_peek.py deck.pptx       that file
    python ad-hoc/workbench/deck_peek.py NAME --slides 4  the first 4 slides (default 3)
    python ad-hoc/workbench/deck_peek.py NAME --slides 2 --rows 30 --cols 6   every row and column of a table (default 4 and 4)

Cells are printed as repr, so an empty string, a lone space and a non-breaking space differ. The same lines are written to
fdd_utils/output/peek_<time>.txt as UTF-8 (a Windows console shows Chinese unreliably); paste from the file when the console garbles it.

The largest figure in a table says which unit it is in: 214,000,000 is yuan, 214,000 is 千元. It reads the deck only. It does not say how
PowerPoint lays the slide out.
"""
from __future__ import annotations

import argparse
import re
import sys
import time
from pathlib import Path
from typing import Iterator, List, Optional

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
OUTPUT = ROOT / "fdd_utils" / "output"
SMALL_PT = 7.0                                   # the body is 9pt; a run under this is what a reader cannot read
FIGURE = re.compile(r"^\(?-?\d[\d,]*(\.\d+)?\)?$")


def find_deck(what: str = "", folder: Path = OUTPUT) -> Optional[Path]:
    """The deck `what` names: a file that exists, or the newest .pptx in `folder` whose name holds `what` (all of them when empty)."""
    if what and Path(what).is_file():
        return Path(what)
    decks = [p for p in folder.glob("*.pptx") if not p.name.startswith("~$") and what in p.name]
    return max(decks, key=lambda p: p.stat().st_mtime) if decks else None


def shapes_of(shapes) -> Iterator:
    for shape in shapes:
        if shape.shape_type == 6:                                    # a group: the real content is inside
            yield from shapes_of(shape.shapes)
        else:
            yield shape


def figure_of(text: str) -> Optional[float]:
    """The number a cell holds when it holds only a number (a date, a percentage or a label is not one), else None."""
    t = text.strip().replace(" ", "")
    if not FIGURE.match(t):
        return None
    try:
        return abs(float(t.strip("()").replace(",", "")))
    except ValueError:
        return None


def table_lines(table, rows: int = 4, cols: int = 4) -> List[str]:
    grid = [[cell.text for cell in row.cells] for row in table.rows]
    out = [f"    table {len(grid)} rows x {len(grid[0]) if grid else 0} columns   corner cell: {grid[0][0]!r}" if grid else "    table with no rows"]
    for row in grid[:rows]:
        out.append("      " + " | ".join(repr(c) for c in row[:cols]))
    figures = [f for row in grid for f in (figure_of(c) for c in row) if f is not None]
    if figures:
        big = max(figures)
        out.append(f"    largest figure: {big:,.0f} ({len(str(int(big)))} digits)")
    return out


def frame_lines(shape) -> List[str]:
    runs = [r for p in shape.text_frame.paragraphs for r in p.runs if r.text.strip()]
    chars = sum(len(r.text) for r in runs)
    sizes = sorted({r.font.size.pt for r in runs if r.font.size is not None})
    head = f"    text box {shape.name!r}: {chars} characters"
    if not chars:
        return [head + "   EMPTY"]
    out = [head + (f", type {sizes[0]:g} to {sizes[-1]:g} pt" if sizes else ", type size inherited")]
    out += [f"      under {SMALL_PT:g} pt ({r.font.size.pt:g}): {r.text[:40]!r}" for r in runs if r.font.size is not None and r.font.size.pt < SMALL_PT][:4]
    return out


def peek(path: Path, slides: int = 3, rows: int = 4, cols: int = 4) -> List[str]:
    from pptx import Presentation
    deck = Presentation(str(path))
    lines = [f"{path.name}   {len(deck.slides)} slides"]
    for number, slide in enumerate(deck.slides, 1):
        if number > slides:
            break
        lines.append(f"  slide {number}")
        for shape in shapes_of(slide.shapes):
            if getattr(shape, "has_table", False) and shape.has_table:
                lines += table_lines(shape.table, rows, cols)
            elif getattr(shape, "has_text_frame", False) and shape.has_text_frame:
                lines += frame_lines(shape)
    return lines


def main(argv: Optional[List[str]] = None) -> int:
    try:
        sys.stdout.reconfigure(errors="replace")                         # type: ignore[attr-defined]
    except Exception:                                                    # noqa: BLE001
        pass
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck", nargs="?", default="", help="a .pptx file, or text in the name of a deck in fdd_utils/output (default: the newest)")
    ap.add_argument("--slides", type=int, default=3, help="how many slides from the first (default 3)")
    ap.add_argument("--rows", type=int, default=4, help="rows of each table to print (default 4)")
    ap.add_argument("--cols", type=int, default=4, help="columns of each table to print (default 4)")
    args = ap.parse_args(argv)
    path = find_deck(args.deck)
    if path is None:
        print(f"no deck found for {args.deck!r} in {OUTPUT}")
        return 1
    lines = peek(path, args.slides, args.rows, args.cols)
    OUTPUT.mkdir(parents=True, exist_ok=True)
    target = OUTPUT / f"peek_{time.strftime('%Y%m%d_%H%M%S')}.txt"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n".join(lines))
    print(f"same lines as UTF-8: {target}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
