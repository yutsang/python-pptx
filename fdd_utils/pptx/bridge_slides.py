"""The QoE and NAV pages of a deck, drawn from the bridge tables read off the databook (2026-12-14, agent.nav_qoe, the first end-to-end slice).

The pages are added to the deck AFTER the generator has saved it: nothing here touches the generator, its packing or its tables, so a deck made without
the tick box is the deck it always was. A page is cloned from the template's first slide (the title, the summary band, the commentary header and box,
the table placeholder: the same shapes the balance sheet page has, so its fonts and positions are the template's) and the placeholder is replaced by a
native table whose cells are the cells of the databook.

What is on a page, and who put it there:
  * the table: every figure is a cell the reader read (workbook/bridges.py); a figure that Excel keeps as 0.325 under a per cent format is shown 32.5%,
    a negative in brackets, a zero as -, a text cell ("[ - ]") as it is. Rows the sheet hides are not drawn (the sample deck omits some hidden rows and
    shows others, and no rule predicts which); the caller is told which of them hold figures.
  * the summary band: the first figure row and the subtotal rows of the last period, label and figure as the cells have them. No model.
  * the commentary: what the caller passes (verified sentences, later). With none, one line says it is not written, so a page is never mistaken for a
    finished one.

SLIDE_ORDER is data: the pages follow the others in this order, and the team may want them between the statements later. Moving them there means
moving slides in the saved deck, which this file does not do (the generator's slide order is the owner's file).
"""
from __future__ import annotations

import copy
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence

#: the order the pages follow the deck's own; a kind that is not in `bridges` is skipped
SLIDE_ORDER = ("QoE", "NAV")
SOURCE_SHAPES = ("projTitle", "coSummaryShape", "Text-commentary", "textMainBullets", "Table Placeholder")
#: statement name, commentary header, per language (generation.py words the other pages the same way: "财务概览 - 资产负债表（项目）", "Financial Overview - Balance Sheet")
_NAMES = {
    "QoE": {"zh": ("盈利质量分析", "盈利质量分析概览"), "en": ("Quality of Earnings", "Quality of earnings overview")},
    "NAV": {"zh": ("净资产", "净资产概览"), "en": ("Net Assets", "Net assets overview")},
}
_PENDING = {"zh": "本部分的评论尚未生成。", "en": "The commentary for this section has not been generated yet."}
_FONT = "Arial"
DARK_BLUE, HEADER_BLUE, GREY_TOTAL, SECTION_FILL = (0x00, 0x33, 0x8D), (0x1E, 0x4C, 0xE2), (0xD9, 0xD9, 0xD9), (0xF2, 0xF2, 0xF2)
MAX_ROWS_ON_A_PAGE = 34


def _chinese(language: str) -> bool:
    return str(language or "").strip().lower() in ("chi", "chn", "chinese", "zh")


def display_rows(bridge: Any) -> List[Any]:
    """The rows that are drawn: not hidden, not a CHECK row, not blank, and none before the first row that says something."""
    return bridge.visible_rows()


def format_value(row: Any, col: str) -> str:
    """One cell as the deck shows it: 1,234 / (1,234) / - / 32.5% / the text the cell holds."""
    text = (getattr(row, "texts", None) or {}).get(col)
    value = row.values.get(col)
    if value is None:
        return text or ""
    if "%" in (getattr(row, "formats", None) or {}).get(col, ""):
        return f"{value * 100:.1f}%"
    rounded = int(round(value))
    if rounded == 0:
        return "-"
    return f"({abs(rounded):,})" if rounded < 0 else f"{rounded:,}"


def summary_text(bridge: Any, language: str) -> str:
    """One line for the summary band, from the cells and nothing else: the last period, then the first figure row and the subtotals, each as its label and figure."""
    rows = display_rows(bridge)
    if not rows or not bridge.value_cols:
        return ""
    col = bridge.value_cols[-1]
    period = bridge.periods.get(col, "")
    chosen: List[Any] = []
    for row in rows:
        if row.values.get(col) is None or "%" in (row.formats or {}).get(col, ""):
            continue
        if not chosen or row.kind == "subtotal":
            chosen.append(row)
    parts = [f"{r.label} {format_value(r, col)}" for r in chosen[:4] if r.label]
    unit = f" ({bridge.unit})" if bridge.unit else ""
    head = f"{period}：" if _chinese(language) and period else (f"{period}: " if period else "")
    return head + ("；" if _chinese(language) else "; ").join(parts) + unit + ("。" if _chinese(language) else ".")


def _rgb(triple):
    from pptx.dml.color import RGBColor
    return RGBColor(*triple)


def _set_runs(shape: Any, lines: Sequence[str]) -> None:
    """Replace the text of a cloned text box with `lines`, one paragraph each, keeping the first paragraph's and first run's formatting."""
    frame = shape.text_frame
    first = frame.paragraphs[0]
    template_paragraph = copy.deepcopy(first._p)
    for extra in list(frame.paragraphs)[1:]:
        extra._p.getparent().remove(extra._p)
    for run in list(first.runs)[1:]:
        run._r.getparent().remove(run._r)
    lines = list(lines) or [""]
    if first.runs:
        first.runs[0].text = lines[0]
    else:
        first.text = lines[0]
    for line in lines[1:]:
        clone = copy.deepcopy(template_paragraph)
        first._p.getparent().append(clone)
    for paragraph, line in zip(frame.paragraphs, lines):
        if paragraph.runs:
            paragraph.runs[0].text = line
            for run in list(paragraph.runs)[1:]:
                run._r.getparent().remove(run._r)
        else:
            paragraph.text = line


def _size_commentary(shape: Any, chinese: bool) -> None:
    """Every commentary run of the deck is one size and one font (text.get_font_size_for_text: 9 pt Arial) with the paragraph's own spacing. The template's commentary box
    has no run at all, only an end mark at 2.17 pt, so the text _set_runs puts in it has no size of its own and comes out at the default 18 pt, twice the other pages'
    (a render of a deck with the pages, 2026-12-15; the fixture of the tests had a 10 pt run in it and hid it)."""
    from .text import get_font_name_for_text, get_font_size_for_text, get_line_spacing_for_text, get_space_after_for_text
    for paragraph in shape.text_frame.paragraphs:
        text = paragraph.text
        paragraph.line_spacing = get_line_spacing_for_text(text, chinese)
        paragraph.space_after = get_space_after_for_text(text, chinese)
        for run in paragraph.runs:
            run.font.size = get_font_size_for_text(text, force_chinese_mode=chinese)
            run.font.name = get_font_name_for_text(text)


def _size_summary(shape: Any, text: str, chinese: bool) -> None:
    """The template's band carries a 2pt placeholder size (the generator sets the size of every summary it writes, text.get_font_size_for_text), so a cloned
    band says nothing until its runs are sized the same way."""
    from .text import get_font_name_for_text, get_font_size_for_text
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = get_font_size_for_text(text, force_chinese_mode=chinese)
            run.font.name = get_font_name_for_text(text)


def _style_cell(cell: Any, text: str, *, bold: bool = False, color=(0, 0, 0), fill=None, align_right: bool = False, size_pt: float = 8.0, indent: int = 0) -> None:
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt
    cell.margin_left = cell.margin_right = Inches(0.04)
    cell.margin_top = cell.margin_bottom = Inches(0.01)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame = cell.text_frame
    frame.word_wrap = True
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.RIGHT if align_right else PP_ALIGN.LEFT
    run = paragraph.add_run()
    run.text = ("  " * indent) + text
    run.font.name, run.font.size, run.font.bold = _FONT, Pt(size_pt), bold
    run.font.color.rgb = _rgb(color)
    cell.fill.solid()
    cell.fill.fore_color.rgb = _rgb(fill or (255, 255, 255))


def _table(slide: Any, bridge: Any, frame: Any, title: str, language: str) -> Dict[str, Any]:
    """A native table where the template's placeholder is: header row (the unit, the periods), then every displayed row."""
    from pptx.util import Inches, Pt
    rows = display_rows(bridge)
    note = bool(bridge.note_col) and any(r.note for r in rows)
    cols = bridge.value_cols
    n_cols = 1 + (1 if note else 0) + len(cols)
    left, top, width, height = int(frame.left), int(frame.top), int(frame.width), int(frame.height)
    n_rows = 1 + len(rows)
    size = 8.0 if n_rows <= 24 else 7.0
    row_height = min(Inches(0.24), int(height / max(n_rows, 1)))
    shape = slide.shapes.add_table(n_rows, n_cols, left, top, width, row_height * n_rows)
    shape.name = "BridgeTable"
    table = shape.table
    table.first_row, table.horz_banding = True, False
    value_w = Inches(0.78) if len(cols) <= 3 else Inches(0.62)
    note_w = Inches(0.45) if note else 0
    label_w = max(int(width) - note_w - value_w * len(cols), Inches(1.2))
    widths = [label_w] + ([note_w] if note else []) + [value_w] * len(cols)
    for i, w in enumerate(widths):
        table.columns[i].width = int(w)
    for r in range(n_rows):
        table.rows[r].height = int(row_height)
    first = 2 if note else 1
    _style_cell(table.cell(0, 0), bridge.unit or title, bold=True, color=(255, 255, 255), fill=DARK_BLUE, size_pt=size)
    if note:
        _style_cell(table.cell(0, 1), "Note" if not _chinese(language) else "附注", bold=True, color=(255, 255, 255), fill=HEADER_BLUE, size_pt=size)
    for j, col in enumerate(cols):
        _style_cell(table.cell(0, first + j), bridge.periods.get(col, ""), bold=True, color=(255, 255, 255), fill=HEADER_BLUE, align_right=True, size_pt=size)
    in_section = False
    for i, row in enumerate(rows, start=1):
        header = row.kind == "header"
        total = row.kind == "subtotal"
        in_section = True if header else in_section
        fill = SECTION_FILL if header else GREY_TOTAL if total else None
        color = DARK_BLUE if header else (0, 0, 0)
        _style_cell(table.cell(i, 0), row.label, bold=header or total, color=color, fill=fill, size_pt=size, indent=1 if (in_section and row.kind == "line") else 0)
        if note:
            _style_cell(table.cell(i, 1), row.note, color=color, fill=fill, size_pt=size)
        for j, col in enumerate(cols):
            _style_cell(table.cell(i, first + j), format_value(row, col), bold=total, fill=fill, align_right=True, size_pt=size)
    return {"rows": len(rows), "columns": n_cols, "note_column": note}


def append_bridge_slides(deck_path: str, template_path: str, bridges: Dict[str, Any], *, language: str = "english", project_name: Optional[str] = None,
                         order: Iterable[str] = SLIDE_ORDER, commentary: Optional[Dict[str, List[str]]] = None) -> List[Dict[str, Any]]:
    """Add one page per bridge in `order` to the saved deck and save it. Returns one record per page: kind, slide number, rows drawn, hidden rows that hold
    figures (not drawn), and whether the commentary is a placeholder. Raises ValueError when the template's first slide lacks one of SOURCE_SHAPES, and
    leaves the deck as it was in that case."""
    from pptx import Presentation
    chinese = _chinese(language)
    template = Presentation(str(template_path))
    sources = {shape.name: shape for shape in template.slides[0].shapes}
    missing = [name for name in SOURCE_SHAPES if name not in sources]
    if missing:
        raise ValueError(f"the template's first slide has no {', '.join(missing)}")
    deck = Presentation(str(deck_path))
    layout = deck.slides[0].slide_layout
    added: List[Dict[str, Any]] = []
    for kind in order:
        bridge = bridges.get(kind)
        if bridge is None or not display_rows(bridge):
            continue
        name, overview = _NAMES[kind]["zh" if chinese else "en"]
        slide = deck.slides.add_slide(layout)
        for placeholder in list(slide.shapes):
            placeholder._element.getparent().remove(placeholder._element)
        for source in SOURCE_SHAPES:
            slide.shapes._spTree.append(copy.deepcopy(sources[source]._element))
        shapes = {shape.name: shape for shape in slide.shapes}
        head = f"财务概览 - {name}" + (f"（{project_name}）" if project_name else "") if chinese else f"Financial Overview - {name}"
        _set_runs(shapes["projTitle"], [head])
        summary = summary_text(bridge, language) or name
        _set_runs(shapes["coSummaryShape"], [summary])
        _size_summary(shapes["coSummaryShape"], summary, chinese)
        _set_runs(shapes["Text-commentary"], [overview])
        lines = list((commentary or {}).get(kind) or [])
        _set_runs(shapes["textMainBullets"], lines or [_PENDING["zh" if chinese else "en"]])
        _size_commentary(shapes["textMainBullets"], chinese)
        placeholder = shapes["Table Placeholder"]
        drawn = _table(slide, bridge, placeholder, name, language)
        placeholder._element.getparent().remove(placeholder._element)
        hidden = [r for r in bridge.hidden_with_values()]
        added.append({"kind": kind, "slide": len(deck.slides), "rows": drawn["rows"], "hidden_with_figures": [r.label for r in hidden],
                      "commentary_pending": not lines, "too_many_rows": drawn["rows"] > MAX_ROWS_ON_A_PAGE})
    if added:
        deck.save(str(deck_path))
    return added
