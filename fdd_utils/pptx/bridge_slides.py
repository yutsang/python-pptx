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


def _repeats_the_header(row: Any, bridge: Any) -> bool:
    """A row with no figure whose every cell is the period label the header above already carries: the databook's own header, which the page draws as its first row
    ("人民币千元 | 注释 | 2023年 | 2024年" under the page's own "人民币千元 | 附注 | 2023年 | 2024年", photos of a deck with the pages, 2026-12-15). It holds no figure, so the
    contract, which reads bridge.visible_rows(), is not touched."""
    texts = getattr(row, "texts", None) or {}
    if not texts or any(v is not None for v in row.values.values()):
        return False
    return all(text == bridge.periods.get(col) for col, text in texts.items())


def hidden_rows_the_totals_add(bridge: Any) -> set:
    """The sheet rows the sheet hides, that hold a figure, and that a total above the "other considerations" heading is worked out from (by its own formulas, down to the
    lines). A table that leaves them out does not foot: the NAV of the team's report has a hidden row of (5) between 313,468 less 4,339 and 309,129, and the page drew
    313,468, (4,118), (216) and 309,129, five off (a deck with the pages, 2026-12-15). The team's own page draws that row. A hidden row that no total adds (the tax
    items under the exposure, which the team's page leaves out) stays out. Ratio rows are not totals of lines. The contract is not touched: it reads bridge.visible_rows(),
    so no sentence rests on these rows, and the delivery says which were drawn."""
    heading = bridge.consideration_heading()
    leaves: set = set()
    for row in bridge.visible_rows():
        if row.kind != "subtotal" or (heading is not None and row.row > heading):
            continue
        if any("%" in str(v) for v in (row.formats or {}).values()) or any("/" in str(v) for v in (row.formulas or {}).values()):
            continue
        leaves.update(bridge.rows_adding_up_to(row.row) or [])
    return {r.row for r in bridge.rows if r.hidden and r.row in leaves and r.kind not in ("blank", "check", "header")
            and any(v not in (None, 0, 0.0) for v in r.values.values())}


def display_rows(bridge: Any) -> List[Any]:
    """The rows that are drawn: not hidden (except those a total adds, hidden_rows_the_totals_add), not a CHECK row, not blank, and not the databook's own header
    repeated under the page's."""
    shown = {r.row for r in bridge.visible_rows()} | hidden_rows_the_totals_add(bridge)
    return [r for r in bridge.rows if r.row in shown and not _repeats_the_header(r, bridge)]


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
            # Black and not bold, as the other pages' commentary runs are (gen_tables sets both on every run it writes). The template's commentary box has no run, so
            # a run put into it inherits the theme's default text colour, and on the company's template that is white: the sentences were there and could not be read
            # (photos of a deck with the pages, 2026-12-15). The local template's default is black, so a render here does not show it; the test reads the colour off the run.
            run.font.color.rgb = _rgb((0, 0, 0))
            run.font.bold = False


def _title(name: str, entity: Optional[str], chinese: bool) -> str:
    """`财务概览 - 净资产（甲项目）`, or `Financial Overview - Net Assets`; the other pages' form (PowerPointGenerator._statement_title) except that an English title
    never carried the entity here."""
    head = f"财务概览 - {name}" if chinese else f"Financial Overview - {name}"
    return f"{head}（{entity}）" if chinese and entity else head


def _title_fits(shape: Any, text: str, chinese: bool) -> bool:
    """Does `text` fit on one line of the title box? The measure of PowerPointGenerator._titles_fit_with_entity (the run's own size, the box's own margins, the
    shipped font metrics), for one box. True when the size or the metrics are not known: nothing is removed on a guess. The measurer does not know the weight, and
    the title is bold, so only real PowerPoint says where the line breaks."""
    try:
        from fdd_utils.text_metrics import get_measurer
        from . import helpers as _helpers
        from .generation import PowerPointGenerator
        path = _helpers._resolve_font_metrics_path(chinese, {})
        size = PowerPointGenerator._title_font_pt(shape)
        if not path or not size:
            return True
        measurer = get_measurer(_helpers._measurer_family(chinese, {}), size, is_cjk=chinese, metrics_path=path)
        frame = shape.text_frame
        inset = sum(int(m if m is not None else 91440) for m in (frame.margin_left, frame.margin_right)) / 12700.0
        return measurer.text_width_pt(text) <= shape.width / 12700.0 - inset
    except Exception:                                       # noqa: BLE001 -- the title is cosmetic; the full text stands when it cannot be measured
        return True


def _drop_entity_that_does_not_fit(shape: Any, name: str, chinese: bool) -> None:
    """The title is one line at 32 pt in a box that spAutoFit grows downward, so a long entity (the databook's file name, when no project name is set) wrapped to a
    second line that drew over the summary band under it (photos of a deck with the pages, 2026-12-15). The other pages drop the entity from every title when one
    is too long (label_statement_slides); a page added after the generator has saved does the same for its own title."""
    if _title_fits(shape, shape.text_frame.text, chinese):
        return
    _set_runs(shape, [_title(name, None, chinese)])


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
    # " ", never "": PowerPoint does not measure a run with an empty <a:t/> for line height and falls back to the theme default, which grows the row (the generator's
    # _set_cell has the same rule, and the 2026-08-11 blank-space page was this). A third of this table's cells are empty (the note column, the figures of a heading row), and the
    # 23-row QoE table came out 5.3 in tall in a deck with the pages, 0.4 in more than the 4.88 in it was given, over the footer (2026-12-15).
    run.text = ("  " * indent) + text or " "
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
        _set_runs(shapes["projTitle"], [_title(name, project_name, chinese)])
        _drop_entity_that_does_not_fit(shapes["projTitle"], name, chinese)
        lines = list((commentary or {}).get(kind) or [])
        # The band under the title is the page's headline. The team's pages put a sentence there; a strip of the first figures ("EBITDA 11,117; 成本费用截止性调整 442;
        # ...", in the table's thousands) read as nothing and picked lines by position (a deck with the pages, 2026-12-15). The first verified sentence is the headline
        # (the brief puts it first) and is not said again in the box; with fewer than two the band keeps the figures and the box keeps its sentence.
        if len(lines) >= 2:
            summary, body = lines[0], lines[1:]
        else:
            summary, body = summary_text(bridge, language) or name, lines
        _set_runs(shapes["coSummaryShape"], [summary])
        _size_summary(shapes["coSummaryShape"], summary, chinese)
        _set_runs(shapes["Text-commentary"], [overview])
        _set_runs(shapes["textMainBullets"], body or [_PENDING["zh" if chinese else "en"]])
        _size_commentary(shapes["textMainBullets"], chinese)
        placeholder = shapes["Table Placeholder"]
        drawn = _table(slide, bridge, placeholder, name, language)
        placeholder._element.getparent().remove(placeholder._element)
        also_drawn = hidden_rows_the_totals_add(bridge)
        hidden = [r for r in bridge.hidden_with_values() if r.row not in also_drawn]
        added.append({"kind": kind, "slide": len(deck.slides), "rows": drawn["rows"], "hidden_with_figures": [r.label for r in hidden],
                      "hidden_drawn": [r.label for r in bridge.rows if r.row in also_drawn],
                      "commentary_pending": not lines, "too_many_rows": drawn["rows"] > MAX_ROWS_ON_A_PAGE})
    if added:
        deck.save(str(deck_path))
    return added
