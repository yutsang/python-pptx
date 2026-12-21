"""A plain template with the shapes the renderer fills, for a machine that has not been given the company's template yet.

The company's `templates/template.pptx` is private and is not part of this product's package. Without it the product could not show that an
install works, so this builds a stand-in: the same slide size, the same eight slides, the same shape names at the same positions (both are in the
renderer's code and tests already), and nothing of the company's look. A deck made on it is labelled as made on the demo template
(report/render.py), so it is never mistaken for a deliverable.

    slide 1, 5     the first page of the balance sheet / the income statement: title, summary band, statement table, one commentary box
    slide 2-4, 6-8 continuation pages: title, a left and a right commentary box
"""
from __future__ import annotations

from typing import Tuple

SLIDE_INCHES = (10.833, 7.5)
#: name, left, top, width, height (inches)
FIRST_PAGE: Tuple[Tuple[str, float, float, float, float], ...] = (
    ("projTitle", 0.54, 0.48, 9.76, 0.78),
    ("coSummaryShape", 0.54, 0.92, 9.76, 0.55),
    ("Text-commentary", 5.52, 1.71, 4.78, 0.28),
    ("textMainBullets", 5.52, 1.99, 4.78, 4.60),
    ("Table Placeholder", 0.54, 1.71, 4.78, 4.88),
)
CONTINUATION: Tuple[Tuple[str, float, float, float, float], ...] = (
    ("Text-commentary_R", 5.52, 1.27, 4.78, 0.28),
    ("Text-commentary_L", 0.54, 1.27, 4.78, 0.28),
    ("textMainBullets_R", 5.52, 1.54, 4.78, 5.00),
    ("textMainBullets_L", 0.53, 1.54, 4.78, 5.00),
    ("projTitle", 0.54, 0.48, 9.76, 0.78),
)
TITLE_TEXT = "Entity overview – Project [PROJECT] ([Current])"


def build_demo_template(path: str) -> str:
    from pptx import Presentation
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(SLIDE_INCHES[0]), Inches(SLIDE_INCHES[1])
    layout = prs.slide_layouts[0]
    for index in range(8):
        slide = prs.slides.add_slide(layout)
        for placeholder in list(slide.shapes):
            placeholder._element.getparent().remove(placeholder._element)
        for name, left, top, width, height in (FIRST_PAGE if index in (0, 4) else CONTINUATION):
            box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
            box.name = name
            frame = box.text_frame
            frame.word_wrap = True
            if name == "projTitle":
                run = frame.paragraphs[0].add_run()
                run.text, run.font.size, run.font.bold = TITLE_TEXT, Pt(16), True
            elif name == "coSummaryShape":
                run = frame.paragraphs[0].add_run()
                run.text, run.font.size = TITLE_TEXT, Pt(10)
            elif name.startswith("Text-commentary"):
                run = frame.paragraphs[0].add_run()
                run.text, run.font.size, run.font.bold = "Commentary", Pt(10), True
    prs.core_properties.keywords = DEMO_KEYWORD
    prs.save(path)
    return path


def is_demo_template(path: str) -> bool:
    """Whether a deck template is the stand-in built here (its title box still carries no company styling: one run, 16 pt, the placeholder text)."""
    try:
        from pptx import Presentation
        prs = Presentation(path)
        return prs.core_properties.keywords == DEMO_KEYWORD
    except Exception:
        return False


DEMO_KEYWORD = "fdd-agentic-demo-template"
