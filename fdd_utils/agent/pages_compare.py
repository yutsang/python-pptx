"""The QoE and NAV pages held against the team's own report (2026-12-15, free: it reads one file and calls nothing).

The report the team wrote is what a finished QoE and NAV page look like, so the check of the pages is the figures that report quotes on them and ours does not,
and the other way round. `fdd_agent.py pages DATABOOK --original REPORT.pptx` prints, for each of the two pages:

  * the slides of the report that are that page (found by their title) and what they say;
  * how many of the figures the report quotes the page quotes as well, which it does not, and which of ours the report does not have;
  * the length of each side in characters.

A figure is an amount (亿元, 百万元, 万元, 千元, 元, or CNY/RMB with million/thousand) or a per cent, compared after unit conversion, with the sign left out, and
equal when they differ by no more than half the last written digit of the coarser of the two (1,156万元 and 1,155.9万元 are the same figure; 1,150万元 is not).
Years, dates and note numbers carry no unit and are not figures here. What this cannot say is whether a sentence is right or says the same thing in other words:
it counts figures, and a figure can be stated in the right place for the wrong thing.

Not found is said with the titles the report's slides do have, so that what it looks for can be corrected from them.
"""
from __future__ import annotations

import os
import re
from typing import Any, Dict, List, Optional, Tuple

KINDS = ("QoE", "NAV")
#: what a slide's title says of the page; a title is a short text of the slide (the shapes of the body are long)
TITLES = {"QoE": re.compile(r"盈利质量|Quality\s+of\s+Earnings|\bQoE\b", re.I), "NAV": re.compile(r"净资产|Net\s+Assets?|\bNAV\b", re.I)}
TITLE_CHARS = 80
#: a title is no sentence: a one-line commentary of fewer than TITLE_CHARS characters that mentions net assets is not the NAV page's title
_SENTENCE_MARKS = re.compile(r"[，,。；;]")
#: a text shorter than this is a label (a heading, a unit, a note number), not commentary
COMMENTARY_CHARS = 14
_SCALES = {"亿元": 1e8, "百万元": 1e6, "万元": 1e4, "千元": 1e3, "元": 1.0}
_ENGLISH = {"billion": 1e9, "bn": 1e9, "million": 1e6, "mn": 1e6, "thousand": 1e3, "k": 1e3, "": 1.0}
_CHINESE_AMOUNT = re.compile(r"(?P<num>\d[\d,]*(?:\.\d+)?)\s*(?P<unit>亿元|百万元|万元|千元|元)")
_ENGLISH_AMOUNT = re.compile(r"(?:CNY|RMB)\s*(?P<num>\d[\d,]*(?:\.\d+)?)\s*(?P<unit>billion|bn|million|mn|thousand|k)?(?![A-Za-z])", re.I)
_PERCENT = re.compile(r"(?P<num>\d[\d,]*(?:\.\d+)?)\s*[%％]")


def figures(text: str) -> List[Dict[str, Any]]:
    """[{kind: "amt" | "pct", value (yuan, or per cent), tolerance (half the last written digit, in the same measure), raw}] in the order written, sign left out."""
    found: List[Dict[str, Any]] = []
    for match in _CHINESE_AMOUNT.finditer(text):
        found.append(_figure("amt", match.group("num"), _SCALES[match.group("unit")], match.group(0).strip()))
    for match in _ENGLISH_AMOUNT.finditer(text):
        found.append(_figure("amt", match.group("num"), _ENGLISH[(match.group("unit") or "").lower()], match.group(0).strip()))
    for match in _PERCENT.finditer(text):
        found.append(_figure("pct", match.group("num"), 1.0, match.group(0).strip()))
    return found


def _figure(kind: str, number: str, scale: float, raw: str) -> Dict[str, Any]:
    digits = len(number.split(".")[1]) if "." in number else 0
    return {"kind": kind, "value": float(number.replace(",", "")) * scale, "tolerance": 0.5 * scale * 10 ** -digits, "raw": raw}


def same(a: Dict[str, Any], b: Dict[str, Any]) -> bool:
    """One figure: the same kind, and no further apart than half the last written digit of the coarser of the two."""
    return a["kind"] == b["kind"] and abs(a["value"] - b["value"]) <= max(a["tolerance"], b["tolerance"]) + 1e-9


def _distinct(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    for item in items:
        if not any(same(item, kept) for kept in out):
            out.append(item)
    return out


def _is_title(text: str) -> bool:
    text = text.strip()
    return 0 < len(text) <= TITLE_CHARS and not _SENTENCE_MARKS.search(text)


def _frames(shapes: Any):
    for shape in shapes:
        if getattr(shape, "shape_type", None) == 6:                      # a group: its members
            yield from _frames(shape.shapes)
        elif getattr(shape, "has_text_frame", False) and shape.has_text_frame and shape.text_frame.text.strip():
            yield shape


def read_pages(path: str) -> Tuple[Dict[str, Dict[str, Any]], List[str]]:
    """({kind: {"slides": [numbers], "text": [paragraphs of commentary]}}, [slide number: its first short text]) of a report. A table is not read: its figures are the
    reader's already. A kind no slide's title names is not in the first."""
    from pptx import Presentation
    pages: Dict[str, Dict[str, Any]] = {}
    titles: List[str] = []
    for number, slide in enumerate(Presentation(path).slides, 1):
        frames = list(_frames(slide.shapes))
        short = [f.text_frame.text.strip().replace("\n", " ") for f in frames if _is_title(f.text_frame.text)]
        titles.append(f"slide {number}: {(short[0] if short else '(no short text)')[:60]}")
        for kind in KINDS:
            heads = [f for f in frames if _is_title(f.text_frame.text) and TITLES[kind].search(f.text_frame.text)]
            if not heads:
                continue
            page = pages.setdefault(kind, {"slides": [], "text": [], "heads": []})
            page["slides"].append(number)
            page["heads"].append(f"{number}: {heads[0].text_frame.text.strip().replace(chr(10), ' ')[:40]}")
            for frame in frames:
                if frame in heads or "summary" in (frame.name or "").lower():
                    continue
                for line in frame.text_frame.text.splitlines():
                    if len(line.strip()) >= COMMENTARY_CHARS:
                        page["text"].append(line.strip())
    return pages, titles


def original_lines(path: str) -> List[str]:
    """What is read of the report, without ours (the dry run): the slides found for each page and the commentary on them."""
    if not os.path.isfile(path):
        return [f"ERROR: the report {path} is not a file"]
    try:
        pages, titles = read_pages(path)
    except Exception as exc:                                                      # noqa: BLE001 -- a report that cannot be read is a line, not a crash
        return [f"ERROR: the report {path} could not be read: {type(exc).__name__}: {str(exc)[:160]}"]
    lines = [f"the report: {path}"]
    for kind in KINDS:
        page = pages.get(kind)
        if not page:
            lines.append(f"{kind}: no slide of the report has a title naming it; its slides' first short texts are:")
            lines.extend(f"  {t}" for t in titles[:60])
            continue
        # the titles are said, because a slide whose title names both pages (the report's "other considerations" slide, say) is read for both, and its figures count on both sides
        lines.append(f"{kind}: slide(s) {', '.join(str(n) for n in page['slides'])} ({'; '.join(page['heads'])}), {len(page['text'])} paragraph(s), {sum(len(t) for t in page['text'])} characters")
        lines.extend(f"  | {t}" for t in page["text"])
    return lines


def compare_lines(path: str, ours: Dict[str, List[str]]) -> List[str]:
    """The pages held against the report: per page, the report's figures ours quotes and those it does not, ours the report does not have, and the two lengths."""
    lines = original_lines(path)
    if not os.path.isfile(path) or (lines and lines[0].startswith("ERROR")):
        return lines
    pages, _titles = read_pages(path)
    total_report = total_hit = 0
    for kind in KINDS:
        page = pages.get(kind)
        if not page:
            continue
        mine = list(ours.get(kind) or [])
        report_figures = _distinct([f for text in page["text"] for f in figures(text)])
        our_figures = _distinct([f for text in mine for f in figures(text)])
        missing = [f for f in report_figures if not any(same(f, o) for o in our_figures)]
        extra = [f for f in our_figures if not any(same(f, r) for r in report_figures)]
        hit = len(report_figures) - len(missing)
        total_report, total_hit = total_report + len(report_figures), total_hit + hit
        lines.append(f"{kind} against the report: ours quotes {hit} of its {len(report_figures)} figure(s); {len(missing)} it quotes and ours does not; {len(extra)} ours quotes and it does not")
        lines.append(f"  length: report {sum(len(t) for t in page['text'])} characters, ours {sum(len(t) for t in mine)} characters in {len(mine)} sentence(s)")
        for f in missing:
            context = next((t for t in page["text"] if any(same(f, g) for g in figures(t))), "")
            lines.append(f"  not in ours: {f['raw']}   (the report: {_around(context, f['raw'])})")
        lines.extend(f"  only in ours: {f['raw']}" for f in extra)
    if total_report:
        lines.append(f"COVERAGE of the report's figures on the two pages: {total_hit} of {total_report} ({100.0 * total_hit / total_report:.0f}%). Counts figures only: "
                     "a figure can be quoted for another thing, and the same point can be made in other words.")
    return lines


def figure_hits(path: str, ours: Dict[str, List[str]]) -> List[Tuple[str, str, bool]]:
    """[(page, the figure as the report writes it, whether ours quotes it)] for each distinct figure of the report's two pages, in the order the report has them. The
    figure's own words are what `compare_lines` prints; this is the same count as a list, so several runs of the pages can be added up (`pages DATABOOK --runs N`)."""
    pages, _titles = read_pages(path)
    out: List[Tuple[str, str, bool]] = []
    for kind in KINDS:
        page = pages.get(kind)
        if not page:
            continue
        mine = _distinct([f for text in ours.get(kind) or [] for f in figures(text)])
        for f in _distinct([f for text in page["text"] for f in figures(text)]):
            out.append((kind, f["raw"], any(same(f, o) for o in mine)))
    return out


def _around(text: str, raw: str, width: int = 36) -> str:
    at = text.find(raw)
    if at < 0:
        return text[:2 * width]
    return text[max(at - width, 0):at + len(raw) + width].replace("\n", " ")
