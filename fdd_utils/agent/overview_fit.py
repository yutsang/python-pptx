"""agent.overview_fit: the size the executive summary is written to is the size the template's band holds (2026-12-13).

The writer of the summary (overview.write_overview) was always asked for DEFAULT_CHARS = 140 Chinese characters, while the exporter measures the real
band (pptx.gen_summary.summary_length_targets: the width of coSummaryShape, the lines it holds and the space under it up to the table). On the
template of the machine this was written on the band holds 300; a summary written at less than half of what was asked (overview.too_short) is thrown
away for a splice of each account's first sentence, so a band that is big is filled with the shortest text, or with a splice.

This asks the exporter's own measurement, with the same template and the same settings, before the summary is written, and turns it into the `chars`
that write_overview takes. Python measures; the agent writes; the verifier is untouched. Where the band cannot be measured (no template, no shape, a band
that holds less than a line, a measurement that raises) there is no answer and the caller keeps 140.

Units. write_overview's `chars` is in Chinese characters; for English it stands for words at three quarters of it (overview_prompt) and the length kept at
four characters of it (kept_sentences). The exporter's English target is in WORDS, so it is turned back: chars = ceil(words * 4 / 3). Passing the English
target as it is would ask a band that holds 50 words for 38, and passing the measured characters of an English line would ask for six times as many.
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, Optional

REPO_ROOT = Path(__file__).resolve().parents[2]
#: a band that "holds" fewer characters than this is a measurement that went wrong (a box of no width), not a band
MIN_CHARS = 30
_CACHE: Dict[tuple, Optional[Dict[str, Any]]] = {}


def chars_for_words(words: int) -> int:
    """The `chars` of write_overview whose English prompt asks for `words` words (chars * 3 // 4 == words)."""
    return -(-int(words) * 4 // 3)


def band(language: str, template: Optional[Any] = None) -> Optional[Dict[str, Any]]:
    """{"chars", "target", "unit", "lines", "chars_per_line"} for the band of `template` (default: the repo's), or None when it cannot be measured.

    `chars` is what write_overview takes; `target` is the exporter's own number in its own unit ("chars" for Chinese, "words" for English). Kept by
    template, its modification time, the language and the settings it read, because the page asks it on every render of an overview."""
    chinese = str(language or "") in ("Chi", "Chn")
    path = Path(template) if template else REPO_ROOT / "fdd_utils" / "template.pptx"
    try:
        stamp = path.stat().st_mtime_ns
        from ..pptx.payloads import _load_pptx_settings
        settings = _load_pptx_settings()
        summary, packing = dict(settings.get("executive_summary") or {}), dict(settings.get("commentary_packing") or {})
        key = (str(path), stamp, chinese, json.dumps([summary, packing], sort_keys=True, default=str))
    except Exception:                                                        # noqa: BLE001 -- no template, no settings: nothing to measure, the caller keeps 140
        return None
    if key in _CACHE:
        return dict(_CACHE[key]) if _CACHE[key] else None
    answer: Optional[Dict[str, Any]] = None
    try:
        from pptx import Presentation
        from ..pptx.gen_summary import summary_length_targets
        info: Dict[str, Any] = {}
        target_chi, target_eng = summary_length_targets(Presentation(str(path)), chinese, summary, packing, info)
        if info.get("measured"):
            chars = target_chi if chinese else chars_for_words(target_eng)
            if chars >= MIN_CHARS:
                answer = {"chars": int(chars), "target": int(target_chi if chinese else target_eng), "unit": "chars" if chinese else "words",
                          "lines": round(float(info["lines"]), 2), "chars_per_line": round(float(info["chars_per_line"]), 1)}
    except Exception:                                                        # noqa: BLE001 -- the same
        return None             # not kept: a template that is open or being copied (a sharing violation on Windows) may be readable on the next call
    _CACHE[key] = answer
    return dict(answer) if answer else None
