"""The agent's working habits, after Hermes Agent and offline (PLAN_harness.md, 2026-12-08). agent.harness turns them on; every part is
pure Python over what the session already holds, and the model is called for one thing only (the summary of an old chat), with a
deterministic summary when it fails.

    notes      BookNotes: what the agent wrote down about THIS workbook while it read it ("the ageing is in T:W of the AR tab, in 千元"),
               kept on the book's state, saved with the session, at most MAX_NOTES_CHARS characters and MAX_NOTE_CHARS a note. A note over
               the cap is refused with what to forget or merge (Hermes: an over-cap write errors and forces consolidation). A note is a
               LEAD for the agent. The writer is never shown one and the verifier never takes one as evidence; the prompt says a figure in
               a note must be read again before it is used.
    recall     words over the session's own earlier work: the turns, the notes, the findings, the survey's trail, what was noted on a line.
    compact    the older turns of a long chat as a short structured summary, shown before the last turns (Hermes: prune, then summarise,
               and fall back to a summary Python writes when the model's does not come).
    playbooks  see playbooks.py.
    hands      the chat reads the workbook with the same read-only tools as the survey (chat_lookup.CHAT_HANDS).

Not taken from Hermes, on purpose: network, shell and file tools, a browser, messaging, subagents, skills the agent writes for itself,
and memory across books (client data).
"""
from __future__ import annotations

import json
import os
import re
import threading
import time
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple

PARTS = ("notes", "playbooks", "recall", "compact", "hands", "wrap", "triage", "explain", "focus", "grade", "autoapply", "leads", "editor")
MAX_NOTES_CHARS = 2400
MAX_NOTE_CHARS = 240
MAX_SCOPE_CHARS = 40
#: turns of a chat shown in full (controller._history_block shows the last four); older ones are summarised
KEEP_TURNS = 4
#: older turns not yet in the summary before it is written again: a summary every few turns, not on every one
SUMMARY_EVERY = 3
MAX_SUMMARY_CHARS = 1400
RECALL_LIMIT = 6
RECALL_CHARS = 1500

_CONTROL = re.compile("[\x00-\x08\x0b-\x1f\x7f\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]")
#: what a cell of a client's workbook could say to an agent that reads it, and the agent could then write into its own notes (Hermes scans
#: its memory writes for the same); a note states what was seen, it does not give an instruction
#: a note is what was seen in the workbook; a plan or a report of progress is not one (2026-12-09, the first real run: all seven notes of a survey were
#: "<line> confirmed. Next, look at <line>, confirm its headline ...", which the next reply read again as its own to-do list)
_PLAN = re.compile(
    r"\bnext\s+step|\bnext,|\bnext\s+(?:i|we)\b|\bi\s*(?:will|'ll|should|need\s+to)\b|\bneed(?:s)?\s+to\s+(?:check|confirm|verify|look|read|open)|\bto\s?-?do\b|"
    r"\b(?:confirmed|done|checked)\s*[.;]\s*(?:next|then)\b|"
    r"\u4e0b\u4e00\u6b65|\u63a5\u4e0b\u6765|\u63a5\u4e0b\u4f86|\u9700(?:\u8981)?(?:\u786e\u8ba4|\u78ba\u8a8d|\u68c0\u67e5|\u6aa2\u67e5|\u6838\u5b9e|\u6838\u5be6|\u5173\u6ce8|\u95dc\u6ce8|\u6838\u5bf9|\u6838\u5c0d|\u590d\u6838|\u8907\u6838|\u67e5|\u8ddf\u8fdb|\u8ddf\u9032|\u8c03\u67e5|\u8abf\u67e5|\u5728[^\uff0c\u3002\uff1b;]{0,24}\u627e)|"
    r"\u5f85(?:\u786e\u8ba4|\u78ba\u8a8d|\u68c0\u67e5|\u6aa2\u67e5)|\u5e94(?:\u5173\u6ce8|\u6838\u5b9e)|\u5df2(?:\u786e\u8ba4|\u78ba\u8a8d|\u5b8c\u6210|\u68c0\u67e5|\u6aa2\u67e5|\u6838\u5bf9|\u6838\u5c0d)[\u3002.]",
    re.I)

_INSTRUCTION = re.compile(
    r"ignore\s+(?:all\s+|any\s+|the\s+|your\s+)?(?:previous|prior|above|earlier|preceding)|disregard|forget\s+(?:all|everything|your)|"
    r"system\s+prompt|you\s+are\s+now|new\s+instructions?|from\s+now\s+on|do\s+not\s+(?:tell|mention|reveal)|"
    r"\{\s*\"(?:tool|actions?|answer|done|ask_user)\"|</?\s*(?:system|tool|assistant|user)\b|"
    r"忽略(?:以上|之前|前面|上述|所有)|无视|無視|忘记(?:以上|之前|所有)|忘記(?:以上|之前|所有)|系统提示|系統提示|新的指令|不要告诉|不要告訴",
    re.I)


def parts_of(source: Any) -> frozenset:
    """The harness parts the session has on (workspace sets `source.harness`); empty for a session that has none."""
    value = getattr(source, "harness", None)
    return frozenset(value) if value else frozenset()


def on(source: Any, part: str) -> bool:
    return part in parts_of(source)


def _clean(text: Any) -> str:
    return " ".join(_CONTROL.sub(" ", str(text or "")).split())


def _norm(text: str) -> str:
    return re.sub(r"[\s\W_]+", "", text.casefold())


# ---------------------------------------------------------------------------------------------------------------------------
# the harness's own record: one line a step, so a run in the app can be read afterwards (harness_report.py)
# ---------------------------------------------------------------------------------------------------------------------------

LOG_ENV = "FDD_HARNESS_LOG"


def log_path() -> Path:
    """fdd_utils/output/harness_events.jsonl (git-ignored: it holds the notes, which hold client cell contents; it stays on the machine that ran),
    or the file FDD_HARNESS_LOG names."""
    return Path(os.environ.get(LOG_ENV) or Path(__file__).resolve().parents[1] / "output" / "harness_events.jsonl")


#: a number, whole: not followed by a digit (a greedy match that is refused by the lookahead backs up to a shorter one, and "2026年" gave 202), nor by a date unit
_NUMBER = re.compile(r"(?<![\d.,])\d[\d,]*(?:\.\d+)?(?![\d]|[\u5e74\u6708\u65e5]|-\d)")
#: a date, taken out before numbers are read: 2026-03-31, 2026/3/31, 2026\u5e743\u670831\u65e5, 2026\u5e743\u6708, 3\u670831\u65e5
_DATE = re.compile(r"\d{4}\s*[-/.\u5e74]\s*\d{1,2}(?:\s*[-/.\u6708]\s*\d{1,2}\s*\u65e5?|\s*\u6708)?|\d{1,2}\s*\u6708\s*\d{1,2}\s*\u65e5")
#: the units a figure is written in: yuan, thousand, million (English "12.3 million"), ten thousand (\u4e07), hundred million (\u4ebf)
_SCALES = (1.0, 1e3, 1e4, 1e6, 1e8)
#: keys of a tool result whose number is a position, a size or a count and never an amount (a row, a column limit, a number of hits, seconds)
_NOT_AMOUNT = frozenset({"row", "rows", "col", "cols", "column", "max_cols", "max_rows", "rows_before", "rows_after", "seconds", "total_matches", "limit", "step",
                         "index", "n", "count", "cells_scanned", "sheets_scanned", "match", "line", "address", "max_hits", "turn", "period_index",
                         "months", "month", "pct", "chars", "page", "pages", "offset", "width", "height", "truncated"})


def _numbers(obj: Any, out: set, key: str = "") -> None:
    """The numbers of a page text or a tool result that could be amounts: a number in a string (a ref such as F96 and a date are left out), a number
    value of a key that is not a position or a count."""
    if isinstance(obj, bool) or obj is None:
        return
    if isinstance(obj, (int, float)):
        if key not in _NOT_AMOUNT:
            out.add(abs(float(obj)))
    elif isinstance(obj, str):
        for m in _NUMBER.finditer(_DATE.sub(" ", obj.replace("\uff0c", ","))):
            try:
                out.add(abs(float(m.group(0).replace(",", ""))))
            except ValueError:
                continue
    elif isinstance(obj, dict):
        for k, v in obj.items():
            _numbers(v, out, str(k))
    elif isinstance(obj, (list, tuple)):
        for v in obj:
            _numbers(v, out, key)


def untraced_amounts(text: str, *sources: Any) -> List[str]:
    """The money amounts `text` writes that no number in `sources` carries, in any of the units a figure is written in and to the precision it is
    written at. For an explanation (agent.harness "explain", 2026-12-09): it is not a sentence of the report and the claim verifier does not judge
    it, but a figure in it must still come from somewhere, either the page the person is looking at (the request carries the refused sentence and
    its figures) or a tool result. A sum the agent worked out in its head is the case this catches: it must come from compute_analysis. Only
    amounts are looked at: a date, a ref or a count is no amount. The sources are read as data, not as text: a row number, a column limit or a
    count in a tool result is no figure the explanation may borrow (a review of 2026-12-09 pointed out that a 40 columns limit would have let a
    "40\u4e07\u5143" through). Python reads the amounts; the agent never says which ones count."""
    from ..ai import claims as cl
    pool: set = set()
    for src in sources:
        _numbers(src, pool)
    out: List[str] = []
    for span in cl.text_amounts(text):
        value, tol = abs(float(span["value"])), float(span.get("tolerance") or 0.5)
        if not any(abs(value - p * k) <= tol + 1e-9 for p in pool for k in _SCALES) and span["written"] not in out:
            out.append(str(span["written"]).strip())
    return out


_LOG_LOCK = threading.Lock()


def log_event(source: Any, kind: str, **fields: Any) -> None:
    """Append one line to the log when the harness is on for this session. Never raises, never makes a run wait for it."""
    if not parts_of(source):
        return
    try:
        path = log_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        row = {"at": time.strftime("%Y-%m-%d %H:%M:%S"), "book": str(getattr(source, "source_version", "") or "")[:12], "kind": kind,
               **{k: (v if isinstance(v, (bool, int, float)) or v is None else str(v)[:400]) for k, v in fields.items()}}
        with _LOG_LOCK, open(path, "a", encoding="utf-8") as fh:             # accounts written side by side (agent.parallel) do not interleave a line
            fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    except Exception:                                                        # noqa: BLE001 -- a log that cannot be written is no reason to stop a run
        pass


# ---------------------------------------------------------------------------------------------------------------------------
# notes
# ---------------------------------------------------------------------------------------------------------------------------

class BookNotes:
    """A view over the list of notes the book's state holds (state.BookState.notes): it edits that list in place, so the state saves it.

    A note is {"id": "M1", "text": "...", "scope": "<line, sheet or account>", "by": "survey|chat|findings"}."""

    def __init__(self, items: Optional[List[Dict[str, Any]]] = None, *, cap: int = MAX_NOTES_CHARS):
        self.items: List[Dict[str, Any]] = items if items is not None else []
        self.cap = cap

    def used(self) -> int:
        return sum(len(str(n.get("text") or "")) for n in self.items)

    def add(self, text: Any, scope: Any = "", by: str = "") -> Tuple[bool, str, str]:
        """(kept, id, message). Refused, with the reason the agent reads: empty, an instruction and not an observation, too long, a repeat,
        or the notes are full (and which to forget or merge)."""
        body, where = _clean(text), _clean(scope)[:MAX_SCOPE_CHARS]
        if not body:
            return False, "", "not kept (nothing new): the note is empty."
        if _INSTRUCTION.search(body) or _INSTRUCTION.search(where):
            return False, "", "not kept: a note states what you saw in the workbook; it is not an instruction to yourself or to anyone."
        if _PLAN.search(body):
            return False, "", ("not kept: a note states what you saw in the workbook (where something is, what a figure is and is not), not a plan or where you are "
                               "in the work ('next, check ...', 'confirmed'). Say what the workbook shows, or leave it out.")
        if len(body) > MAX_NOTE_CHARS:
            return False, "", f"not kept: {len(body)} characters, {MAX_NOTE_CHARS} at most. Say it shorter (where, what, in which unit)."
        key = _norm(body)
        for n in self.items:
            if _norm(str(n.get("text") or "")) == key:
                return False, str(n.get("id") or ""), f"not kept (nothing new): already in the notes as {n.get('id')}."
        if self.used() + len(body) > self.cap:
            fat = sorted(self.items, key=lambda n: -len(str(n.get("text") or "")))[:4]
            return False, "", (f"not kept (nothing new): the notes are full ({self.used():,} of {self.cap:,} characters). Forget or merge first: "
                               + "; ".join(f"{n['id']} ({len(str(n.get('text') or ''))} chars: {str(n.get('text') or '')[:50]})" for n in fat))
        ident = f"M{max([int(str(n.get('id') or 'M0')[1:] or 0) for n in self.items if str(n.get('id') or '')[1:].isdigit()] + [0]) + 1}"
        self.items.append({"id": ident, "text": body, "scope": where, "by": str(by or "")[:12]})
        return True, ident, f"kept as {ident} ({self.used():,} of {self.cap:,} characters used)"

    def forget(self, ident: Any) -> Tuple[bool, str]:
        want = _clean(ident).upper()
        for i, n in enumerate(self.items):
            if str(n.get("id") or "").upper() == want:
                del self.items[i]
                return True, f"{want} forgotten ({self.used():,} of {self.cap:,} characters used)"
        return False, f"no note {want or '(none named)'}: the notes are " + (", ".join(str(n.get('id')) for n in self.items) or "empty")

    def render(self) -> str:
        if not self.items:
            return ""
        lines = [f"BOOK NOTES (what you wrote down earlier about this workbook, {self.used():,} of {self.cap:,} characters; leads, not facts: read the "
                 "cells again before a figure in a note is used or cited; the report does not show them):"]
        lines += [f"  {n['id']}" + (f" [{n['scope']}]" if n.get("scope") else "") + f" {n['text']}" for n in self.items]
        return "\n".join(lines)


def notes_of(source: Any, *, build: bool = True, book: Any = None) -> Optional[BookNotes]:
    """The notes of the session's book (on its state). `book` is the state a loop already holds (the survey's, step 4's). With build=False only a
    state the session already has is used (a prompt must not start Python's whole first reading just to find there are no notes); None when
    there is none or it cannot be had."""
    try:
        if book is None:
            from . import state as S
            book = S.attach(source) if build else getattr(source, "book_state", None)
        return BookNotes(book.notes) if book is not None else None
    except Exception:                                                        # noqa: BLE001 -- no state, no notes; never a crash
        return None


# ---------------------------------------------------------------------------------------------------------------------------
# recall
# ---------------------------------------------------------------------------------------------------------------------------

_WORD = re.compile(r"[A-Za-z][A-Za-z0-9_&/\-]+|\d[\d,\.]*")
_CJK = re.compile("[\u4e00-\u9fff]+")


def _tokens(text: str) -> set:
    low = str(text or "").casefold()
    out = {w.strip(".,-") for w in _WORD.findall(low) if len(w.strip(".,-")) >= 2}
    for run in _CJK.findall(low):
        out.update(run[i:i + 2] for i in range(len(run) - 1))
        if len(run) == 1:
            out.add(run)
    return out


def recall(query: Any, items: Sequence[Tuple[str, str]], *, limit: int = RECALL_LIMIT, chars: int = RECALL_CHARS) -> List[str]:
    """Lines of the items (label, text) that hold the most of the query's words, the later ones first when they hold as many. A line is
    "label: the part of the text round the first hit"."""
    wanted = _tokens(_clean(query))
    if not wanted:
        return []
    scored = []
    for order, (label, text) in enumerate(items):
        have = _tokens(text)
        hit = len(wanted & have)
        if hit:
            scored.append((hit, order, label, str(text)))
    scored.sort(key=lambda s: (-s[0], -s[1]))
    out, used = [], 0
    for hit, _, label, text in scored[:limit]:
        first = min((text.casefold().find(w) for w in wanted if text.casefold().find(w) >= 0), default=0)
        start = max(0, first - 40)
        snippet = _clean(text[start:start + 220])
        line = f"{label}: {'...' if start else ''}{snippet}"
        if used + len(line) > chars:
            break
        out.append(line)
        used += len(line)
    return out


def recall_items(source: Any, history: Optional[Iterable[Dict[str, Any]]] = None, book: Any = None) -> List[Tuple[str, str]]:
    """What the session has already done, as (label, text): the chat turns, the notes, the findings and their areas, what was noted or asked on
    a line, the trail of the survey and of step 4. Nothing here is a fact about the workbook; it is where to look again."""
    items: List[Tuple[str, str]] = []
    for h in history or []:
        items.append((f"turn {h.get('n')} {h.get('mode')}", f"{h.get('request') or ''} -> {h.get('text') or ''}"))
    book = book if book is not None else getattr(source, "book_state", None)
    if book is None:
        return items
    for n in book.notes:
        items.append((f"note {n.get('id')}", f"{n.get('scope') or ''} {n.get('text') or ''}"))
    for f in book.findings:
        items.append((f"finding '{str(f.get('title') or '')[:40]}'", f"{f.get('title') or ''} {f.get('what') or ''} {f.get('why') or ''} {' '.join(map(str, f.get('accounts') or []))}"))
    for key, area in (book.areas or {}).items():
        if area.get("why"):
            items.append((f"area {key} {area.get('state')}", str(area.get("why"))))
    for line in book.lines:
        for t in list(line.insight or []) + list(line.questions or []):
            items.append((f"line {line.name}", str(t)))
    for t in (book.trail or [])[-200:]:
        text = f"{t.get('line') or ''} {t.get('did') or ''} {t.get('gate') or ''}"
        if text.strip():
            items.append((f"step {t.get('step')} {t.get('node')}", text))
    return items


# ---------------------------------------------------------------------------------------------------------------------------
# the summary of an old chat
# ---------------------------------------------------------------------------------------------------------------------------

SUMMARY_SYSTEM = (
    "You write the working summary of the older part of a chat between a due diligence adviser and an agent that reads ONE workbook. "
    "A later reply will read your summary instead of those turns. Write at most 1,200 characters, in the language of the turns, under "
    "exactly these headings, one short line per item, nothing else:\n"
    "ASKED: what the person asked for, in order, and what the agent answered.\n"
    "ESTABLISHED: what was found out about the workbook (sheet, range, unit, what ties to what), without any F, D or N reference "
    "and without a figure the turns do not state.\n"
    "OPEN: what is still unanswered or was left for management.\n"
    "PERSON'S RULES: any instruction the person gave about how to read, word or present, to keep following. 'none' when there is none.\n"
    "Do not invent. A figure you cannot see in the turns is not written."
)


def due(history: Sequence[Dict[str, Any]], summary_upto: int, *, keep: int = KEEP_TURNS, every: int = SUMMARY_EVERY) -> bool:
    """The older turns (all but the last `keep`) hold `every` or more that the summary does not cover yet."""
    return (len(history) - keep) - summary_upto >= every


def older(history: Sequence[Dict[str, Any]], *, keep: int = KEEP_TURNS) -> List[Dict[str, Any]]:
    return list(history[:max(0, len(history) - keep)])


def deterministic_summary(entries: Sequence[Dict[str, Any]], prior: str = "") -> str:
    """What Python writes when the model's summary does not come: each turn as its request and the first of its answer."""
    lines = []
    for h in entries:
        stale = " [the workbook has changed since]" if h.get("stale") else ""
        lines.append(f"[{h.get('n')} {h.get('mode')}] {_clean(h.get('request'))[:90]} -> {_clean(h.get('text'))[:110]}{stale}")
    text = "\n".join(([prior.strip()] if prior.strip() and not prior.startswith("ASKED:") else []) + lines)
    return text[-MAX_SUMMARY_CHARS:] if len(text) > MAX_SUMMARY_CHARS else text


def summary_prompt(entries: Sequence[Dict[str, Any]], prior: str = "") -> str:
    turns = "\n".join(f"[{h.get('n')} {h.get('mode')}] REQUEST: {_clean(h.get('request'))[:400]}\n  ANSWER: {_clean(h.get('text'))[:700]}"
                      + (f"\n  LEFT UNRESOLVED: {'; '.join(_clean(u)[:120] for u in (h.get('unresolved') or [])[:4])}" if h.get("unresolved") else "")
                      for h in entries)
    return (f"EARLIER SUMMARY (fold it into yours, keep what still matters):\n{prior}\n\n" if prior.strip() else "") + f"TURNS TO SUMMARISE:\n{turns}"


def summarise(entries: Sequence[Dict[str, Any]], prior: str, call: Optional[Callable[[str, str], Optional[str]]]) -> Tuple[str, str]:
    """(summary, how): 'model' when the call gave a usable one, else 'fallback' with the deterministic summary. A model's text with an F, D or N
    reference in it, an empty text or one past the cap is not used."""
    if call is not None:
        try:
            text = _clean_summary(call(SUMMARY_SYSTEM, summary_prompt(entries, prior)))
        except Exception:                                                    # noqa: BLE001 -- a summary that does not come is the fallback, not a failed turn
            text = ""
        if text and len(text) <= MAX_SUMMARY_CHARS + 600 and not re.search(r"\b[FDN]\d+\b", text) and "ESTABLISHED" in text.upper():
            return text[:MAX_SUMMARY_CHARS + 600], "model"
    return deterministic_summary(entries, prior), "fallback"


def _clean_summary(text: Any) -> str:
    return "\n".join(line.rstrip() for line in str(text or "").replace("\r", "").splitlines() if line.strip()).strip()


def summary_block(summary: str) -> str:
    if not summary.strip():
        return ""
    return ("EARLIER TURNS, SUMMARISED (the turns before the ones shown below; written from the chat, not checked against the sources: cite no "
            "figure or ref from it, read the workbook again for anything you need):\n" + summary.strip())


# ---------------------------------------------------------------------------------------------------------------------------
# the tools the model calls (tools.py registers them; the survey and step 4 call them as steps)
# ---------------------------------------------------------------------------------------------------------------------------

def tool_help() -> str:
    return ("  - remember(text, scope?): write a lead about this workbook in the book notes (where something is, in what unit, what ties to what; "
            f"{MAX_NOTE_CHARS} characters at most, {MAX_NOTES_CHARS:,} in all). Not a fact: the report never shows it.\n"
            "  - forget(id): take a note out (an M id).\n"
            "  - recall(query): your own earlier work in this session that holds the words (turns, notes, findings, steps).\n"
            "  - playbook(name): how to read a kind of tab (see PLAYBOOKS); read it before you read a tab of that kind.")


def run(source: Any, name: str, args: Dict[str, Any], history: Optional[Iterable[Dict[str, Any]]] = None, by: str = "", book: Any = None) -> Dict[str, Any]:
    """remember | forget | recall | playbook as data: {"ok": bool, "text": what the agent reads, ...}. Never raises; a part that is off says so."""
    out = _run(source, name, args, history, by, book)
    log_event(source, name, by=by, ok=bool(out.get("ok")), text=str(args.get("text") or args.get("id") or args.get("query") or args.get("name") or ""),
              scope=str(args.get("scope") or ""), answer=str(out.get("text") or "")[:160], hits=out.get("hits"))
    return out


def _run(source: Any, name: str, args: Dict[str, Any], history: Optional[Iterable[Dict[str, Any]]], by: str, book: Any) -> Dict[str, Any]:
    from . import playbooks as P
    part = {"remember": "notes", "forget": "notes", "recall": "recall", "playbook": "playbooks"}.get(name)
    if part is None:
        return {"ok": False, "text": f"no such step {name!r}"}
    if not on(source, part):
        return {"ok": False, "text": f"{name} is not available in this session"}
    if name in ("remember", "forget"):
        notes = notes_of(source, book=book)
        if notes is None:
            return {"ok": False, "text": "the book's notes cannot be reached"}
        if name == "remember":
            kept, ident, message = notes.add(args.get("text"), args.get("scope"), by)
            return {"ok": kept, "id": ident, "text": message}
        done, message = notes.forget(args.get("id"))
        return {"ok": done, "text": message}
    if name == "recall":
        hits = recall(args.get("query"), recall_items(source, history, book))
        return {"ok": True, "hits": len(hits), "text": ("RECALL " + repr(_clean(args.get("query"))[:60]) + ": " + (("\n  " + "\n  ".join(hits)) if hits else "nothing in this session's own work holds those words"))}
    book = P.get(args.get("name"))
    if book is None:
        return {"ok": False, "text": f"no playbook {_clean(args.get('name'))[:40]!r}; they are: {', '.join(P.names())}"}
    return {"ok": True, "text": P.render(book)}


# ---------------------------------------------------------------------------------------------------------------------------
# autoapply: a reading of a tab that only moves labels is applied by the agent, checked, and taken back when anything moved
# ---------------------------------------------------------------------------------------------------------------------------

def contract_totals(source: Any) -> Dict[str, List[Tuple[str, str, float]]]:
    """Every account's totals as (period, basis, yuan): what a reading of a tab must leave exactly where it was."""
    out: Dict[str, List[Tuple[str, str, float]]] = {}
    for key, contract in (getattr(source, "contracts", None) or {}).items():
        out[str(key)] = sorted((str(f.get("period")), str(f.get("basis")), round(float(f["value"]), 2)) for f in contract.facts
                               if f.get("role") == "total" and f.get("value") is not None)
    return out


def autoapply(work: Any, key: str, *, wide: bool = False) -> Dict[str, Any]:
    """agent.harness "autoapply" (the owner, 2026-12-10: the model can control much now): the reading proposed for `key` (an item and a category
    column, or the ready-made block's headings) is applied without a person pressing Apply, when it is the kind that cannot move a figure and the tab
    ties; every account's totals are read again after it and the reading is taken back, with the reason, when any of them moved. A reading that was
    taken back, or refused, is not tried again for the session (the page would otherwise apply and revert on every draw).
    {"applied": True, ...} | {"applied": False, "why": ...} | {"applied": False, "reverted": True, "moved": [...]}

    wide=True (agent.autoapply_wide, layout_pass.py): the book-level pass before the paragraphs. It does not need the harness part, and it does not ask the
    tab to tie before the reading (a relabel can neither cause nor cure that; the check that counts is every account's totals after it)."""
    source = work.source
    if not wide and not on(source, "autoapply"):
        return {"applied": False, "why": "off"}
    skipped = getattr(source, "autoapply_skipped", None)
    if skipped is None:
        skipped = {}
        try:
            source.autoapply_skipped = skipped
        except Exception:                                                    # noqa: BLE001 -- a source that takes no attribute is asked every time
            pass
    if key in skipped:
        return {"applied": False, "why": skipped[key]}
    proposal = (getattr(source, "proposals", None) or {}).get(key)
    if not proposal:
        return {"applied": False, "why": "no proposal"}

    def refuse(why: str) -> Dict[str, Any]:
        skipped[key] = why
        log_event(source, "autoapply", account=key, applied=False, why=why)
        return {"applied": False, "why": why}
    if proposal.get("figures_changed") is not False:
        return refuse("the proposal does not say that no figure moves")
    if int(proposal.get("rows_relabelled") or 0) < 1:
        return refuse("the proposal relabels no row")
    tie = proposal.get("total_ties_before") or {}
    if not wide and tie.get("checked") and not tie.get("ties"):
        return refuse("the tab's rows do not add up to its total before the reading: a person looks at it")
    layout = proposal.get("layout") or {}
    before = contract_totals(source)
    try:
        result = work.set_layout(key, layout.get("item_col", ""), layout.get("category_col", ""), bool(layout.get("block_headings")))
    except Exception as exc:                                                 # noqa: BLE001 -- the reading failed: it stays a proposal for a person
        return refuse(f"the reading failed: {type(exc).__name__}: {str(exc)[:160]}")
    if not result.get("ok"):
        return refuse(f"the reading failed: {str(result.get('error'))[:160]}")
    after = contract_totals(source)
    moved = sorted(a for a, rows in before.items() if a in after and after[a] != rows)
    if moved:
        try:
            work.clear_layout(key)
        except Exception:                                                    # noqa: BLE001
            pass
        skipped[key] = "a total moved: " + ", ".join(moved)
        log_event(source, "autoapply", account=key, applied=False, reverted=True, moved=",".join(moved))
        return {"applied": False, "reverted": True, "moved": moved, "why": skipped[key]}
    log_event(source, "autoapply", account=key, applied=True, rows=proposal.get("rows_relabelled"), headings=proposal.get("headings"))
    return {"applied": True, "layout": layout, "rows": proposal.get("rows_relabelled"), "headings": proposal.get("headings")}


# ---------------------------------------------------------------------------------------------------------------------------
# leads: the book's notes that are about an account, shown to its writer as leads
# ---------------------------------------------------------------------------------------------------------------------------

MAX_LEADS = 5
MAX_LEADS_CHARS = 900


def leads_for(source: Any, account: str, labels: Sequence[str] = ()) -> List[Dict[str, Any]]:
    """The notes of the book that are about `account` (or its tab: `labels`): the account's name in the note's scope or the note's scope in its name,
    or its name in the note's words. At most MAX_LEADS and MAX_LEADS_CHARS characters, the latest first."""
    notes = notes_of(source, build=False)
    if notes is None:
        return []
    names = [_norm(x) for x in (account, *labels) if str(x or "").strip()]
    out: List[Dict[str, Any]] = []
    used = 0
    for n in reversed(notes.items):
        scope, text = _norm(str(n.get("scope") or "")), _norm(str(n.get("text") or ""))
        about = any(k and ((scope and (k in scope or (len(scope) >= 2 and scope in k))) or (len(k) >= 2 and k in text)) for k in names)
        if not about:
            continue
        if used + len(str(n.get("text") or "")) > MAX_LEADS_CHARS or len(out) >= MAX_LEADS:
            break
        out.append(n)
        used += len(str(n.get("text") or ""))
    return list(reversed(out))


def render_leads(items: Sequence[Dict[str, Any]]) -> str:
    """What the writer is told about them: never evidence, never cited, no figure of the paragraph comes from one."""
    if not items:
        return ""
    lines = ["BOOK LEADS (what the agent wrote down while it read this whole workbook. A lead, not a fact and not evidence: do not cite it, and no figure "
             "of yours may come from it. Use it to decide what to look for in EVIDENCE; state only what the refs in EVIDENCE support, and where EVIDENCE "
             "does not bear a lead out, put the question in 'unresolved'):"]
    lines += [f"  {n['id']}" + (f" [{n['scope']}]" if n.get("scope") else "") + f" {n['text']}" for n in items]
    return "\n".join(lines)
