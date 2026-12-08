"""Playbooks: how to read a kind of tab, written by a person, loaded when the agent needs one (PLAN_harness.md, 2026-12-08).

Hermes Agent keeps its know-how as skills that are listed by name and read in full only when they apply. This is the same, smaller: a file of
fdd_utils/agent/playbooks/<name>.playbook holds a header (a description, the mapping keys it applies to, words that mark a tab of that kind) and, after
a line of three dashes, a few lines of reading practice. (Not .md: the repository is public and ignores every .md but README.md, so a
playbook with that extension would never reach the machine that runs it. A playbook holds no client data and no figure.) The prompt lists the names; the body comes into a prompt when the account in focus
matches, or when the agent asks for it (`playbook`). A playbook says where to look and what not to conclude. It never states a figure, and a
person writes it: the agent does not write one for itself (a playbook that was wrong would be read as a rule on every later book).

    # receivables
    description: one line, what it is for
    keys: AR | Notes Receivable
    words: 应收账款 | receivable
    ---
    - the practice, one line each
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

DIR = Path(__file__).with_name("playbooks")
MAX_AUTO = 2                 # playbooks that come into a prompt by themselves for one account
MAX_BODY = 1800


@dataclass(frozen=True)
class Playbook:
    name: str
    description: str
    keys: Tuple[str, ...]
    words: Tuple[str, ...]
    body: str


def _split(value: str) -> Tuple[str, ...]:
    return tuple(x.strip() for x in value.split("|") if x.strip())


def _parse(name: str, text: str) -> Optional[Playbook]:
    head, sep, body = text.partition("\n---")
    if not sep or not body.strip():
        return None
    fields: Dict[str, str] = {}
    for line in head.splitlines():
        if line.startswith("#"):
            continue
        key, colon, value = line.partition(":")
        if colon:
            fields[key.strip().lower()] = value.strip()
    return Playbook(name=name, description=fields.get("description", ""), keys=_split(fields.get("keys", "")),
                    words=_split(fields.get("words", "")), body=body.lstrip("-").strip()[:MAX_BODY])


@lru_cache(maxsize=1)
def load() -> Dict[str, Playbook]:
    found: Dict[str, Playbook] = {}
    if DIR.is_dir():
        for path in sorted(DIR.glob("*.playbook")):
            try:
                book = _parse(path.stem, path.read_text(encoding="utf-8"))
            except OSError:
                book = None
            if book is not None:
                found[book.name] = book
    return found


def names() -> List[str]:
    return list(load())


def get(name: Any) -> Optional[Playbook]:
    want = re.sub(r"[\s_]+", "-", str(name or "").strip().lower())
    books = load()
    return books.get(want) or next((b for n, b in books.items() if want and want in n), None)


def index() -> str:
    """One line per playbook, for the prompt: the name the agent asks for and what it is for."""
    return "\n".join(f"  - {b.name}: {b.description}" for b in load().values())


def render(book: Playbook) -> str:
    return f"PLAYBOOK {book.name} (how to read this kind of tab; practice, not figures):\n{book.body}"


def for_account(*labels: Any) -> List[Playbook]:
    """The playbooks whose mapping key equals, or whose words appear in, any of the labels (an account key, a tab name, a Financials line)."""
    texts = [str(x or "").strip() for x in labels if str(x or "").strip()]
    if not texts:
        return []
    lowered = [t.casefold() for t in texts]
    hits: List[Tuple[int, Playbook]] = []
    for book in load().values():
        score = 0
        for key in book.keys:
            if any(key.casefold() == t for t in lowered):
                score += 3
        for word in book.words:
            if any(word.casefold() in t for t in lowered):
                score += 1
        if score:
            hits.append((score, book))
    hits.sort(key=lambda h: -h[0])
    return [b for _, b in hits[:MAX_AUTO]]
