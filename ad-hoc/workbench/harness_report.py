"""What the agent harness did in a run, read from its own log. Free: no model call, no workbook.

    python ad-hoc/workbench/harness_report.py                    # fdd_utils/output/harness_events.jsonl, the last book in it
    python ad-hoc/workbench/harness_report.py --file <path> [--book <id>] [--all]

The log (agent.harness on) has one line per step of the harness: a note written or refused, a note taken out, a recall, a playbook read, a
summary of an old chat, a read of the workbook in the chat. It holds the notes, which hold cell contents of the client's book: it is
git-ignored and the report's output stays in the chat it is pasted into.

It prints counts, why notes were refused, whether the summary came from the model, and the notes as they stand at the end (a note written and
not taken out), each marked when it holds a figure (a note is a lead, and a figure in one must be read again before it is used).
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Any, Dict, List

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))


def read(path: Path) -> List[Dict[str, Any]]:
    rows = []
    for line in path.read_text(encoding="utf-8").splitlines():
        try:
            rows.append(json.loads(line))
        except ValueError:
            continue
    return rows


def refusal(answer: str) -> str:
    for key, words in (("an instruction", "not an instruction"), ("full", "full"), ("too long", "at most"), ("a repeat", "already in the notes"),
                       ("empty", "empty")):
        if words in answer:
            return key
    return "other"


def notes_at_the_end(rows: List[Dict[str, Any]]) -> List[Dict[str, str]]:
    """The notes as the log leaves them: a remember that was kept adds one (its id is in the answer: 'kept as M3'), a forget that worked removes it."""
    notes: Dict[str, Dict[str, str]] = {}
    for r in rows:
        if r.get("kind") == "remember" and r.get("ok"):
            m = re.search(r"kept as (M\d+)", str(r.get("answer") or ""))
            if m:
                notes[m.group(1)] = {"id": m.group(1), "scope": str(r.get("scope") or ""), "text": str(r.get("text") or ""), "by": str(r.get("by") or "")}
        elif r.get("kind") == "forget" and r.get("ok"):
            notes.pop(str(r.get("text") or "").upper(), None)
    return list(notes.values())


def summarise(rows: List[Dict[str, Any]]) -> str:
    if not rows:
        return "no harness events in the log (is agent.harness on, and was it run after the switch?)"
    kinds: Counter = Counter(r.get("kind") for r in rows)
    out = [f"HARNESS EVENTS: {len(rows)} lines, {rows[0].get('at')} to {rows[-1].get('at')}, book {rows[-1].get('book')}"]
    who = Counter(r.get("by") for r in rows)
    out.append("by who: " + " | ".join(f"{k} {v}" for k, v in who.most_common()))
    rem = [r for r in rows if r.get("kind") == "remember"]
    why = Counter(refusal(str(r.get("answer"))) for r in rem if not r.get("ok"))
    out.append(f"remember {len(rem)}: kept {sum(bool(r.get('ok')) for r in rem)}, refused {sum(not r.get('ok') for r in rem)}"
               + (" (" + ", ".join(f"{k} {v}" for k, v in why.items()) + ")" if why else ""))
    out.append(f"forget {kinds.get('forget', 0)}")
    rec = [r for r in rows if r.get("kind") == "recall"]
    out.append(f"recall {len(rec)}: with something found {sum(bool(r.get('hits')) for r in rec)}")
    pb = [r for r in rows if r.get("kind") == "playbook"]
    out.append(f"playbook {len(pb)}: " + (", ".join(f"{k} {v}" for k, v in Counter(str(r.get('text')) for r in pb).most_common()) or "none")
               + f"; asked for one that is not there {sum(not r.get('ok') for r in pb)}")
    hands = [r for r in rows if r.get("kind") == "hands"]
    out.append(f"chat hands {len(hands)}: " + (", ".join(f"{k} {v}" for k, v in Counter(str(r.get('text')).split(' ', 1)[0] for r in hands).most_common()) or "none")
               + f"; refused {sum(not r.get('ok') for r in hands)}")
    comp = [r for r in rows if r.get("kind") == "compact"]
    out.append(f"chat summary {len(comp)}: from the model {sum(r.get('how') == 'model' for r in comp)}, from Python (the model's did not come or was not usable) "
               f"{sum(r.get('how') == 'fallback' for r in comp)}" + (f"; last covers {comp[-1].get('turns')} turns in {comp[-1].get('chars')} characters" if comp else ""))
    notes = notes_at_the_end(rows)
    figures = [n for n in notes if re.search(r"\d", n["text"])]
    out.append(f"notes at the end: {len(notes)}, {sum(len(n['text']) for n in notes)} of 2,400 characters; {len(figures)} hold a digit")
    out += [f"  {n['id']} [{n['scope']}] ({n['by']}) {n['text']}" for n in notes]
    return "\n".join(out)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--file", default="")
    ap.add_argument("--book", default="", help="a book id as the log shows it (default: the last one)")
    ap.add_argument("--all", action="store_true", help="every book in the log together")
    args = ap.parse_args()
    from fdd_utils.agent import harness as H
    path = Path(args.file) if args.file else H.log_path()
    if not path.exists():
        print(f"no log at {path}: agent.harness was not on, or nothing has run since")
        return 1
    rows = read(path)
    if not args.all and rows:
        book = args.book or rows[-1].get("book")
        rows = [r for r in rows if r.get("book") == book]
    print(summarise(rows))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
