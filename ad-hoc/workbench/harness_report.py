"""What the agent harness did in a run, read from its own log. Free: no model call, no workbook.

    python ad-hoc/workbench/harness_report.py                    # fdd_utils/output/harness_events.jsonl, the last book in it
    python ad-hoc/workbench/harness_report.py --file <path> [--book <id>] [--all]

The log (agent.harness on) has one line per step of the harness: a note written or refused, a note taken out, a recall, a playbook read, a
summary of an old chat, a read of the workbook in the chat. It holds the notes, which hold cell contents of the client's book: it is
git-ignored and the report's output stays in the chat it is pasted into.

It prints counts, why notes were refused, whether the summary came from the model, and the notes as they stand at the end (a note written and
not taken out), each marked when it holds a figure (a note is a lead, and a figure in one must be read again before it is used).

One paste is the whole of a harness test (2026-12-09): after the harness's own counts it prints the chat (a line a turn), the survey's bindings (a line
each, for a person to judge), step 4 (a line a finding with how each figure recomputed), and the newest decks' delivery files (status, accounts by state,
findings), so that the run with the flag on and the one before it, with the flag off, stand side by side. The same text is written to
fdd_utils/output/harness_report_<time>.txt as UTF-8, to paste from when a Windows console garbles Chinese.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import time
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
    for key, words in (("an instruction", "not an instruction"), ("a plan", "not a plan"), ("full", "full"), ("too long", "at most"), ("a repeat", "already in the notes"),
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
    rep = [r for r in rows if r.get("kind") == "repeat"]
    out.append(f"chat repeated reads {len(rep)}: " + (", ".join(f"{k} {v}" for k, v in Counter(str(r.get('text')).split(' ', 1)[0] for r in rep).most_common()) or "none")
               + " (a call the turn had made with the same arguments, not run again)")
    comp = [r for r in rows if r.get("kind") == "compact"]
    out.append(f"chat summary {len(comp)}: from the model {sum(r.get('how') == 'model' for r in comp)}, from Python (the model's did not come or was not usable) "
               f"{sum(r.get('how') == 'fallback' for r in comp)}" + (f"; last covers {comp[-1].get('turns')} turns in {comp[-1].get('chars')} characters" if comp else ""))
    notes = notes_at_the_end(rows)
    figures = [n for n in notes if re.search(r"\d", n["text"])]
    out.append(f"notes at the end: {len(notes)}, {sum(len(n['text']) for n in notes)} of 2,400 characters; {len(figures)} hold a digit")
    out += [f"  {n['id']} [{n['scope']}] ({n['by']}) {n['text']}" for n in notes]
    out += book_lines(rows) + chat_lines(rows, comp) + survey_lines(rows) + findings_lines(rows) + authority_lines(rows)
    return "\n".join(out)


def authority_lines(rows: List[Dict[str, Any]]) -> List[str]:
    """What the agent decided on its own (2026-12-10): the second agent's reading before red, the readings applied without Apply, the editor's notes."""
    out: List[str] = []
    grade = [r for r in rows if r.get("kind") == "grade"]
    if grade:
        out.append(f"SECOND AGENT BEFORE RED: {len(grade)} account(s) read, {sum(int(r.get('asked') or 0) for r in grade)} sentence(s): "
                   f"confirmed a contradiction {sum(int(r.get('contradicts') or 0) for r in grade)}, found none {sum(int(r.get('cleared') or 0) for r in grade)}, "
                   f"reading did not hold {sum(int(r.get('not_held') or 0) for r in grade)}, model unavailable {sum(bool(r.get('unavailable')) for r in grade)}")
    auto = [r for r in rows if r.get("kind") == "autoapply"]
    if auto:
        out.append(f"READINGS APPLIED WITHOUT A PERSON: {sum(bool(r.get('applied')) for r in auto)} applied, {sum(bool(r.get('reverted')) for r in auto)} taken back "
                   f"(a total moved), {sum(not r.get('applied') and not r.get('reverted') for r in auto)} left for a person")
        out += [f"  {r.get('account')}: {'applied, ' + str(r.get('rows')) + ' rows' if r.get('applied') else r.get('why') or 'taken back: ' + str(r.get('moved'))}" for r in auto[-8:]]
    editor = [r for r in rows if r.get("kind") == "editor"]
    if editor:
        e = editor[-1]
        out.append(f"EDITOR: {e.get('notes')} note(s) kept, {e.get('dropped')} dropped by Python, {e.get('calls')} call(s)" + (f", error: {e.get('error')}" if e.get("error") else ""))
    return out


def book_lines(rows: List[Dict[str, Any]]) -> List[str]:
    runs = [r for r in rows if r.get("kind") == "book"]
    if not runs:
        return ["BOOK RUN: not in the log (a whole-book run with agent.harness on writes it)"]
    r = runs[-1]
    out = [f"BOOK RUN: {r.get('seconds')} s for {r.get('accounts')} accounts: survey {r.get('survey_s')} s, accounts {r.get('accounts_s')} s, overview {r.get('overview_s')} s, "
           f"deck {r.get('deck_s')} s"]
    out += [f"  model calls by what they were for (calls, seconds, the slowest, tokens): {r.get('text') or '-'}"]
    return out


def cut(text: Any, n: int = 100) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()[:n]


def chat_lines(rows: List[Dict[str, Any]], comp: List[Dict[str, Any]]) -> List[str]:
    turns = [r for r in rows if r.get("kind") == "turn"]
    if not turns:
        return ["CHAT: no turns in the log"]
    model = sum(r.get("how") == "model" for r in comp)
    verdict = "n/a (under 8 turns)" if len(turns) < 8 else ("PASS" if model else "FAIL: 8 or more turns and no summary from the model")
    out = [f"CHAT: {len(turns)} turns, answered {sum(bool(r.get('ok')) for r in turns)}; summary from the model {model}  -> {verdict}"]
    out += [f"  {i} [{'ok' if r.get('ok') else r.get('how')}] {cut(r.get('text'))} | tools: {r.get('tools') or '-'} | claims {r.get('claims')}, unresolved {r.get('unresolved')}"
            + (f", explanation {r.get('explained')} chars" if r.get("explained") else "")
            + (f" | refused: {r.get('refused')}" if r.get("refused") else "")
            + (f" | {r.get('calls')} model calls, {r.get('seconds')} s" if r.get("seconds") is not None else "")
            + (f", {int(r['tokens']):,} of {int(r['limit']):,} tokens, {r.get('steps')} steps" if r.get("tokens") and r.get("limit") else "") for i, r in enumerate(turns, 1)]
    out += [f"  summary ({r.get('how')}, {r.get('turns')} turns): {cut(r.get('text'), 300)}" for r in comp[-1:]]
    wraps = [r for r in rows if r.get("kind") == "wrap"]
    if wraps:
        out.append(f"  turns that went round in circles or ran out of steps and were asked for an answer once more: {len(wraps)}, "
                   f"answered {sum(bool(r.get('ok')) for r in wraps)} ({', '.join(sorted({str(r.get('how')) for r in wraps}))})")
    return out


def survey_lines(rows: List[Dict[str, Any]]) -> List[str]:
    runs = [i for i, r in enumerate(rows) if r.get("kind") == "survey"]
    if not runs:
        return ["SURVEY: not in the log (a book run with agent.harness on writes it)"]
    last = runs[-1]                                    # the bindings of the last survey only: its binding lines follow it in the log
    mine = [r for r in rows[last + 1:] if r.get("kind") == "binding"]
    r = rows[last]
    out = [f"SURVEY: {r.get('lines')} Financials lines, {r.get('bindings')} bindings ({r.get('text')}), {r.get('calls')} model replies; a person judges each binding below"]
    out += [f"  {cut(b.get('text'), 120)} | ties: {b.get('answer')} | by {b.get('by')}" + ("" if b.get("ok") else " | PROPOSED, not applied") for b in mine]
    open_ = [x for x in rows[last + 1:] if x.get("kind") == "unsettled"]
    if open_:
        out.append(f"  UNSETTLED lines (Python's tie did not settle them): {len(open_)}, the agent did something about {sum(bool(x.get('ok')) for x in open_)}"
                   f"  -> {'PASS' if sum(bool(x.get('ok')) for x in open_) * 2 >= len(open_) else 'FAIL: fewer than half were looked at'}")
        out += [f"    {cut(x.get('text'), 40)} | {cut(x.get('answer'), 70)} | agent steps {x.get('steps')}, understood {x.get('understood')}, questions {x.get('questions')}, bound {x.get('bound')}"
                for x in open_]
    return out


def findings_lines(rows: List[Dict[str, Any]]) -> List[str]:
    runs = [i for i, r in enumerate(rows) if r.get("kind") == "findings"]
    if not runs:
        return ["STEP 4: not in the log (Key findings was not opened with agent.harness on)"]
    last = runs[-1]
    r = rows[last]
    mine = [x for x in rows[last + 1:] if x.get("kind") == "finding"]
    out = [f"STEP 4: {r.get('n')} findings, {r.get('figures_ok')} whose figures all recompute, {r.get('calls')} model replies"
           + (f" in {r.get('seconds')} s" if r.get("seconds") is not None else "") + f"; areas: {r.get('text') or '-'}"
           + (f"; ERROR {cut(r.get('answer'))}" if r.get("answer") else "")]
    out += [f"  {x.get('n')} [{x.get('how')}] {cut(x.get('text'))} | figures: {x.get('answer')}" for x in mine]
    return out


def decks(folder: Path, limit: int = 3) -> List[str]:
    """The newest delivery files: what the deck's decision said, so that the run with the flag on and the one before it can be read side by side."""
    files = sorted(folder.glob("*.delivery.json"), key=lambda p: p.stat().st_mtime, reverse=True)[:limit] if folder.is_dir() else []
    if not files:
        return [f"DECK: no *.delivery.json in {folder}"]
    out = [f"DECK: the newest {len(files)} delivery files, newest first (compare the one made with agent.harness on with the one before it, made with it off)"]
    for f in files:
        try:
            d = json.loads(f.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            out.append(f"  {f.name}: unreadable")
            continue
        states = Counter(str(v) for v in (d.get("accounts") or {}).values())
        out.append(f"  {d.get('created')} revision {d.get('code_revision')} status {d.get('status')}; accounts " + ", ".join(f"{k} {v}" for k, v in sorted(states.items()))
                   + f"; findings {len(d.get('findings') or [])}")
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--file", default="")
    ap.add_argument("--book", default="", help="a book id as the log shows it (default: the last one)")
    ap.add_argument("--all", action="store_true", help="every book in the log together")
    ap.add_argument("--every-run", action="store_true", help="every run of the book in the log, not only the last (a run starts when the whole-book run starts)")
    ap.add_argument("--output", default="", help="where the decks' *.delivery.json are (default: the folder the log is in)")
    ap.add_argument("--since", default="", help="only the events from this time on, 'YYYY-MM-DD HH:MM' (a log keeps every run; a test is one run)")
    args = ap.parse_args()
    from fdd_utils.agent import harness as H
    path = Path(args.file) if args.file else H.log_path()
    if not path.exists():
        print(f"no log at {path}: agent.harness was not on, or nothing has run since")
        return 1
    rows = read(path)
    if args.since:
        everything = rows
        rows = [r for r in rows if str(r.get("at") or "") >= args.since]
        if not rows and everything:
            print(f"no harness events since {args.since}: the log holds {len(everything)} events, from {everything[0].get('at')} to {everything[-1].get('at')} "
                  "(--since is the time the test started; leave it out to read the last book)")
    if not args.all and rows:
        book = args.book or rows[-1].get("book")
        rows = [r for r in rows if r.get("book") == book]
    if not args.every_run and not args.since and not args.all:
        starts = [i for i, r in enumerate(rows) if r.get("kind") == "run_start"]
        if starts and starts[-1] > 0:                  # the log keeps every run of a book: the report is of the last, the chat after it included
            print(f"(the last run of this book starts at {rows[starts[-1]].get('at')}; {starts[-1]} earlier events left out, --every-run keeps them)\n")
            rows = rows[starts[-1]:]
    text = summarise(rows) + "\n" + "\n".join(decks(Path(args.output) if args.output else path.parent))
    print(text)
    try:
        saved = path.parent / f"harness_report_{time.strftime('%Y%m%d_%H%M%S')}.txt"
        saved.write_text(text + "\n", encoding="utf-8")
        print(f"\n(the same text is in {saved})")
    except OSError:
        pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
