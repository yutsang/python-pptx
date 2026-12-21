"""What the writer looked up in a run, from the .delivery.json beside the deck (2026-12-21).

    python ad-hoc/workbench/research_report.py                       the newest deck's sidecar in fdd_utils/output/
    python ad-hoc/workbench/research_report.py DECK.pptx             that deck's sidecar (or the .delivery.json itself, or a folder: its newest)
    python ad-hoc/workbench/research_report.py --all                 every account and every lookup, not only the accounts that looked
    python ad-hoc/workbench/research_report.py --against OLD.pptx    also how the delivery moved against another deck of the same book

Free and takes seconds: it reads the record Python kept and judges nothing. `account_research` is written when agent.adaptive_research is on (one record for each account the writer
wrote), `bridge_research` for the QoE and NAV pages whenever agent.nav_qoe_research is on. The page of the app shows neither: a lookup is in the sidecar and nowhere else.
"""
from __future__ import annotations

import argparse
import collections
import glob
import json
import os
import sys
from typing import Any, Dict, List, Optional

# Windows swaps the console encoding away from UTF-8 once output is piped (inspect_pptx.py has the story): the account names are Chinese.
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except (ValueError, OSError):
            pass

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
OUTPUT = os.path.join(ROOT, "fdd_utils", "output")
SUFFIX = ".delivery.json"


def find_sidecar(target: str = "") -> str:
    """The sidecar a target names: a .delivery.json, the deck beside one, a folder (its newest), or nothing (the newest in fdd_utils/output)."""
    if target and os.path.isfile(target + SUFFIX):
        return target + SUFFIX
    if target and os.path.isfile(target):
        return target
    folder = target or OUTPUT
    found = sorted(glob.glob(os.path.join(folder, "**", "*" + SUFFIX), recursive=True), key=os.path.getmtime)
    if not found:
        raise SystemExit(f"no *{SUFFIX} under {folder}: the run exported no deck, or this is not where the app writes it")
    return found[-1]


def _load(path: str) -> Dict[str, Any]:
    with open(path, encoding="utf-8") as handle:
        return json.load(handle)


def _count(items: Any) -> str:
    return ", ".join(f"{k} {n}" for k, n in collections.Counter(items).most_common()) or "-"


def _severities(side: Dict[str, Any]) -> collections.Counter:
    return collections.Counter(f.get("severity") for f in side.get("findings") or [])


def _lookup_text(lookups: List[Dict[str, Any]]) -> str:
    return "; ".join(f"{x.get('tool')}({str(x.get('args') or '')[:60]}) -> {x.get('outcome') or ('ok' if x.get('ok') else 'refused')}" for x in lookups)


def report(path: str, show_all: bool = False, against: Optional[str] = None) -> List[str]:
    side = _load(path)
    sev = _severities(side)
    out = [f"sidecar  : {os.path.basename(path)}",
           f"deck     : {side.get('deck', '?')}   code revision {side.get('code_revision', '?')}   delivery {str(side.get('status', '?')).upper()} "
           f"(findings: blocked {sev.get('blocked', 0)}, review {sev.get('review', 0)}, info {sev.get('info', 0)})"]
    for severity in ("blocked", "review"):          # what holds the deck back: the codes, and for a blocked one where and what (an info finding is only counted above)
        held = [f for f in side.get("findings") or [] if f.get("severity") == severity]
        if held:
            out.append(f"{severity:<9}: {_count(f.get('code') for f in held)}")
            if severity == "blocked":
                out.extend(f"           {f.get('account') or '-'}  {f.get('code')}  {str(f.get('message') or '')[:110]}" for f in held)
    accounts = side.get("account_research") or {}
    if not accounts:
        out.append("accounts : no record (the accounts of a statement keep one only with agent.research and agent.adaptive_research both on, and only at the reading of the workbook the deck has)")
    else:
        looked = {a: r for a, r in accounts.items() if r.get("lookups")}
        every = [x for r in accounts.values() for x in r.get("lookups") or []]
        cited = {a: r.get("cited") for a, r in accounts.items() if r.get("cited")}
        unconfirmed = [a for a, r in accounts.items() if r.get("unconfirmed")]
        out.append(f"accounts : {len(accounts)} with a record   looked at least once {len(looked)}   wrote at once, no lookup {sum(1 for r in accounts.values() if not r.get('lookups') and not r.get('unconfirmed'))}"
                   f"   unconfirmed {len(unconfirmed)}")
        out.append(f"lookups  : {len(every)} in all ({_count(x.get('outcome') or ('ok' if x.get('ok') else 'refused') for x in every)})   "
                   f"cited a ref a lookup found: {sum(len(v) for v in cited.values())} in {len(cited)} account(s)")
        for account, record in accounts.items():
            if not (show_all or record.get("lookups") or record.get("unconfirmed")):
                continue
            out.append(f"  {account} | {len(record.get('lookups') or [])} lookup(s) | cited {', '.join(record.get('cited') or []) or '-'}"
                       + (f" | end: {record['stop']}" if record.get("stop") else "") + (f" | open: {len(record['open'])}" if record.get("open") else ""))
            out.append(f"      {str(record.get('decision') or '')[:300]}")
            if show_all:
                out.extend(f"      . {x.get('tool')}({str(x.get('args') or '')[:90]}) -> {x.get('outcome') or ('ok' if x.get('ok') else 'refused')}"
                           + (f" [{str(x['detail'])[:100]}]" if x.get("detail") else "") for x in record.get("lookups") or [])
                out.extend(f"      open: {str(text)[:160]}" for text in record.get("open") or [])
    pages = side.get("bridge_research") or {}
    if not pages:
        out.append("pages    : no record (no QoE or NAV page, or agent.nav_qoe_research was off)")
    for kind, page in pages.items():
        out.append(f"pages    : {kind}   asked {'yes' if page.get('asked') else 'no'}, result {page.get('result') or '-'}, stop {page.get('stop') or '-'}   "
                   f"lookups {page.get('lookups', 0)} ({page.get('seeded_by_python', 0)} by Python)   items: {_count(i.get('status') for i in page.get('items') or [])}")
        if page.get("decision"):
            out.append(f"      {str(page['decision'])[:300]}")
        if show_all:
            out.extend(f"      . {i.get('item')}: {i.get('status')}" + (f" at {i['cell']}" if i.get("cell") else "") for i in page.get("items") or [])
    if against:
        other = _load(against)
        was, now = other.get("accounts") or {}, side.get("accounts") or {}
        moved = [f"{a}: {was.get(a, 'ready')} -> {now.get(a, 'ready')}" for a in sorted(set(was) | set(now)) if was.get(a, "ready") != now.get(a, "ready")]
        codes_now, codes_was = (collections.Counter(f.get("code") for f in s.get("findings") or [] if f.get("severity") in ("blocked", "review")) for s in (side, other))
        out.append(f"against  : {os.path.basename(against)}   delivery {str(other.get('status', '?')).upper()} -> {str(side.get('status', '?')).upper()}   "
                   f"review findings {_severities(other).get('review', 0)} -> {sev.get('review', 0)}, blocked {_severities(other).get('blocked', 0)} -> {sev.get('blocked', 0)}")
        out.append("           accounts whose delivery moved: " + ("; ".join(moved) if moved else "none"))
        more = lambda a, b: ", ".join(f"{code} (+{n})" for code, n in sorted((a - b).items())) or "none"          # noqa: E731
        out.append(f"           finding codes only now (blocked or review): {more(codes_now, codes_was)}   only before: {more(codes_was, codes_now)}")
    return out


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="What the writer looked up in a run (the .delivery.json beside the deck).")
    ap.add_argument("target", nargs="?", default="", help="a deck, its .delivery.json, or a folder; default: the newest in fdd_utils/output/")
    ap.add_argument("--all", action="store_true", help="every account and every lookup")
    ap.add_argument("--against", default=None, metavar="OLD", help="another deck (or its .delivery.json) of the same book, to say how the delivery moved")
    args = ap.parse_args(argv)
    against = find_sidecar(args.against) if args.against else None
    print("\n".join(report(find_sidecar(args.target), show_all=args.all, against=against)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
