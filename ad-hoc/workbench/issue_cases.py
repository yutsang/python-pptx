"""Free; no model call, no workbook. The sentences the verifier refused in earlier paid runs, read again by the verifier as it is now.

    python ad-hoc/workbench/issue_cases.py replay [--dir fdd_utils/output/agent_issues] [--only open] [--width 160] [--entity NAME] [--paragraph]
                                                  [--facts] [--account NAME ...]
    python ad-hoc/workbench/issue_cases.py list   [--dir ...] [--entity NAME]

The app keeps a case too: every whole-book run of the page ends by writing one for each account still carrying a red or orange sentence,
under the uploaded file's name and a hash of it (<name>-<hash>). --entity keeps the cases of the books whose name holds NAME; --paragraph
prints each case's whole paragraph, the sentences still refused marked with their colour and codes (2026-12-07: the owner asked how to
send back step 3's marked sentences after a run in the app). --facts prints under each sentence still refused what it cites (each fact's
line, period, value and role, each note's words), the notes that share words with it and the tab's lines of its periods, so a refusal
that turns on which lines were named is judged from the paste (2026-12-07: two refusals of the same book could not be told right or
wrong from the sentence alone); --account (repeatable) keeps the accounts whose name holds one of the texts. A case is written at the end of the run: a redraft in the page afterwards
does not change it, and an account refused in an earlier run and clean in the last keeps its old file (see `captured`).

entity_trial.py writes one case per account that ended a run with a refused sentence (fdd_utils/agent/issues.py). `replay` is the
fix queue: which cases a change fixed, which are still refused and with which codes. It holds client sentences: it stays in the chat
it is pasted to.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

from fdd_utils.agent import issues  # noqa: E402
from fdd_utils.ai import evidence_contract as ec  # noqa: E402

DEFAULT_DIR = ROOT / "fdd_utils" / "output" / "agent_issues"


def _fact(f: dict) -> str:
    value = f.get("value")
    amount = f"{value / 1e4:,.2f}万" if isinstance(value, (int, float)) else str(value)
    tags = [str(x) for x in (f.get("role"), f.get("basis"), f.get("kind")) if x] + ([f"in {f['nested_in']}"] if f.get("nested_in") else [])
    when = f.get("period") or "→".join(f.get("periods") or [])
    return f"{f.get('ref') or f.get('id')} {f.get('line') or '(total)'} {when} {amount} [{', '.join(tags)}]"


def _facts(case: dict, claim: dict, width: int, most: int = 40) -> list:
    """What one refused sentence cites, the notes that share four characters with it, and the tab's lines of its periods."""
    contract = ec.EvidenceContract.from_dict(case.get("contract"))
    if contract is None:
        return ["(the case's contract cannot be read)"]
    out, text = [], str(claim.get("text") or "")
    refs = [str(r) for r in list(claim.get("cites") or []) + list(claim.get("cause_cites") or [])]
    for ref in refs:
        f, n = contract.fact(ref), contract.note(ref)
        out.append("cites " + (_fact(f) if f else f"{n.get('ref') or ref} note: {str(n.get('text') or '')[:width]}" if n else f"{ref} (not in the contract)"))
    words = {text[i:i + 4] for i in range(len(text) - 3) if not any(ch.isdigit() or ch in "，,。；;、（）() " for ch in text[i:i + 4])}
    for n in contract.notes:
        if (n.get("ref") or n.get("id")) not in refs and any(w in str(n.get("text") or "") for w in words):
            out.append(f"note  {n.get('ref') or n.get('id')} (not cited): {str(n.get('text') or '')[:width]}")
    periods = set(claim.get("periods") or [])
    lines = [f for f in contract.facts if f.get("period") in periods and f.get("role") == ec.ROLE_COMPONENT]
    out += ["line  " + _fact(f) for f in lines[:most]] + ([f"... {len(lines) - most} more lines"] if len(lines) > most else [])
    return out


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("action", choices=["replay", "list"])
    ap.add_argument("--dir", default=str(DEFAULT_DIR))
    ap.add_argument("--only", choices=["open", "partly", "fixed"], default="", help="show only cases with this status")
    ap.add_argument("--width", type=int, default=160)
    ap.add_argument("--entity", default="", help="only the cases of the books whose name holds this (the app names an upload <name>-<hash>)")
    ap.add_argument("--paragraph", action="store_true", help="each case's whole paragraph, the sentences still refused marked with their colour and codes")
    ap.add_argument("--facts", action="store_true", help="under each sentence still refused: what it cites, the notes sharing its words, the tab's lines")
    ap.add_argument("--account", action="append", default=[], help="only the accounts whose name holds this (repeatable)")
    args = ap.parse_args(argv)
    paths = [p for p in issues.cases(Path(args.dir)) if issues._safe(args.entity).lower() in p.parent.name.lower()] if args.entity else issues.cases(Path(args.dir))
    if args.account:
        paths = [p for p in paths if any(issues._safe(a).lower() in p.stem.lower() for a in args.account)]
    if not paths:
        print(f"no cases under {args.dir}" + (f" for a book named with {args.entity!r}" if args.entity else "")
              + (f" and an account named with {' or '.join(map(repr, args.account))}" if args.account else ""))
        return 0
    if args.action == "list":
        for p in paths:
            print(p.relative_to(args.dir))
        print(f"{len(paths)} case(s)")
        return 0
    results = [issues.replay(p) for p in paths]
    for r in results:
        if args.only and r["status"] != args.only:
            continue
        print(f"{r['status'].upper():8s} {r['entity']} / {r['account']}  (captured {r.get('captured')}, code {r.get('code')}): "
              f"{len(r['was'])} refused then, {len(r['now'])} now")
        if args.paragraph:
            claims = json.loads(Path(r["path"]).read_text(encoding="utf-8")).get("claims") or []
            now = {int(i["claim"]): i for i in r["now"]}
            colour = {int(i["claim"]): i.get("colour") or "refused" for i in r["was"]}
            for n, claim in enumerate(claims):
                item = now.get(n)
                print(f"  {n + 1}. " + (f"[{colour.get(n, 'refused')} {','.join(item['codes'])}] " if item else "") + str(claim.get("text") or "")[:args.width])
                for m in (item or {}).get("messages", [])[:2]:
                    print(f"        {m[:args.width]}")
            continue
        case = json.loads(Path(r["path"]).read_text(encoding="utf-8")) if args.facts else {}
        for item in r["now"]:
            print(f"    [{','.join(item['codes'])}] {item['text'][:args.width]}")
            for m in item["messages"][:None if args.facts else 2]:
                print(f"        {m[:args.width]}")
            if args.facts:
                for line in _facts(case, (case.get("claims") or [])[int(item["claim"])], args.width):
                    print(f"          {line[:args.width]}")
    s = issues.summary(results)
    print(f"\nCASES {s['cases']}: " + ", ".join(f"{k} {v}" for k, v in sorted(s["by_status"].items())))
    if s["open_by_code"]:
        print("still refused, by code: " + ", ".join(f"{k} {v}" for k, v in s["open_by_code"].items()))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
