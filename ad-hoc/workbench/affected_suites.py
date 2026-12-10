"""Which suites of migration_checks a change can reach, without running them.

    python ad-hoc/workbench/affected_suites.py            # one line per suite that has to run, and the first thing that changed under it
    python ad-hoc/workbench/affected_suites.py --names    # the names only, on one line
    python ad-hoc/workbench/affected_suites.py --check NAME   # exit 1 (and say why) if NAME is stale; for a script that is not a suite

The answer comes from what each suite ran the last time it passed (impact_map.py), compared with the code and files as they are now. A suite
that has never passed on this machine has no record and is always listed. Run `migration_checks.py --jobs 4 --affected` to run them.
Zero model calls; a second or two.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import List, Optional

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import impact_map  # noqa: E402


def suite_names() -> List[str]:
    import ast
    tree = ast.parse((HERE / "migration_checks.py").read_text(encoding="utf-8"))
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id == "SUITES" for t in node.targets):
            return [e.value for e in node.value.elts if isinstance(e, ast.Constant)]
    raise RuntimeError("SUITES not found in migration_checks.py")


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--names", action="store_true")
    ap.add_argument("--check", default=None, metavar="NAME")
    args = ap.parse_args(argv)
    if args.check:
        why = impact_map.stale_reasons(args.check)
        print(f"{args.check}: " + ("current" if not why else "stale (" + ", ".join(why) + ")"))
        return 1 if why else 0
    names = suite_names()
    stale = impact_map.affected(names)
    if args.names:
        print(" ".join(n for n in names if n in stale))
        return 0
    print(f"{len(stale)} of {len(names)} suites have something changed under them")
    for name in names:
        if name in stale:
            print(f"  {name:34s} {', '.join(stale[name])}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
