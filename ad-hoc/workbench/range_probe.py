"""What a few ranges of one sheet hold, every cell, and what bind would say of them. Free; no model.

    python ad-hoc/workbench/range_probe.py <databook> --sheet <sheet> --range A1:X6 --range K340:X346
    python ad-hoc/workbench/range_probe.py <entity file> --financials-from <roll-up file> --financials-sheet <its sheet> --sheet <sheet> --range ... --bind <line>
    python ad-hoc/workbench/range_probe.py <book> --sheet <long table> --where 项目简称=<company> --where J==Y --sum W --by D --line-col K --line <line> --line <line>

Written 2026-12-06 for the fourth real run: on a Portfolio I book the survey found the balances of three lines with no tab in the trial balance
(one or three rows, their header hundreds of rows above) and every bind of them was refused NO_TABLE. This prints those rows and the sheet's first
rows, so the layout can be seen before deciding how such a row is bound. The output holds the workbook's own text: it stays on the machine that ran it.

2026-12-06, the sixth run: --where/--sum/--by/--line run the agent's lookup on a long table (a trial balance of a whole portfolio) and print what
the model would read. COL==VALUE is the whole cell, COL=VALUE a part of it; with --line-col each --line adds its own name as that column's value.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[1]))
sys.path.insert(0, str(HERE))


def main(argv=None) -> int:
    from binding_probe import _load, _utf8_out
    _utf8_out()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("databook")
    ap.add_argument("--financials-from", default=None)
    ap.add_argument("--financials-sheet", default="")
    ap.add_argument("--sheet", required=True)
    ap.add_argument("--range", action="append", default=[], help="an A1 range (repeatable)")
    ap.add_argument("--where", action="append", default=[], metavar="COL=VALUE", help="lookup: a column (letter or header) and a value; COL==VALUE for the whole cell")
    ap.add_argument("--sum", default="", help="lookup: the column to add up")
    ap.add_argument("--by", default="", help="lookup: the column to total by")
    ap.add_argument("--line", action="append", default=[], help="lookup: a Financials line to compare with (repeatable)")
    ap.add_argument("--line-col", default="", help="lookup: the column that holds the line's name (each --line is looked up on its own)")
    ap.add_argument("--bind", default="", metavar="LINE", help="also try to bind each range to this Financials line (nothing is saved)")
    args = ap.parse_args(argv)
    from fdd_utils.agent import tools as T
    source, _ = _load(Path(args.databook), Path(args.financials_from) if args.financials_from else None, args.financials_sheet)
    stages = T.call_tool(source, "stages", {"sheet": args.sheet})
    print(f"== {args.sheet}: stages " + (str(stages.data)[:600] if stages.ok else f"refused: {stages.error}"))
    for cells in args.range:
        res = T.call_tool(source, "read", {"sheet": args.sheet, "range": cells})
        if not res.ok:
            print(f"-- {cells}: refused: {res.error}")
            continue
        d = res.data or {}
        print(f"-- {d.get('sheet')}!{d.get('range')} columns {d.get('columns')}" + (f" ({d['cut']})" if d.get("cut") else "") + (f" {d['note']}" if d.get("note") else ""))
        for r in d.get("rows") or []:
            print(f"   r{r['row']}: " + ", ".join(f"{k}={v}" for k, v in r["cells"].items()))
        if args.bind:
            b = T.call_tool(source, "bind", {"line": args.bind, "sheet": args.sheet, "range": cells})
            print(f"   bind {args.bind}: " + ("ok " + str({k: (b.data or {}).get(k) for k in ('confirmed', 'sent_back')} if not (b.data or {}).get("binding")
                                                      else (b.data or {})["binding"].get("status")) if b.ok else f"refused: {b.error.get('code')}: {b.error.get('message')}"))
    if args.where or args.line:
        from fdd_utils.agent import graph as G
        where = dict(w.split("=", 1) for w in args.where if "=" in w)
        for line in args.line or [""]:
            step = {k: v for k, v in (("sheet", args.sheet), ("sum", args.sum), ("by", args.by), ("line", line)) if v}
            step["where"] = dict(where, **({args.line_col: "=" + line} if args.line_col and line else {}))
            res = T.call_tool(source, "lookup", step)
            print("\n" + G._tool_text("lookup", step, res))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
