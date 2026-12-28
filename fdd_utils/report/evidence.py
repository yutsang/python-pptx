"""What this session has read, and what a sentence of the report may cite.

Every ref is made by Python and belongs to something Python read from the workbook:

  F#, D#, N#   facts, standard derived figures and notes of an account's evidence contract (per account: AR's F3 is not AP's F3)
  C#           a figure `compute` made from other refs (per session); its inputs are kept, so it can be worked out again
  X#           cells the agent pinned from the grid (per session); Python read the cells again itself, and reads them again at every check

A ref can be cited only after a tool result showed it to the model in this session, and only while it still holds what it held then: the
identity of each ref (what, where, how much, which period) is recorded when it is shown. Reading the workbook again, or a workbook that
changed, makes a ref that now holds something else stale; it is refused until the agent reads it again.

Nothing here judges what matters. The views list what there is, largest first, a page at a time."""
from __future__ import annotations

import hashlib
import json
import re
from typing import Any, Dict, List, Optional, Tuple

from ..errors import ToolError, resolve_account
from . import handles as H

BRIDGE_ACCOUNTS = {"qoe": "__QoE__", "nav": "__NAV__"}
UNIT_SCALES = {"yuan": 1.0, "thousand": 1_000.0, "wan": 10_000.0, "million": 1_000_000.0}
UNIT_NAMES = {1.0: "CNY", 1_000.0: "CNY'000", 10_000.0: "CNY 万元", 1_000_000.0: "CNY million"}
MAX_TEXT = 320


def _identity(*parts: Any) -> str:
    return hashlib.sha256(json.dumps(parts, ensure_ascii=False, sort_keys=True, default=str).encode("utf-8")).hexdigest()[:12]


_FY = re.compile(r"(?<![A-Za-z0-9])FY\s*(\d{4}|\d{2})(?![A-Za-z0-9])", re.I)
_MONTHS_TO = re.compile(r"(?<![A-Za-z0-9])(\d{1,2})M(\d{4}|\d{2})(?![A-Za-z0-9])")
_ISO_DATE = re.compile(r"(?<!\d)(20\d{2})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)")


def short_period_forms(text: str) -> List[Tuple[int, int, Tuple[int, ...]]]:
    """(start, end, period) of the short forms a databook's headers use: FY25, 9M24, 2024-09-30. One reader for the header of a pinned cell
    and for a sentence of the report, so that a form Python takes as a period in the workbook is not passed over as no period in the text
    beside a figure ("FY23 costs were ..." beside the figure of another year was written with nothing said)."""
    text = str(text or "")
    found: List[Tuple[int, int, Tuple[int, ...]]] = []
    for m in _FY.finditer(text):
        year = int(m.group(1))
        found.append((m.start(), m.end(), (year if year > 99 else 2000 + year,)))
    for m in _MONTHS_TO.finditer(text):
        year = int(m.group(2))
        if 1 <= int(m.group(1)) <= 12:
            found.append((m.start(), m.end(), (year if year > 99 else 2000 + year, int(m.group(1)))))
    for m in _ISO_DATE.finditer(text):
        found.append((m.start(), m.end(), (int(m.group(1)), int(m.group(2)), int(m.group(3)))))
    return found


def _tolerance(target: float, scale: float) -> float:
    """How far two figures may sit apart and still be the same: half a unit of the cell's scale, or half a percent of the figure."""
    return max(0.5 * float(scale or 1.0), 0.005 * abs(float(target)))


class Evidence:
    def __init__(self, source: Any, language: str = "Eng"):
        self.source = source
        self.chinese = H.is_chinese(language)
        self.seen: Dict[str, str] = {}              # "account|REF" (or "|C1", "|X1") -> identity when it was shown
        self.computed: Dict[str, Dict[str, Any]] = {}
        self.pins: Dict[str, Dict[str, Any]] = {}

    # -- accounts --------------------------------------------------------------------------------------------------------

    def account_key(self, name: str) -> str:
        text = str(name or "").strip()
        bridge = BRIDGE_ACCOUNTS.get(text.casefold())
        if bridge and bridge in (self.source.contracts or {}):
            return bridge
        if text in (self.source.contracts or {}):
            return text
        return resolve_account(self.source, text)

    def contract(self, account: str) -> Any:
        key = self.account_key(account)
        contract = (self.source.contracts or {}).get(key)
        if contract is None:
            raise ToolError("UNKNOWN_ACCOUNT", f"no account '{account}' was read from the workbook", {"accounts": sorted(self.source.contracts or {})[:60]})
        if not getattr(contract, "_standard_derived", False):
            # the movements Python works out for every account are part of its evidence from the first read: a session opened again resolves a
            # D ref a paragraph cites without any tool having asked for the account's view first (every paragraph read SOURCE_CHANGED on reopen)
            from ..ai import figures
            figures.standard_derived(contract)
            try:
                contract._standard_derived = True
            except Exception:                                                # noqa: BLE001 -- a contract that takes no attribute is derived again next time
                pass
        return contract

    def scale(self, account: str) -> float:
        frame = (getattr(self.source, "dfs", None) or {}).get(account)
        value = float(getattr(frame, "attrs", {}).get("source_multiplier") or 0) if frame is not None else 0.0
        return value if value in UNIT_NAMES else 1_000.0 if not value else value

    def is_flow(self, contract: Any) -> bool:
        return str(getattr(contract, "statement_type", "") or "").upper().startswith("IS")

    def label(self, contract: Any, period: Optional[str]) -> str:
        if not period:
            return ""
        months = ((getattr(contract, "period_meta", None) or {}).get(period) or {}).get("months")
        return H.period_label(period, flow=self.is_flow(contract), chinese=self.chinese, months=months)

    # -- records -----------------------------------------------------------------------------------------------------------

    def _fact(self, c: Any, f: Dict[str, Any]) -> Dict[str, Any]:
        months = ((c.period_meta or {}).get(f.get("period")) or {}).get("months")
        return {"kind": "fact", "account": c.account, "ref": f["ref"], "cite": f"{c.account}:{f['ref']}", "value": float(f["value"]),
                "measure": "money", "period": f.get("period"), "periods": [f.get("period")] if f.get("period") else [],
                "period_label": self.label(c, f.get("period")), "months": months, "flow": self.is_flow(c), "basis": f.get("basis"),
                "role": f.get("role"), "line": str(f.get("line") or ""), "sheet": f.get("sheet"), "row": f.get("row"), "text": "",
                "identity": _identity("fact", c.account, f["ref"], round(float(f["value"]), 2), f.get("period"), f.get("basis"), f.get("role"),
                                      f.get("line"), f.get("sheet"))}

    def _derived(self, c: Any, d: Dict[str, Any]) -> Dict[str, Any]:
        value = d.get("value")
        return {"kind": "derived", "dkind": d.get("kind"), "account": c.account, "ref": d["ref"], "cite": f"{c.account}:{d['ref']}",
                "value": None if value is None else float(value), "pct": d.get("pct"), "measure": "money", "valid": bool(d.get("valid", True)),
                "invalid_reason": str(d.get("invalid_reason") or ""), "period": d.get("period"), "periods": list(d.get("periods") or []),
                "period_label": self.label(c, d.get("period")), "formula": str(d.get("formula") or ""), "flow": self.is_flow(c), "text": "",
                "line": str(d.get("line") or ""), "basis": "derived", "role": "derived", "sheet": None,
                "identity": _identity("derived", c.account, d["ref"], d.get("kind"), None if value is None else round(float(value), 2), d.get("periods"),
                                      bool(d.get("valid", True)))}

    def _note(self, c: Any, n: Dict[str, Any]) -> Dict[str, Any]:
        return {"kind": "note", "account": c.account, "ref": n["ref"], "cite": f"{c.account}:{n['ref']}", "value": None, "measure": "text",
                "text": str(n.get("text") or ""), "period": n.get("period"), "periods": [n["period"]] if n.get("period") else [],
                "period_label": self.label(c, n.get("period")), "sheet": n.get("sheet"), "basis": n.get("kind"), "role": "note", "line": "",
                "identity": _identity("note", c.account, n["ref"], str(n.get("text") or ""), n.get("sheet"))}

    def _lookup(self, account: str, ref: str) -> Optional[Dict[str, Any]]:
        if account not in (self.source.contracts or {}):
            return None
        c = self.contract(account)
        letter = ref[:1]
        if letter == "F":
            hit = next((f for f in c.facts if f.get("ref") == ref), None)
            return self._fact(c, hit) if hit else None
        if letter == "D":
            hit = next((d for d in c.derived if d.get("ref") == ref), None)
            return self._derived(c, hit) if hit else None
        if letter == "N":
            hit = next((n for n in c.notes if n.get("ref") == ref), None)
            return self._note(c, hit) if hit else None
        return None

    def show(self, record: Dict[str, Any]) -> None:
        """A ref has been put in front of the model: it may be cited from now on, for as long as it holds this."""
        self.seen[self._key(record)] = record["identity"]

    @staticmethod
    def _key(record: Dict[str, Any]) -> str:
        return f"{record.get('account') or ''}|{record['ref']}"

    def resolve(self, home: str, account: str, ref: str, *, raw: str = "", need_seen: bool = True) -> Dict[str, Any]:
        """The evidence a cite names, as it holds now. `home` is the account of the section the cite is written in ("" for a summary)."""
        ref = str(ref or "").strip().upper()
        letter = ref[:1]
        if letter == "C":
            record = self._computed_record(ref)
        elif letter == "X":
            record = self._pin_record(ref)
        else:
            name = account or home
            if not name:
                raise ToolError("BAD_REF", f"{raw or ref}: this section belongs to no single account, so every ref names its account (AR:F3)")
            key = self.account_key(name)
            record = self._lookup(key, ref)
            if record is None:
                was = self.seen.get(f"{key}|{ref}")
                raise ToolError("STALE_REF" if was else "NO_SUCH_REF",
                                f"{key} has no {ref} now" + (": it was shown before the workbook was read again; read the account's evidence again" if was
                                                             else ": use a ref an evidence result gave you"))
        if record is None:
            raise ToolError("NO_SUCH_REF", f"there is no {ref}")
        record = dict(record, raw=raw or record["cite"])
        if need_seen:
            was = self.seen.get(self._key(record))
            if was is None:
                raise ToolError("NOT_READ", f"{record['cite']} has not been shown to you in this session: read the evidence it belongs to before citing it "
                                            "(a ref with the same number in another account is another figure)")
            if was != record["identity"]:
                raise ToolError("STALE_REF", f"{record['cite']} holds something else since the workbook was read again: read its evidence again before citing it")
        if record.get("stale"):
            raise ToolError("STALE_REF", f"{record['cite']} no longer holds: {record['stale']}")
        return record

    # -- the view of an account ----------------------------------------------------------------------------------------------

    def view(self, account: str, *, lines: int = 20, offset: int = 0, find: str = "") -> Dict[str, Any]:
        c = self.contract(account)
        scale = self.scale(c.account)
        shown: List[Dict[str, Any]] = []

        def amount(value: Any) -> Optional[float]:
            return None if value is None else round(float(value) / scale, 2)

        def put(record: Dict[str, Any]) -> str:
            shown.append(record)
            return record["ref"]

        checks: Dict[str, Dict[str, str]] = {}
        for item in c.checks or []:
            checks.setdefault(item["period"], {})[item["kind"]] = item["status"]
        periods = []
        for p in c.periods:
            perm = (c.permissions or {}).get(p) or {}
            row = {"period": p, "label": self.label(c, p), "financials_tie": checks.get(p, {}).get("total_vs_financials", "not_checked"),
                   "detail_adds_up": checks.get(p, {}).get("detail_vs_total", "not_checked")}
            flat = next((i for i in c.checks or [] if i["period"] == p and i["kind"] == "detail_vs_total" and i["status"] in ("ambiguous", "mismatch") and i.get("right")), None)
            if flat:
                row["its_lines_come_to"] = f"{amount(flat['left']):,} against a total of {amount(flat['right']):,}"
            months = ((c.period_meta or {}).get(p) or {}).get("months")
            if self.is_flow(c) and months:
                row["months"] = months
            if perm.get("movement_block"):
                row["not_comparable"] = perm["movement_block"]
            periods.append(row)
        totals = []
        for p in c.periods:
            by_basis = {f["basis"]: f for f in c.facts if f.get("role") == "total" and f.get("period") == p}
            reported = by_basis.get("authority_adjusted") or by_basis.get("financials") or by_basis.get("raw_schedule")
            if reported is None:
                continue
            row = {"period": p, "ref": put(self._fact(c, reported)), "value": amount(reported["value"])}
            tab, fin = by_basis.get("raw_schedule"), by_basis.get("financials")
            if checks.get(p, {}).get("total_vs_financials") == "mismatch" and tab is not None and fin is not None:
                row = {"period": p, "ref": put(self._fact(c, fin)), "value": amount(fin["value"]), "is": "the Financials figure (what the report states)",
                       "tab_total": {"ref": put(self._fact(c, tab)), "value": amount(tab["value"]),
                                     "note": "the tab's own total differs from the Financials: it is not the account's balance"}}
            totals.append(row)
        # the lines of the account, largest at the latest period first, a page at a time
        latest = c.periods[-1] if c.periods else ""
        by_line: Dict[str, Dict[str, Dict[str, Any]]] = {}
        for f in c.facts:
            if f.get("role") == "component":
                by_line.setdefault(str(f.get("line") or ""), {})[f["period"]] = f
        names = sorted(by_line, key=lambda n: -max((abs(float(v["value"])) for v in by_line[n].values()), default=0.0))
        names.sort(key=lambda n: -abs(float((by_line[n].get(latest) or {}).get("value") or 0.0)))
        if find:
            words = [w for w in str(find).casefold().split() if w]
            names = [n for n in names if all(w in n.casefold() for w in words)]
        offset, lines = max(0, int(offset)), max(1, min(int(lines), 60))
        page = names[offset:offset + lines]
        line_rows = [{"line": n, "values": {p: {"ref": put(self._fact(c, f)), "value": amount(f["value"])} for p, f in sorted(by_line[n].items())}} for n in page]
        for row in line_rows:
            # 2026-12-23: "the balance was 100, mainly 500" of receivables before their provision. A line larger than its account is no part of the balance.
            larger = [t["period"] for t in totals if t["value"] and abs((row["values"].get(t["period"]) or {}).get("value") or 0) > 1.005 * abs(t["value"])]
            if larger:
                row["larger_than_the_account"] = f"at {', '.join(larger)}: other lines take away from it (a provision, a depreciation), so the account is not made up of it; say what it is before and after"
        other = [f for f in c.facts if f.get("role") not in ("total", "component")]
        # each says which table it stands in, and that table's title once: the title says what the figure is of, and at times whose (2026-12-22)
        support_rows, tables = [], {}
        for f in other[:40]:
            at = str(f.get("where") or "")
            at = at if not at or "!" in at else f"{f.get('sheet') or ''}!{at}"
            if at and f.get("table_title"):
                tables[at] = str(f["table_title"])[:120]
            support_rows.append({"ref": put(self._fact(c, f)), "line": str(f.get("line") or "")[:80], "period": f.get("period"), "value": amount(f["value"]),
                                 "from": at or f"{f.get('sheet') or ''} ({f.get('basis')})"})
        derived_rows = []
        for d in c.derived:
            record = self._derived(c, d)
            row = {"ref": put(record), "kind": d.get("kind"), "periods": d.get("periods"), "value": amount(d.get("value"))}
            if d.get("pct") is not None and abs(d["pct"]) < 10:
                row["pct"] = f"{d['pct'] * 100:+.1f}%"
            if not d.get("valid", True):
                row["cannot_be_stated"] = d.get("invalid_reason") or "not computable"
            derived_rows.append(row)
        note_rows = [{"ref": put(self._note(c, n)), "text": str(n.get("text") or "")[:MAX_TEXT], **({"period": n["period"]} if n.get("period") else {}),
                      "sheet": n.get("sheet")} for n in (c.notes or [])[:40]]
        for record in shown:
            self.show(record)
        out: Dict[str, Any] = {
            "account": c.account, "statement": "income statement (a flow: figures cover a period)" if self.is_flow(c) else "balance sheet (a balance at a date)",
            "amounts_in": f"{UNIT_NAMES.get(scale, 'CNY x' + str(int(scale)))}, as the databook shows them; a handle prints the house style",
            "periods": periods, "totals": totals, "lines": line_rows,
        }
        if len(names) > offset + lines:
            out["more_lines"] = f"{len(names) - offset - lines} more line(s): call again with offset={offset + lines}" + (", or with find" if not find else "")
        if support_rows:
            out["supporting"] = support_rows
            if tables:
                out["supporting_tables"] = tables
            if len(other) > 40:
                out["more_supporting"] = f"{len(other) - 40} more supporting figure(s) not listed: read the sheet they sit on"
        if derived_rows:
            out["derived"] = derived_rows
        if note_rows:
            out["notes"] = note_rows
            if len(c.notes or []) > 40:
                out["more_notes"] = f"{len(c.notes) - 40} more note(s): search_workbook finds them"
        issues = [str(i.get("message") or i.get("code")) for i in (c.issues or [])]
        if issues:
            out["issues"] = issues[:12]
        return out

    # -- compute -------------------------------------------------------------------------------------------------------------

    def compute(self, home: str, kind: str, cites: List[str]) -> Dict[str, Any]:
        """Arithmetic over refs the session has read, done here and filed as C#. What the figures mean, and whether comparing them is worth
        a sentence, is the agent's; whether they can be compared at all is said here, with the reason."""
        records = []
        for token in cites:
            account, ref = H.split_token(token)
            record = self.resolve(home, account, ref, raw=token)
            if record.get("measure") == "text" or record.get("value") is None:
                raise ToolError("NOT_A_FIGURE", f"{record['cite']} holds no figure to compute with" + (f": {record.get('invalid_reason')}" if record.get("invalid_reason") else ""))
            if record.get("valid") is False:
                raise ToolError("NOT_COMPUTABLE", f"{record['cite']} cannot be used: {record.get('invalid_reason')}")
            records.append(record)
        need = {"movement": 2, "difference": 2, "share": 2, "ratio": 2, "annualized": 1}.get(kind)
        if kind == "sum":
            if len(records) < 2:
                raise ToolError("BAD_ARGS", "a sum takes two refs or more")
        elif need is None:
            raise ToolError("BAD_ARGS", "kind is one of movement, difference, sum, share, ratio, annualized")
        elif len(records) != need:
            raise ToolError("BAD_ARGS", f"{kind} takes {need} ref(s), in order" + {"movement": " (the earlier figure, then the later)", "share": " (the part, then the whole)",
                                                                                     "ratio": " (the numerator, then the denominator)", "difference": " (a minus b)"}.get(kind, ""))
        measures = {r.get("measure") for r in records}
        if len(measures) > 1 and kind != "ratio":
            raise ToolError("NOT_COMPUTABLE", f"the refs are not the same kind of figure ({', '.join(sorted(map(str, measures)))})")
        a = records[0]
        b = records[1] if len(records) > 1 else None
        out: Dict[str, Any] = {"kind": "computed", "dkind": kind, "inputs": [r["cite"] for r in records], "input_ids": [r["identity"] for r in records],
                               "measure": "money", "valid": True, "invalid_reason": "", "pct": None, "home": home or "", "text": "",
                               "flow": any(r.get("flow") for r in records)}
        periods = sorted({p for r in records for p in (r.get("periods") or []) if p})
        out["periods"] = periods
        out["period"] = periods[-1] if periods else None
        why = ""
        if kind == "movement":
            if a.get("period") and b.get("period") and a["period"] >= b["period"]:
                raise ToolError("BAD_ORDER", f"a movement runs from the earlier figure to the later: {a['cite']} is {a['period']} and {b['cite']} is {b['period']}")
            out["value"] = b["value"] - a["value"]
            out["pct"] = (out["value"] / abs(a["value"])) if abs(a["value"]) > 0 else None
            out["formula"] = f"{b['cite']} minus {a['cite']}"
            if a.get("flow") and b.get("flow") and a.get("months") and b.get("months") and int(a["months"]) != int(b["months"]):
                why = (f"the two periods are not the same length ({a['months']} and {b['months']} months): compare like for like, or annualise the "
                       "part-year figure first and say that it is annualised")
            elif a.get("role") == "total" and b.get("role") == "total" and a.get("account") == b.get("account") and a.get("kind") == "fact":
                perm = ((self.contract(a["account"]).permissions or {}).get(b["period"]) or {})
                if perm.get("movement_block"):
                    why = str(perm["movement_block"])
        elif kind == "difference":
            out["value"] = a["value"] - b["value"]
            out["formula"] = f"{a['cite']} minus {b['cite']}"
        elif kind == "sum":
            out["value"] = sum(r["value"] for r in records)
            out["formula"] = " + ".join(r["cite"] for r in records)
        elif kind in ("share", "ratio"):
            if abs(b["value"]) < 1e-9:
                raise ToolError("NOT_COMPUTABLE", f"{b['cite']} is nil: nothing can be divided by it")
            if kind == "share" and a.get("period") and b.get("period") and a["period"] != b["period"]:
                raise ToolError("NOT_COMPUTABLE", f"a share compares two figures of one period: {a['cite']} is {a['period']} and {b['cite']} is {b['period']}")
            out["pct"] = a["value"] / b["value"]
            out["value"] = out["pct"]
            out["measure"] = "percent"
            out["formula"] = f"{a['cite']} / {b['cite']}"
        elif kind == "annualized":
            months = a.get("months")
            if not a.get("flow") or not months or int(months) >= 12:
                raise ToolError("NOT_COMPUTABLE", f"{a['cite']} is not a part-year flow Python knows the length of: nothing to annualise")
            out["value"] = a["value"] / int(months) * 12.0
            out["formula"] = f"{a['cite']} / {int(months)} months x 12 (linear annualisation of a part-year figure; not a forecast)"
            out["months"] = 12
        if why:
            out["valid"], out["invalid_reason"] = False, why
        # asked again, it is the figure it was: a new number each time made a call that brings nothing look like one that does
        same = next((r for r, c in self.computed.items() if all(c.get(k) == out.get(k) for k in ("dkind", "inputs", "input_ids", "home", "value", "invalid_reason"))), "")
        ref = same or f"C{len(self.computed) + 1}"
        out["ref"], out["account"], out["cite"] = ref, "", ref
        out["period_label"] = ""
        self.computed[ref] = out
        record = self._computed_record(ref)
        self.show(record)
        return record

    def _computed_record(self, ref: str) -> Optional[Dict[str, Any]]:
        c = self.computed.get(ref)
        if c is None:
            return None
        record = dict(c)
        record["identity"] = _identity("computed", ref, c["dkind"], None if c.get("value") is None else round(float(c["value"]), 6), c.get("inputs"), c.get("valid"))
        if c.get("period"):
            home = c.get("home")
            contract = (self.source.contracts or {}).get(home) if home else None
            record["period_label"] = self.label(contract, c["period"]) if contract is not None else H.date_words(c["period"], self.chinese)
        return record

    def recheck_computed(self) -> List[str]:
        """Every computed figure worked out again from what its inputs hold now; the refs that no longer hold (and why)."""
        gone: List[str] = []
        for ref, c in self.computed.items():
            c.pop("stale", None)
            for cite, was in zip(c.get("inputs") or [], c.get("input_ids") or []):
                account, input_ref = H.split_token(cite)
                try:
                    now = self.resolve("", account, input_ref, need_seen=False)
                except ToolError as exc:
                    c["stale"] = f"its input {cite} is gone ({exc.message})"
                    break
                if now["identity"] != was:
                    c["stale"] = f"its input {cite} holds something else since the workbook was read again"
                    break
            if c.get("stale"):
                gone.append(ref)
        return gone

    # -- pins: cells of the grid the agent read, read again by Python ------------------------------------------------------------

    def _sheet_scale(self, sheet: str) -> Optional[float]:
        """What the sheet itself says its cells are multiplied by, when it says: an account read from it, else its unit marks."""
        from ..sources import explore
        for df in (getattr(self.source, "dfs", None) or {}).values():
            if str(df.attrs.get("source_sheet_name") or "") == sheet and df.attrs.get("source_multiplier"):
                return float(df.attrs["source_multiplier"])
        marks = " ".join((explore.visible(self.source).get(sheet) or {}).get("unit_markers") or []).lower()
        if not marks.strip():
            return None
        if "million" in marks or "百万" in marks:
            return 1_000_000.0
        if "'000" in marks or "千元" in marks or "thousand" in marks:
            return 1_000.0
        if "万元" in marks or "万" in marks:
            return 10_000.0
        return 1.0

    def _column_period(self, sheet: str, col: int) -> Optional[str]:
        from ..sources import explore
        try:
            info = explore.stage_columns(self.source, sheet)
        except Exception:                                                    # noqa: BLE001 -- a sheet with no stage row has no column periods
            return None
        found = {c["period"] for b in info.get("blocks") or [] for c in b.get("columns") or [] if int(c["col"]) == int(col)}
        return next(iter(found)) if len(found) == 1 else None

    @staticmethod
    def _period_keys(value: Any) -> List[Tuple[int, ...]]:
        """The periods a header cell or a title states, as (year,), (year, month) or (year, month, day): a date cell, a written date, FY25, 9M24.
        A cell that states none gives []."""
        import datetime as _dt
        from ..ai import figures
        if isinstance(value, (_dt.datetime, _dt.date)):
            return [(value.year, value.month, value.day)]
        text = str(value or "")
        keys: List[Tuple[int, ...]] = []
        for m in figures.period_mentions(text):
            keys.append((m["year"], m["month"], m["day"]) if m["kind"] == "date" else (m["year"], m["month"]) if m["kind"] == "month" else (m["year"],))
        keys += [key for _start, _end, key in short_period_forms(text)]
        return list(dict.fromkeys(keys))

    @staticmethod
    def _key_is(key: Tuple[int, ...], period: str) -> bool:
        try:
            parts = tuple(int(x) for x in str(period)[:10].split("-"))
        except ValueError:
            return False
        return key == parts[:len(key)]

    def _stated_period(self, frame: Any, sheet: str, row: int, col: Optional[int]) -> Tuple[List[Tuple[int, ...]], str, str]:
        """(periods, the words, who says so) for a cell: the header of its own column when that states a period, else the title of the sheet.
        The header is the nearest cell above that is neither empty nor a figure."""
        from ..financial_common import cell_text, coerce_numeric
        import datetime as _dt
        if col is not None:
            for r in range(row - 1, max(-1, row - 60), -1):
                raw = frame.iat[r, col]
                if isinstance(raw, (_dt.datetime, _dt.date)):
                    return self._period_keys(raw), cell_text(raw)[:10], "the column's header"
                if not cell_text(raw) or coerce_numeric(raw) is not None:
                    continue
                keys = self._period_keys(cell_text(raw))
                if keys:
                    return keys, cell_text(raw)[:80], "the column's header"
                break                                                        # a header that states no period: the title is asked next
        from ..sources import explore
        title = str((explore.visible(self.source).get(sheet) or {}).get("title") or "")
        keys = self._period_keys(title)
        return (keys, title[:80], "the sheet's title") if keys else ([], "", "")

    def pin(self, **asked: Any) -> Dict[str, Any]:
        """Cells the agent read, made citable: X#. What was asked for is kept with them, so that they can be made again (recheck_pins)."""
        out = dict(self._read_pin(**asked), asked=asked)
        same = next((r for r, p in self.pins.items() if all(p.get(k) == v for k, v in out.items() if k != "asked")), "")
        ref = same or f"X{len(self.pins) + 1}"
        out["ref"], out["cite"] = ref, ref
        self.pins[ref] = out
        record = self._pin_record(ref)
        self.show(record)
        return record

    def _headed(self, frame: Any, row: int, col: int) -> str:
        """The nearest cell above that is neither empty nor a figure, as the sheet writes it."""
        from ..financial_common import cell_text, coerce_numeric
        import datetime as _dt
        for r in range(row - 1, max(-1, row - 60), -1):
            raw = frame.iat[r, col]
            if cell_text(raw) and (isinstance(raw, (_dt.datetime, _dt.date)) or coerce_numeric(raw) is None):
                return cell_text(raw)[:80]
        return ""

    def _line_of_no_account(self, frame: Any, sheet: str, region: Tuple[int, int, int, int]) -> Tuple[Any, ...]:
        """(the line, {period: its figure in yuan}) when a cell stands on a line of the report's statements that no tab was found for, else (). Such a line is a fact of no account, so
        until 2026-12-28 nothing could cite it: list_accounts told the writer to pin it here, the pin was refused, and no summary could name an investment property of nine
        tenths of the assets (the hand-over of 671045f, F07)."""
        from ..financial_common import cell_text
        from ..workbook.titles import key_of
        r0, r1, c0, c1 = region
        if sheet != getattr(self.source, "financials_sheet", None) or (r0, c0) != (r1, c1):
            return ()
        on_row = {key_of(cell_text(x)) for x in frame.iloc[r0]} - {""}
        for item in getattr(getattr(self.source, "selection", None), "unmatched_financials", None) or []:
            line = str(item.get("financials_account") or "")
            read = (self.source.bs_is_results or {}).get("income_statement" if item.get("statement") == "IS" else "balance_sheet")
            if key_of(line) in on_row and read is not None:
                rows = read[read.iloc[:, 0].astype(str).str.strip() == line.strip()]
                if len(rows) == 1:
                    return line, {str(c)[:10]: float(rows.iloc[0][c]) for c in read.columns[1:]}
        return ()

    def _read_pin(self, *, sheet: str, cells: str, what: str = "figure", label: str = "", period: str = "", unit: str = "", measure: str = "money",
                  total: bool = False, ties_to: str = "", home: str = "", need_seen: bool = True) -> Dict[str, Any]:
        """A pin as the workbook reads now, filed nowhere."""
        from ..financial_common import cell_text, coerce_numeric
        from ..sources import explore
        frame = explore._sheet_or_fail(self.source, sheet)
        region = explore.parse_a1(cells)
        if region is None:
            raise ToolError("BAD_ARGS", f"'{cells}' is not an A1 cell or range")
        r0, r1, c0, c1 = region
        r1, c1 = min(r1, frame.shape[0] - 1), min(c1, frame.shape[1] - 1)
        if r0 > r1 or c0 > c1:
            raise ToolError("EMPTY_RANGE", f"{cells} is outside the sheet")
        # 2026-12-22, the review of 054aca1: only the first row of a range was asked, so "Group deposits!B4:D9", which begins in this entity's
        # block and ends in the sister company's, was pinned and its text written as a cause. Every cell of the range is asked now.
        barred = explore.out_of_scope(self.source, sheet, (r0, r1, c0, c1))
        if barred:
            raise ToolError(barred[0], f"{sheet}!{cells} is not evidence here: {barred[1]}. Pin cells of this company's own that the sheet shows")
        statement_line = self._line_of_no_account(frame, sheet, region) if sheet in explore.financial_sheets(self.source) and what != "text" else ()
        if sheet in explore.financial_sheets(self.source) and not statement_line:
            raise ToolError("FINANCIALS_SHEET", f"'{sheet}' is the Financials: its lines are already facts of each account (get_account_evidence), not something to pin. "
                                                "One cell of a line that no tab was found for (list_accounts names them) can be")
        where = f"{sheet}!{explore.a1(r0, c0) if (r0, c0) == (r1, c1) else explore.range_text((r0, r1, c0, c1))}"       # one cell reads C5, not C5:C5
        row_labels = (explore.visible(self.source).get(sheet) or {}).get("row_labels") or {}
        row_label = str(row_labels.get(str(r0)) or "")
        out: Dict[str, Any] = {"kind": "pin", "account": "", "sheet": sheet, "cells": explore.range_text((r0, r1, c0, c1)), "where": where,
                               "label": str(label or row_label)[:120], "home": home or "", "valid": True, "invalid_reason": "", "basis": "pinned", "role": "pin",
                               "line": str(label or row_label)[:120], "flow": False, "pct": None, "dkind": "",
                               "rows": " / ".join(str(row_labels.get(str(r)) or "")[:80] for r in range(r0, r1 + 1))[:900], "headed": self._headed(frame, r0, c0) if c0 == c1 else ""}
        if what == "text":
            parts = [cell_text(frame.iat[r, c]) for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)]
            text = " | ".join(p for p in parts if p)[:900]
            if not text:
                raise ToolError("EMPTY_RANGE", f"{where} holds no text")
            out.update(measure="text", text=text, value=None, period=period or None, periods=[period] if period else [])
        else:
            if (r1 - r0 + 1) * (c1 - c0 + 1) > 1 and not total:
                raise ToolError("BAD_ARGS", f"{where} is more than one cell: pin one cell, or say total=true to pin the sum of the range")
            if c1 > c0 and r1 > r0:
                raise ToolError("BAD_ARGS", f"{where} spans rows and columns: a total is of one column or of one row")
            values, labels = [], []
            for r in range(r0, r1 + 1):
                for c in range(c0, c1 + 1):
                    raw = frame.iat[r, c]
                    value = coerce_numeric(raw)
                    if value is None:
                        if cell_text(raw):
                            raise ToolError("NOT_A_FIGURE", f"{sheet}!{explore.a1(r, c)} holds text ({cell_text(raw)[:40]!r}), not a figure")
                        continue
                    values.append(float(value))
                    labels.append(str(row_labels.get(str(r)) or "")[:40])
            if not values:
                raise ToolError("EMPTY_RANGE", f"{where} holds no figure")
            if measure not in ("money", "number", "percent", "percent_fraction"):
                raise ToolError("BAD_ARGS", "measure is money, number, percent (the cell reads 93.5 for 93.5%) or percent_fraction (the cell reads 0.935)")
            cell_value = sum(values)
            sheet_scale = self._sheet_scale(sheet)
            confirmed: List[str] = []
            notes: List[str] = []
            scale = 1.0
            if measure == "money":
                stated = UNIT_SCALES.get(str(unit or "").strip().lower())
                if unit and stated is None:
                    raise ToolError("BAD_ARGS", "unit is yuan, thousand, wan or million")
                if stated is None and sheet_scale is None:
                    raise ToolError("UNIT_UNKNOWN", f"'{sheet}' states no unit Python can read: say which unit these cells are in (unit: yuan, thousand, wan or million)")
                scale = stated if stated is not None else float(sheet_scale)
                if stated is not None and sheet_scale is not None and stated != sheet_scale:
                    notes.append(f"the sheet's own unit marks read {UNIT_NAMES.get(sheet_scale, sheet_scale)}; these cells were pinned as {UNIT_NAMES.get(stated, stated)}")
                elif sheet_scale is not None:
                    confirmed.append("unit: the sheet's own")
            value = cell_value * scale if measure == "money" else (cell_value if measure != "percent" else cell_value / 100.0)
            column_period = self._column_period(sheet, c0) if c0 == c1 else None
            if period and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(period)):
                raise ToolError("BAD_ARGS", "period is a date written YYYY-MM-DD (the balance date, or the last day of the period a flow covers)")
            if period and column_period and period != column_period:
                raise ToolError("PERIOD_CONFLICT", f"column {explore.letter(c0)} of '{sheet}' is {column_period} by its own header, not {period}")
            if column_period:
                confirmed.append("period: the column's own header")
            use_period = period or column_period or None
            # 2026-12-21: outside an account tab's stage columns the period was whatever the agent said, and a tie to an equal amount then
            # "confirmed" it: a budget line of another year, equal to a movement, could be cited as that movement's period. What the cell's own
            # column header says (a date cell, FY25, 9M24, a written date), or failing that the sheet's title, now confirms the period or refuses it.
            stated_keys, stated_words, stated_by = ([], "", "") if column_period else self._stated_period(frame, sheet, r0, c0 if c0 == c1 else None)
            if stated_keys:
                if period and not any(self._key_is(key, period) for key in stated_keys):
                    raise ToolError("PERIOD_CONFLICT", f"{where} is of the period {stated_by} gives ('{stated_words}'), not {period}")
                dated = [key for key in stated_keys if len(key) == 3]
                if period:
                    confirmed.append(f"period: {stated_by}")
                elif len(dated) == 1:
                    use_period = "%04d-%02d-%02d" % dated[0]
                    confirmed.append(f"period: {stated_by}")
            if statement_line:
                figures = statement_line[1]
                if measure != "money" or use_period not in figures or abs(value - figures[use_period]) > _tolerance(figures[use_period], scale):
                    raise ToolError("FINANCIALS_SHEET", f"{where} is not what the report's statement holds for '{statement_line[0]}' at {use_period or 'a date the column does not say'}: the report follows "
                                                        f"the adjusted columns ({', '.join(f'{p}: {v / scale:,.2f}' for p, v in figures.items())} in the sheet's unit)")
                confirmed.append("the line and the column the report's own statement is read from")
                out["statement_line"] = statement_line[0]
            out.update(measure="percent" if measure in ("percent", "percent_fraction") else measure, value=value, pct=value if measure.startswith("percent") else None,
                       cell_value=cell_value, scale=scale, cells_read=len(values), rows_summed=labels[:30] if len(values) > 1 else [],
                       period=use_period, periods=[use_period] if use_period else [], text="", confirmed=confirmed, notes=notes, tie=None,
                       region=[r0, r1, c0, c1])
            if ties_to:
                account, ref = H.split_token(ties_to)
                target = self.resolve(home, account, ref, raw=ties_to, need_seen=need_seen)
                if target.get("value") is None or target.get("measure") != "money" or measure != "money":
                    raise ToolError("NOT_A_FIGURE", f"{target['cite']} is not an amount these cells can tie to")
                target_periods = [p for p in (target.get("periods") or []) if p]
                if stated_keys and len(target_periods) == 1 and not any(self._key_is(key, target_periods[0]) for key in stated_keys):
                    raise ToolError("PERIOD_CONFLICT", f"{where} is of the period {stated_by} gives ('{stated_words}') and {target['cite']} is of {target_periods[0]}: "
                                                       "an equal amount of another period is not a tie")
                diff = value - target["value"]
                passed = abs(diff) <= _tolerance(target["value"], scale)
                out["tie"] = {"to": target["cite"], "to_id": target["identity"], "status": "pass" if passed else "mismatch", "difference_yuan": round(diff, 2)}
                if passed and len(target_periods) > 1:
                    # a figure that spans periods is a change; cells that equal a change are not thereby its explanation, nor of its period
                    out["tie"]["confirms"] = False
                    out["tie"]["note"] = (f"{target['cite']} is a change between {target_periods[0]} and {target_periods[-1]}: an equal amount does not show what these "
                                          "cells are, so the tie confirms neither their unit nor their period")
                elif passed:
                    confirmed.append(f"ties to {target['cite']}")
                    if not use_period and target.get("period"):
                        out["period"], out["periods"] = target["period"], [target["period"]]
            inside = self._inside_tied(sheet, r0, r1, c0, c1)
            if inside and not (out["tie"] and out["tie"]["status"] == "pass"):
                confirmed.append(f"within {inside['ref']}, whose total ties to {inside['tie']['to']}")
                if not out.get("period") and inside.get("period"):
                    out["period"], out["periods"] = inside["period"], [inside["period"]]
        out["read_id"] = self._read_id(out)
        return out

    def row_reads(self, pin: Dict[str, Any]) -> str:
        """What the workbook itself writes beside a pinned figure, for the person who checks what it is: the first label of its row, or the
        labels of the rows a total sums. Said as it reads now; nothing is concluded from it."""
        from ..sources import explore
        region = pin.get("region")
        if not region or pin.get("measure") == "text":
            return ""
        labels = (explore.visible(self.source).get(str(pin.get("sheet"))) or {}).get("row_labels") or {}
        found = [str(labels.get(str(r)) or "").strip() for r in range(int(region[0]), int(region[1]) + 1)]
        found = list(dict.fromkeys(x for x in found if x))
        if not found:
            return "its row carries no label"
        if int(region[0]) == int(region[1]):
            return f"the first label of its row reads '{found[0][:80]}'"
        return "it sums the rows labelled " + ", ".join(f"'{x[:40]}'" for x in found[:8]) + (" ..." if len(found) > 8 else "")

    def _inside_tied(self, sheet: str, r0: int, r1: int, c0: int, c1: int) -> Optional[Dict[str, Any]]:
        """A pin whose total ties to a known figure and whose range holds these cells: they share its unit and its period."""
        for p in self.pins.values():
            region = p.get("region")
            if p.get("sheet") != sheet or not region or p.get("stale") or not p.get("tie") or p["tie"].get("status") != "pass" or p["tie"].get("confirms") is False:
                continue
            if region[0] <= r0 and r1 <= region[1] and region[2] <= c0 and c1 <= region[3] and (r0, r1, c0, c1) != tuple(region):
                return p
        return None

    def _read_id(self, pin: Dict[str, Any]) -> str:
        return _identity("pin", pin["sheet"], pin["cells"], pin.get("text") or None, None if pin.get("cell_value") is None else round(float(pin["cell_value"]), 4))

    def _pin_record(self, ref: str) -> Optional[Dict[str, Any]]:
        p = self.pins.get(ref)
        if p is None:
            return None
        record = dict(p)
        record["identity"] = _identity("pin", ref, p["read_id"], p.get("period"), p.get("measure"), p.get("scale"))
        contract = (self.source.contracts or {}).get(p.get("home")) if p.get("home") else None
        record["period_label"] = (self.label(contract, p["period"]) if contract is not None else H.date_words(p["period"], self.chinese)) if p.get("period") else ""
        record["unconfirmed"] = bool(p.get("measure") == "money" and not any(str(c).startswith(("ties to", "within")) for c in p.get("confirmed") or [])
                                     and len(p.get("confirmed") or []) < 2)
        return record

    def _asked_of(self, pin: Dict[str, Any]) -> Dict[str, Any]:
        """The call that made a pin. One filed before 2026-12-25 does not say: what it was made as is asked for again."""
        if pin.get("asked"):
            return pin["asked"]
        asked = {"sheet": pin["sheet"], "cells": pin["cells"], "what": "text" if pin.get("measure") == "text" else "figure", "label": pin.get("label") or "", "period": pin.get("period") or "",
                 "home": pin.get("home") or ""}
        if asked["what"] == "figure":
            read_from_sheet = any(str(c).startswith("unit:") for c in pin.get("confirmed") or [])
            fraction = pin.get("measure") == "percent" and pin.get("pct") == pin.get("cell_value")
            asked.update(measure="percent_fraction" if fraction else pin.get("measure") or "money", total=bool(int(pin.get("cells_read") or 1) > 1 or ":" in pin["cells"]),
                         unit="" if read_from_sheet else next((name for name, scale in UNIT_SCALES.items() if scale == pin.get("scale")), ""), ties_to=(pin.get("tie") or {}).get("to") or "")
        return asked

    def _reads_otherwise(self, was: Dict[str, Any], now: Dict[str, Any]) -> str:
        """What of a pin made again is not what it was: its cells, or what the workbook wrote around them that made them this figure. "" when all of it holds."""
        if now["read_id"] != was["read_id"]:
            return "reads differently now"
        if (now.get("period") or "") != (was.get("period") or ""):
            return f"is of {now.get('period') or 'no period Python can read'} now, and was of {was.get('period') or 'none'}"
        if (now.get("measure"), now.get("scale")) != (was.get("measure"), was.get("scale")):
            return f"is in {UNIT_NAMES.get(now.get('scale'), now.get('scale'))} now, and was in {UNIT_NAMES.get(was.get('scale'), was.get('scale'))}"
        for what, name in (("rows", "its row is called"), ("headed", "its column is headed")):
            if what in was and now.get(what) != was[what]:
                return f"{name} {now.get(what) or 'nothing'!r} now, and was called {was[what] or 'nothing'!r}"
        if now.get("tie") and was.get("tie") and was["tie"].get("status") == "pass":
            if now["tie"]["to_id"] != was["tie"].get("to_id"):
                return f"tied to {was['tie']['to']}, which holds something else now"
            if now["tie"]["status"] != "pass":
                return f"does not tie to {was['tie']['to']} any more"
        # what vouched for it: the kind of thing, not the words, which are this program's and may be put otherwise in another version
        kinds = lambda pin: {re.split(r"[ :]", str(c))[0] for c in pin.get("confirmed") or []}
        gone = kinds(was) - kinds(now)
        if gone:
            return f"is no longer confirmed by what confirmed it ({', '.join(sorted(gone))})"
        if len(now.get("notes") or []) > len(was.get("notes") or []):
            return str(now["notes"][-1])
        return ""

    def recheck_pins(self) -> List[str]:
        """Every pin made again from the workbook as it is now, as it was asked for: the pins that would come out otherwise, or that could not be made today (the table
        retitled for another company, the row hidden, the column of another date). Until 2026-12-22 a pin stayed good while its cells were what they were, and until
        2026-12-25 while they were and its table was still this company's: a figure whose column had become another year's, whose sheet another unit's and whose row another
        item's was printed as before (the review of e49c431, F7)."""
        gone: List[str] = []
        for ref, p in self.pins.items():
            try:
                now = self._read_pin(**self._asked_of(p), need_seen=False)
                why = self._reads_otherwise(p, now)
            except ToolError as exc:
                why = f"is no evidence any more: {exc.message}"
            except Exception as exc:                                         # noqa: BLE001
                why = f"can no longer be read ({exc})"
            p.pop("stale", None)
            if why:
                p["stale"] = f"{p['where']} {why}"
                gone.append(ref)
        return gone

    def recheck(self) -> List[str]:
        """Everything the agent made citable, held against the workbook as it reads now; the refs that no longer hold. A computed figure can rest on a
        pin, and a pin on the figure it tied to, so both are gone through until neither finds another."""
        gone: Optional[List[str]] = None
        while (now := self.recheck_computed() + self.recheck_pins()) != gone:
            gone = now
        return now

    # -- kept with the session ---------------------------------------------------------------------------------------------------

    def to_dict(self) -> Dict[str, Any]:
        return {"seen": dict(self.seen), "computed": {k: dict(v) for k, v in self.computed.items()}, "pins": {k: dict(v) for k, v in self.pins.items()}}

    def restore(self, data: Optional[Dict[str, Any]]) -> None:
        data = data or {}
        self.seen = {str(k): str(v) for k, v in (data.get("seen") or {}).items()}
        self.computed = {str(k): dict(v) for k, v in (data.get("computed") or {}).items()}
        self.pins = {str(k): dict(v) for k, v in (data.get("pins") or {}).items()}
