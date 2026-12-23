"""A scripted analyst in the model's place, for running the product with no model at all.

It is a policy function for provider.ScriptedBackend: at every turn it reads what the conversation shows (the task, the tool results) and
decides its next tool calls from that, as a model would, through the same registry. It is not an analyst. It writes the plainest paragraph
an account's evidence supports (the latest total, the last movement Python could compute, the two largest lines), a summary of the largest
accounts, a band for a bridge page, previews the layout, shortens what overflows, and submits. A report it writes says so in its delivery
(OFFLINE_DEMO_MODEL, review required): it shows that the product runs end to end on a machine with no provider configured, and it is what
the offline acceptance run drives.

The helpers at the top are what the tests' own policies use to read a conversation."""
from __future__ import annotations

from typing import Any, Dict, List, Optional


def tool_entries(view: List[Dict[str, Any]], tool: Optional[str] = None) -> List[Dict[str, Any]]:
    return [e for e in view if e.get("role") == "tool" and (tool is None or e.get("tool") == tool)]


def ok(entry: Optional[Dict[str, Any]]) -> bool:
    return bool(entry) and isinstance(entry.get("result"), dict) and bool(entry["result"].get("ok")) and "dropped_from_view" not in entry["result"] \
        and "same_as_before" not in entry["result"]


def last_result(view: List[Dict[str, Any]], tool: str, **match: Any) -> Optional[Dict[str, Any]]:
    """The latest readable result of `tool` whose arguments hold `match` (None: there is none in view)."""
    for entry in reversed(tool_entries(view, tool)):
        if ok(entry) and all(str((entry.get("args") or {}).get(k, "")).casefold() == str(v).casefold() for k, v in match.items()):
            return entry["result"]
    return None


def asked_result(view: List[Dict[str, Any]], full: List[Dict[str, Any]], tool: str, **match: Any) -> Optional[Dict[str, Any]]:
    """The result of `tool` when this run (`view`) has asked for it: the readable copy, which may sit earlier in the session (`full`) when the
    registry answered "same as before". None: this run has not asked yet."""
    asked = [e for e in tool_entries(view, tool) if isinstance(e.get("result"), dict) and e["result"].get("ok")
             and all(str((e.get("args") or {}).get(k, "")).casefold() == str(v).casefold() for k, v in match.items())]
    return last_result(full, tool, **match) if asked else None


def task_of(view: List[Dict[str, Any]]) -> str:
    return next((str(e.get("text") or "") for e in view if e.get("role") == "user" and str(e.get("text") or "").startswith("REPORT TASK")), "")


def call(tool: str, **args: Any) -> Dict[str, Any]:
    return {"tool": tool, "args": args}


def say(text: str, *calls: Dict[str, Any]) -> Dict[str, Any]:
    return {"say": text, "calls": list(calls)}


class DemoAnalyst:
    """See the module docstring. Holds nothing between turns: each decision is made from the conversation as the wire shows it."""

    name = "offline-demo-analyst"

    def __call__(self, view: List[Dict[str, Any]], tools: List[str]) -> Dict[str, Any]:
        chinese = "Report language: Chinese" in task_of(view)
        # this run is what follows the latest task message (a continued session holds the earlier runs above it)
        task_at = max((i for i, e in enumerate(view) if e.get("role") == "user" and str(e.get("text") or "").startswith("REPORT TASK")), default=0)
        full, view = view, view[task_at:]
        overview = next((e["result"] for e in reversed(tool_entries(view, "read_report")) if ok(e) and "sections" in e["result"]), None)
        if overview is None:
            return say("Reading the report's sections.", call("read_report"))
        scope = overview.get("this_run_may_change")
        states = {row["section"]: row["state"] for row in overview["sections"]}
        kinds = {row["section"]: row["kind"] for row in overview["sections"]}
        start = max(i for i, e in enumerate(view) if e.get("role") == "tool" and e.get("tool") == "read_report" and ok(e) and "sections" in e["result"])
        failed: Dict[str, int] = {}
        done_now = set()
        for entry in view[start + 1:]:
            if entry.get("role") != "tool" or entry.get("tool") not in ("write_section", "leave_section"):
                continue
            result = entry.get("result") or {}
            name = str((entry.get("args") or {}).get("section") or "")
            if result.get("ok"):
                states[str(result.get("section") or name)] = "written" if entry["tool"] == "write_section" else "left"
                done_now.add(str(result.get("section") or name))
            else:
                failed[name] = failed.get(name, 0) + 1
        if scope is not None:
            todo = [k for k in scope if k in states and k not in done_now]          # a partial rewrite: each section of the scope is written again, once
        else:
            todo = [k for k, state in states.items() if state == "not written"]
        for kind in ("account", "summary", "bridge"):
            for key in todo:
                if kinds.get(key) != kind:
                    continue
                if failed.get(key, 0) >= 2:
                    return say(f"{key}: no paragraph held; leaving it with the reason.",
                               call("leave_section", section=key, why="the offline scripted analyst could not write a paragraph the evidence holds"))
                step = self._section(view, full, key, kind, chinese, plain=failed.get(key, 0) >= 1, kinds=kinds)
                if step is not None:
                    return step
        return self._finish(view, full, states, kinds, chinese)

    # -- one section ---------------------------------------------------------------------------------------------------------

    def _section(self, view: List[Dict[str, Any]], full: List[Dict[str, Any]], key: str, kind: str, chinese: bool, *, plain: bool,
                 kinds: Dict[str, str]) -> Optional[Dict[str, Any]]:
        if kind == "summary":
            return self._summary(view, full, key, chinese, kinds)
        evidence = asked_result(view, full, "get_account_evidence", account=key)
        if evidence is None:
            return say(f"{key}: reading its evidence.", call("get_account_evidence", account=key))
        if kind == "bridge":
            return self._bridge(key, evidence, chinese)
        text = self._account_text(key, evidence, chinese, plain=plain)
        if text is None:
            return say(f"{key}: the evidence holds no total to state.",
                       call("leave_section", section=key, why="the evidence holds no total for any period"))
        return say(f"{key}: writing what the evidence supports.", call("write_section", section=key, paragraphs=[{"text": text}]))

    @staticmethod
    def _account_text(key: str, evidence: Dict[str, Any], chinese: bool, *, plain: bool = False, short: bool = False) -> Optional[str]:
        totals = {t["period"]: t["ref"] for t in evidence.get("totals") or [] if t.get("ref")}
        if not totals:
            return None
        flow = str(evidence.get("statement") or "").startswith("income")
        latest = sorted(totals)[-1]
        h = lambda ref, form="": "{{%s%s}}" % (ref, f"|{form}" if form else "")       # noqa: E731
        movement = None if plain else next((d for d in reversed(evidence.get("derived") or []) if d.get("kind") == "movement" and not d.get("cannot_be_stated")
                                            and len(d.get("periods") or []) == 2 and all(p in totals for p in d["periods"])), None)
        if movement:
            p0, p1 = movement["periods"]
            t0, t1, d = totals[p0], totals[p1], movement["ref"]
            if chinese:
                text = (f"{h(t1, 'period')}发生额为{h(t1)}，较{h(t0, 'period')}的{h(t0)}{h(d)}。" if flow
                        else f"余额于{h(t1, 'period')}为{h(t1)}，较{h(t0, 'period')}的{h(t0)}{h(d)}。")
            else:
                text = (f"The amount was {h(t1)} for {h(t1, 'period')}, {h(d)} from {h(t0)} for {h(t0, 'period')}." if flow
                        else f"The balance stood at {h(t1)} as at {h(t1, 'period')}, {h(d)} from {h(t0)} as at {h(t0, 'period')}.")
            if p1 != latest:
                tl = totals[latest]
                text += (f"{h(tl, 'period')}为{h(tl)}。" if chinese else f" It was {h(tl)} for {h(tl, 'period')}." if flow else f" It stood at {h(tl)} as at {h(tl, 'period')}.")
        else:
            tl = totals[latest]
            if chinese:
                text = f"{h(tl, 'period')}发生额为{h(tl)}。" if flow else f"余额于{h(tl, 'period')}为{h(tl)}。"
            else:
                text = f"The amount was {h(tl)} for {h(tl, 'period')}." if flow else f"The balance stood at {h(tl)} as at {h(tl, 'period')}."
        if plain or short:
            return text
        lines = [(row["line"], row["values"][latest]["ref"]) for row in evidence.get("lines") or []
                 if latest in (row.get("values") or {}) and float(row["values"][latest].get("value") or 0) > 0][:2]
        if len(lines) == 2:
            (_a, ra), (_b, rb) = lines                                     # a line is called by the name its handle prints, never by one typed here
            text += (f"主要包括{h(ra, 'name')}{h(ra)}及{h(rb, 'name')}{h(rb)}。" if chinese
                     else f" It mainly comprised {h(ra, 'name')} of {h(ra)} and {h(rb, 'name')} of {h(rb)}.")
        return text

    def _summary(self, view: List[Dict[str, Any]], full: List[Dict[str, Any]], key: str, chinese: bool, kinds: Dict[str, str]) -> Optional[Dict[str, Any]]:
        accounts = asked_result(view, full, "list_accounts")
        if accounts is None:
            return say("Listing the accounts for the summary.", call("list_accounts"))
        statement = key.split(":", 1)[1]
        rows = [r for r in accounts.get("accounts") or [] if str(r.get("statement") or "").upper().startswith(statement) and kinds.get(r["account"]) == "account"
                and r.get("latest_total") is not None]
        rows.sort(key=lambda r: -abs(float(r["latest_total"])))
        parts: List[str] = []
        lead = ""
        for row in rows[:3]:
            evidence = asked_result(view, full, "get_account_evidence", account=row["account"])
            if evidence is None:
                return say(f"{key}: reading {row['account']} for the summary.", call("get_account_evidence", account=row["account"]))
            totals = {t["period"]: t["ref"] for t in evidence.get("totals") or [] if t.get("ref")}
            if not totals:
                continue
            ref = f"{row['account']}:{totals[sorted(totals)[-1]]}"
            if not lead:
                lead = "{{%s|period}}" % ref
            parts.append(("{{%s|name}}为" if chinese else "{{%s|name}} of ") % ref + "{{%s}}" % ref)
        if not parts:
            return say(f"{key}: nothing to summarise.", call("leave_section", section=key, why="no account of the statement holds a total to summarise"))
        if chinese:
            text = f"{lead}，" + "，".join(parts) + "。" if statement == "IS" else f"于{lead}，" + "，".join(parts) + "。"
        else:
            joined = ", ".join(parts[:-1]) + (" and " if len(parts) > 1 else "") + parts[-1]
            text = (f"For {lead}, the statement shows {joined}." if statement == "IS" else f"As at {lead}, the balance sheet shows {joined}.")
        return say(f"{key}: writing the band from the largest accounts.", call("write_section", section=key, paragraphs=[{"text": text}]))

    @staticmethod
    def _bridge(key: str, evidence: Dict[str, Any], chinese: bool) -> Dict[str, Any]:
        lines = evidence.get("lines") or []
        periods = sorted(p["period"] for p in evidence.get("periods") or [])
        latest = periods[-1] if periods else ""
        flow = str(evidence.get("statement") or "").startswith("income")
        parts: List[str] = []
        first = next((row for row in lines if latest in (row.get("values") or {})), None)
        if first is not None:
            ref = first["values"][latest]["ref"]
            if chinese:
                parts.append(f"{{{{{ref}|period}}}}{{{{{ref}|name}}}}为{{{{{ref}}}}}。")
            else:
                parts.append(f"{{{{{ref}|name}}}} was {{{{{ref}}}}} " + ("for" if flow else "as at") + f" {{{{{ref}|period}}}}.")
        closing = next((row for row in evidence.get("supporting") or [] if row.get("period") == latest and float(row.get("value") or 0) != 0), None)
        if closing is not None:
            parts.append((f"{{{{{closing['ref']}|name}}}}为{{{{{closing['ref']}}}}}。" if chinese else f"{{{{{closing['ref']}|name}}}} was {{{{{closing['ref']}}}}}."))
        if not parts:
            return say(f"{key}: the page's evidence holds no figure for a band.", call("leave_section", section=key, why="the table holds no figure for the latest period"))
        return say(f"{key}: writing the band of the page.", call("write_section", section=key, paragraphs=[{"text": ("" if chinese else " ").join(parts), "role": "band"}]))

    # -- layout and handing over ---------------------------------------------------------------------------------------------------

    #: trial decks one report may take: the first, up to two after text was cut, one after anything added late
    max_previews = 4

    @staticmethod
    def _last_text(full: List[Dict[str, Any]], key: str) -> Optional[List[str]]:
        """The paragraphs (as written, with their handles) of the last write that replaced the section; None when something was appended since,
        or nothing readable wrote it."""
        for entry in reversed(tool_entries(full, "write_section")):
            args = entry.get("args") or {}
            if str(args.get("section") or "") != key or not (entry.get("result") or {}).get("ok") or not args.get("paragraphs"):
                continue
            if str(args.get("mode") or "replace") == "append":
                return None
            return [str(p.get("text") or "") for p in args["paragraphs"]]
        return None

    def _finish(self, view: List[Dict[str, Any]], full: List[Dict[str, Any]], states: Dict[str, str], kinds: Dict[str, str], chinese: bool) -> Dict[str, Any]:
        entries = [e for e in view if e.get("role") == "tool"]
        last_write = max((i for i, e in enumerate(entries) if e.get("tool") in ("write_section", "edit_paragraph", "leave_section") and (e.get("result") or {}).get("ok")),
                         default=-1)
        previews = [i for i, e in enumerate(entries) if e.get("tool") == "preview_report" and (e.get("result") or {}).get("ok")]
        submits = [e for e in entries if e.get("tool") == "submit_report"]
        if any(states.get(k) == "written" for k in states) and (not previews or (previews[-1] < last_write and len(previews) < self.max_previews)):
            return say("Everything in scope is dealt with: measuring the layout.", call("preview_report"))
        if previews and previews[-1] > last_write and len(previews) < self.max_previews:
            problems = entries[previews[-1]]["result"].get("problems") or []
            cuts = []
            for problem in problems:
                if problem.get("code") != "LAYOUT_OVERFLOW":
                    continue
                held = {str(row.get("section")): int(row.get("characters") or 0) for row in problem.get("in_slot") or []}
                texts: Dict[str, Optional[str]] = {}
                for key in problem.get("sections") or [problem.get("section")]:
                    if not key or kinds.get(key) != "account" or any(c["args"]["section"] == key for c in cuts):
                        continue
                    evidence = last_result(full, "get_account_evidence", account=key)
                    if evidence is None:
                        return say(f"{key} is in a slot that overflows: reading its evidence again to shorten it.", call("get_account_evidence", account=key))
                    short = self._account_text(key, evidence, chinese, short=True)
                    if short and self._last_text(full, key) != [short]:                       # not already cut to its first sentence
                        texts[key] = short
                # What it wrote plainly itself goes first, longest first, and only as much as the measured overage asks for (an account cut to its
                # first sentence loses about half its length). A section that holds more than its own plain paragraph (something looked further,
                # or a person typed there) is cut only when the plain ones were not enough: the next trial deck says so.
                plain = [key for key in texts if self._last_text(full, key) == [self._account_text(key, last_result(full, "get_account_evidence", account=key), chinese)]]
                need = 2.0 * 1.2 * float(problem.get("over_lines") or 0) * float(problem.get("characters_per_line") or 0)
                taken = 0.0
                for key in sorted(plain, key=lambda k: -held.get(k, 0)) or list(texts):
                    if need and taken >= need:
                        break
                    cuts.append(call("write_section", section=key, paragraphs=[{"text": texts[key]}], table="hide"))
                    taken += held.get(key, 0)
            if cuts:
                return say("The preview measured an overflow: keeping the first sentence of the longest plain accounts in that slot, as far as the measurement asks.", *cuts)
        if submits and not (submits[-1].get("result") or {}).get("accepted"):
            return say("Handing the report over as it is.", call("submit_report", leave_open=True,
                                                                 note="Written by the offline scripted analyst: the plainest paragraph the evidence supports per account."))
        return say("Handing the report over.", call("submit_report", note="Written by the offline scripted analyst: the plainest paragraph the evidence supports per account."))
