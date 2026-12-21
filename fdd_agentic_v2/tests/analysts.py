"""Scripted analysts for the behaviour tests: each stands in the model's place and decides its next tool call from what the tools answered.

None of them knows a cell address, a ref, a tenant or an amount beforehand. They read the evidence and the grid as the wire shows them and
take the next step from that, so the same analyst on a different version of the databook asks for different things and writes different
text. They are deliberately plain (a model reasons; these follow three or four rules each), and they are test code: nothing here ships in
the product or decides anything for it."""
from __future__ import annotations

import re
from typing import Any, Dict, Iterator, List, Optional, Tuple

from fdd_agentic.runtime.scripted import DemoAnalyst, call, say

Turn = Dict[str, Any]


def latest_of(evidence: Dict[str, Any]) -> str:
    return evidence["periods"][-1]["period"]


def total_ref(evidence: Dict[str, Any], period: Optional[str] = None) -> str:
    period = period or latest_of(evidence)
    return next(t["ref"] for t in evidence["totals"] if t["period"] == period)


def line_at(evidence: Dict[str, Any], name: str, period: Optional[str] = None) -> Dict[str, Any]:
    period = period or latest_of(evidence)
    return next(row["values"][period] for row in evidence["lines"] if row["line"].casefold() == name.casefold())


def balance_sentence(evidence: Dict[str, Any]) -> str:
    ref = total_ref(evidence)
    flow = evidence["statement"].startswith("income")
    return ("The amount was {{%s}} for {{%s|period}}." if flow else "The balance stood at {{%s}} as at {{%s|period}}.") % (ref, ref)


def _split(address: str) -> Tuple[str, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", address)
    return m.group(1), int(m.group(2))


def side_table(grid: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """The table of a grid that has a column headed Remark: its rows as (name, amount cell, amount, remark cell, remark) and its Total cell."""
    for row in grid.get("rows") or []:
        head = next((address for address, value in row["cells"].items() if value == "Remark"), None)
        if head is None:
            continue
        letter, top = _split(head)
        amount_col, name_col = chr(ord(letter) - 1), chr(ord(letter) - 2)
        rows, total = [], None
        for below in grid["rows"]:
            n = below["row"]
            if n <= top:
                continue
            name, amount = below["cells"].get(f"{name_col}{n}"), below["cells"].get(f"{amount_col}{n}")
            if name is None or not isinstance(amount, (int, float)):
                continue
            if str(name).strip().casefold() == "total":
                total = {"cell": f"{amount_col}{n}", "value": float(amount)}
                break
            rows.append({"name": str(name), "cell": f"{amount_col}{n}", "value": float(amount), "remark_cell": f"{letter}{n}",
                         "remark": below["cells"].get(f"{letter}{n}")})
        if rows and total:
            return {"rows": rows, "total": total, "range": f"{rows[0]['cell']}:{rows[-1]['cell']}"}
    return None


def receivables(account: str = "AR"):
    """One account, written the way its evidence asks for. When the evidence carries more notes than lines, the tab holds something beside the
    schedule: the analyst reads the tab, and if a table there adds up to a line of the account, pins it, and writes what the remarked row says.
    When the evidence is enough as it is, it writes from the evidence and looks nothing up."""
    def play(view: List[Dict[str, Any]]) -> Iterator[Turn]:
        (evidence,) = yield say(f"Reading {account}.", call("get_account_evidence", account=account))
        latest = latest_of(evidence)
        paragraphs: List[Dict[str, Any]] = [{"text": balance_sentence(evidence)}]
        notes = evidence.get("notes") or []
        if len(notes) > len(evidence["lines"]):
            (grid,) = yield say("The notes name things the lines do not show: reading the tab itself.",
                                call("read_cells", sheet=notes[0]["sheet"], cells="A1:R40"))
            table = side_table(grid) if grid.get("ok") else None
            whole = None
            if table:
                whole = next((row for row in evidence["lines"] if latest in row["values"]
                              and abs(float(row["values"][latest]["value"]) - table["total"]["value"]) < 0.5), None)
            if table and whole:
                (tie,) = yield say(f"A table beside the schedule adds up to {whole['line']}: pinning it against that line.",
                                   call("pin_evidence", sheet=grid["sheet"], cells=table["range"], total=True, period=latest,
                                        ties_to=whole["values"][latest]["ref"], label=f"{whole['line']} by counterparty", account=account))
                remarked = [row for row in table["rows"] if row["remark"]]
                if tie.get("ok") and (tie.get("tie") or {}).get("status") == "pass" and remarked:
                    row = remarked[0]
                    figure, words = yield say(f"The table ties. {row['name']} carries a remark: pinning its balance and the remark.",
                                              call("pin_evidence", sheet=grid["sheet"], cells=row["cell"], period=latest, label=row["name"], account=account),
                                              call("pin_evidence", sheet=grid["sheet"], cells=row["remark_cell"], what="text",
                                                   label=f"remark on {row['name']}", account=account))
                    if figure.get("ok") and words.get("ok"):
                        paragraphs.append({
                            "text": "%s of {{%s}} included {{%s}} due from %s, on which the databook remarks: \"%s\"." % (
                                whole["line"], whole["values"][latest]["ref"], figure["ref"], row["name"], str(row["remark"]).rstrip(".")),
                            "reason": {"status": "databook", "sources": [words["ref"]]}})
        yield say(f"Writing {account}.", call("write_section", section=account, paragraphs=paragraphs))
    return play


def unmatched_tabs(view: List[Dict[str, Any]]) -> Iterator[Turn]:
    """Two tabs no account rule describes. A tab whose title names a Financials line that has no tab is proposed as that line's schedule and kept
    only if Python finds it ties. A table in its own layout and its own unit is read, its total searched for among the accounts, pinned
    against the line it equals, and cited there."""
    book, accounts = yield say("Looking at the workbook and at what Python made of it.", call("book_map"), call("list_accounts"))
    orphans = [x["line"] for x in accounts.get("financials_lines_with_no_tab") or []]
    for tab in book["sheets"]:
        if "no Financials line was matched" not in tab["is"]:
            continue
        line = next((name for name in orphans if name.casefold() in str(tab.get("title") or "").casefold()), None)
        if line is None:
            continue
        (kept,) = yield say(f"The tab '{tab['sheet']}' is titled as the Financials line '{line}', which has no tab: proposing that reading.",
                            call("propose_mapping", sheet=tab["sheet"], financials_line=line, why="the tab's title names the line"))
        if kept.get("ok") and kept.get("kept"):
            (evidence,) = yield say("Python kept the mapping: reading the new account.", call("get_account_evidence", account=kept["account"]))
            yield say("Writing it.", call("write_section", section=kept["account"], paragraphs=[{"text": balance_sentence(evidence)}]))
    for tab in book["sheets"]:
        if not tab["is"].startswith("not read by Python") or "units" in tab:
            continue                                                          # a tab with no unit mark of its own: its unit has to be read from what it says
        (grid,) = yield say(f"'{tab['sheet']}' is not read by Python and states no unit mark: reading it.", call("read_cells", sheet=tab["sheet"], cells="A1:L40"))
        total_row = next((row for row in grid.get("rows") or [] if "Total" in row["cells"].values()), None)
        if total_row is None:
            continue
        address, value = [(a, v) for a, v in total_row["cells"].items() if isinstance(v, (int, float))][-1]
        unit = "yuan" if "amounts in CNY)" in str(tab.get("title") or "") else ""
        (hits,) = yield say(f"Its last total is {value:,.0f}: looking for the same amount among the accounts.",
                            call("search_workbook", number=value, unit=unit or "yuan"))
        hit = next((h for h in hits.get("hits") or [] if h["sheet"] != tab["sheet"] and h.get("row_label")), None)
        if hit is None:
            continue
        (evidence,) = yield say(f"The amount is on '{hit['sheet']}' as {hit['row_label']}: reading that account.",
                                call("get_account_evidence", account=hit["sheet"]))
        latest = latest_of(evidence)
        line = line_at(evidence, hit["row_label"], latest)
        (pin,) = yield say("Pinning the schedule's total against that line.",
                           call("pin_evidence", sheet=tab["sheet"], cells=address, unit=unit, period=latest, ties_to=f"{evidence['account']}:{line['ref']}",
                                label=f"{hit['row_label']} per the {tab['sheet'].lower()}", account=evidence["account"]))
        text = balance_sentence(evidence)
        if pin.get("ok") and (pin.get("tie") or {}).get("status") == "pass":
            text += " %s of {{%s}} agreed to the %s ({{%s}})." % (hit["row_label"], line["ref"], tab["sheet"].lower(), pin["ref"])
        yield say("Writing the account with what the schedule confirms.", call("write_section", section=evidence["account"], paragraphs=[{"text": text}]))


def cross_account(first: str = "OP", later: str = "Financial expenses"):
    """Writes `first` and the balance sheet's summary, then reads `later`. If a note of `later` names another account of the report, what it says
    belongs there too: the analyst goes back to that account, adds the paragraph with the note as its source, and writes the summary again."""
    def play(view: List[Dict[str, Any]]) -> Iterator[Turn]:
        accounts, evidence = yield say("Listing the accounts and reading the first.", call("list_accounts"), call("get_account_evidence", account=first))
        names = {row["deck_name"].casefold(): row["account"] for row in accounts["accounts"] if row.get("deck_name")}
        yield say(f"Writing {first}.", call("write_section", section=first, paragraphs=[{"text": balance_sentence(evidence)}]))
        band = "As at {{%s:%s|period}}, %s stood at {{%s:%s}}." % (first, total_ref(evidence), accounts_name(accounts, first), first, total_ref(evidence))
        yield say("Writing the summary of the balance sheet.", call("write_section", section="summary:BS", paragraphs=[{"text": band}]))
        (other,) = yield say(f"Reading {later}.", call("get_account_evidence", account=later))
        paragraphs = [{"text": balance_sentence(other)}]
        for note in other.get("notes") or []:
            target = next((key for name, key in names.items() if name in note["text"].casefold() and key != other["account"]), None)
            if target is None:
                continue
            (again,) = yield say(f"A note of {later} speaks of {target}, which is already written: reading it again.", call("read_report", section=target))
            (theirs,) = yield say(f"And its evidence, for the lines the note concerns.", call("get_account_evidence", account=target))
            said = note["text"].split("|", 1)[-1].strip()
            loan = next((row for row in theirs["lines"] if row["line"].casefold() in note["text"].casefold()), None)
            interest = next((row for row in theirs["lines"] if "interest" in row["line"].casefold()), None)
            latest = latest_of(theirs)
            if loan is None or interest is None or not again.get("ok"):
                continue
            source = f"{other['account']}:{note['ref']}"
            sentence = ("The %s of {{%s}} carries interest that is accrued and not paid: %s stood at {{%s}} as at {{%s|period}}. The databook's note reads: \"%s\"."
                        % (loan["line"].lower(), loan["values"][latest]["ref"], interest["line"].lower(), interest["values"][latest]["ref"],
                           interest["values"][latest]["ref"], said))
            yield say(f"Adding what the note says to {target}.",
                      call("write_section", section=target, mode="append", paragraphs=[{"text": sentence, "reason": {"status": "databook", "sources": [source]}}]))
            band = ("As at {{%s:%s|period}}, %s stood at {{%s:%s}}, of which {{%s:%s}} was a %s and {{%s:%s}} interest accrued on it."
                    % (target, total_ref(theirs), accounts_name(accounts, target), target, total_ref(theirs), target, loan["values"][latest]["ref"],
                       loan["line"].lower(), target, interest["values"][latest]["ref"]))
            yield say("The summary quoted that account: writing it again.", call("write_section", section="summary:BS", paragraphs=[{"text": band}]))
            paragraphs.append({"text": "The interest on the %s is charged here and accrued in %s." % (loan["line"].lower(), accounts_name(accounts, target)),
                               "reason": {"status": "databook", "sources": [note["ref"]]}})
        yield say(f"Writing {later}.", call("write_section", section=later, paragraphs=paragraphs))
    return play


def accounts_name(accounts: Dict[str, Any], key: str) -> str:
    name = next((row.get("deck_name") or row["account"] for row in accounts["accounts"] if row["account"] == key), key)
    return name[:1].lower() + name[1:]


def unexplained(account: str = "Cost"):
    """One account with a line that jumps. If the evidence gives the line a note, the analyst writes the note as the reason. If it gives none, it
    searches the workbook for the words and for the amount, reads what it finds, cites nothing that is about another period or another thing, and
    writes the figures with the question left open for the person who reviews."""
    def play(view: List[Dict[str, Any]]) -> Iterator[Turn]:
        (evidence,) = yield say(f"Reading {account}.", call("get_account_evidence", account=account))
        periods = [p["period"] for p in evidence["periods"]]
        latest, before = periods[-1], periods[-2]

        def share(row: Dict[str, Any], period: str) -> float:
            months = next((p.get("months") or 12.0 for p in evidence["periods"] if p["period"] == period), 12.0)
            return float(row["values"][period]["value"]) / float(months)

        jumper = max(evidence["lines"], key=lambda row: share(row, latest) / max(share(row, before), 1e-9))
        now, then = jumper["values"][latest], jumper["values"][before]
        text = balance_sentence(evidence) + " %s amounted to {{%s}} for {{%s|period}}, against {{%s}} for {{%s|period}}." % (
            jumper["line"], now["ref"], now["ref"], then["ref"], then["ref"])
        note = next((n for n in evidence.get("notes") or [] if jumper["line"].casefold() in n["text"].casefold()), None)
        if note is not None:
            said = note["text"].split("|", 1)[-1].strip()
            yield say("The databook explains the line itself: writing it with that note as the source.",
                      call("write_section", section=account, paragraphs=[{"text": text}, {"text": "The databook's remark on the line reads: \"%s\"." % said.rstrip("."),
                                                                                           "reason": {"status": "databook", "sources": [note["ref"]]}}]))
            return
        words = jumper["line"].split()[0]
        (by_words,) = yield say(f"No note explains {jumper['line']}: searching the workbook for it.", call("search_workbook", query=words))
        gap = float(now["value"]) - float(then["value"])
        (by_amount,) = yield say(f"And for the size of the change ({gap:,.0f}).", call("search_workbook", number=gap, unit="thousand"))
        found: List[str] = []
        for hit in by_amount.get("hits") or []:
            (cells,) = yield say(f"The amount is on '{hit['sheet']}' ({hit.get('row_label')}): reading around it.",
                                 call("read_cells", sheet=hit["sheet"], row=_split(hit["cell"])[1], around=4))
            title = " ".join(str(v) for row in cells.get("rows") or [] for v in row["cells"].values() if isinstance(v, str))
            found.append(f"{hit['sheet']} {hit['cell']} ({hit.get('row_label')}): {'a budget, not a cost of the period' if 'budget' in title.casefold() else 'no remark beside it'}")
        opened = ("The databook gives no reason for the level of %s in the latest period. Looked at: %s. To ask management."
                  % (jumper["line"].lower(), "; ".join(found) or f"{by_words.get('total', 0)} cell(s) naming it, none with a remark"))
        yield say("Nothing in the workbook says why: writing the figures and leaving the question open.",
                  call("write_section", section=account, paragraphs=[{"text": text}], open_items=[opened]))
    return play


def then_submit(play: Any, note: str = "Scripted test analyst: the sections it was asked about are written; the rest is left as it is."):
    """`play`, then the report handed over as it stands."""
    def whole(view: List[Dict[str, Any]]) -> Iterator[Turn]:
        yield from play(view)
        yield say("Handing over what is written.", call("submit_report", leave_open=True, note=note))
    return whole


def bridge_reasons(view: List[Dict[str, Any]]) -> Iterator[Turn]:
    """For each item of the QoE and NAV pages that the databook gives no remark for, the analyst's own reading, said to be one."""
    for page in ("QoE", "NAV"):
        (evidence,) = yield say(f"{page}: which items have no reason on the page.", call("get_account_evidence", account=page))
        if not evidence.get("ok", True) or not evidence.get("page_items"):
            continue
        bare = [row["item"] for row in evidence["page_items"] if not row.get("databook_remark")]
        if bare:
            yield say(f"{page}: {len(bare)} item(s) with no remark in the databook; writing how they are read, as a reading.",
                      call("write_section", section=page, mode="append", paragraphs=[
                          {"text": "Taken as the databook presents it; the databook states no reason for the item.", "role": "item", "item": item,
                           "reason": {"status": "inference"}} for item in bare]))


class BeforeSubmit:
    """`policy` writes the report; when it is about to hand it over, `play` takes the turns it wants, and `policy` then finishes on the report
    as it has become (so it measures the layout again when something was added)."""

    def __init__(self, policy: Any, play: Any, name: str = "test-script"):
        self.policy, self.play, self.name = policy, play, name
        self._stage = 0
        self._gen: Optional[Iterator[Turn]] = None

    def __call__(self, view: List[Dict[str, Any]], tools: List[str]) -> Turn:
        from tests.support import results_of_last_turn
        if self._stage == 0:
            answer = self.policy(view, tools)
            if not any(c.get("tool") == "submit_report" for c in answer.get("calls") or []):
                return answer
            self._stage, self._gen = 1, self.play(view)
            try:
                return next(self._gen)
            except StopIteration:
                self._stage = 2
                return answer
        if self._stage == 1:
            try:
                return self._gen.send(results_of_last_turn(view))            # type: ignore[union-attr]
            except StopIteration:
                self._stage = 2
        return self.policy(view, tools)


class Verbose(DemoAnalyst):
    """The demo analyst, writing far too much for the page on its first pass (the same sentence `times` over); what it does once the preview says
    so is the demo analyst's own reaction to the layout result."""

    name = "verbose-analyst"
    times = 30

    def _account_text(self, key: str, evidence: Dict[str, Any], chinese: bool, *, plain: bool = False, short: bool = False) -> Optional[str]:
        text = DemoAnalyst._account_text(key, evidence, chinese, plain=plain, short=True)
        if text is None or plain or short or str(evidence.get("statement") or "").startswith("income"):
            return text
        return ("" if chinese else " ").join([text] * self.times)
