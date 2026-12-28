"""ACCEPTANCE C, the workbook's side: what of a databook is this report's (2026-12-22, two scope reviews and a real databook of three companies).

The judgement is made once (fdd_utils/workbook/scope.py) and every reader works from it, so it is asked that way here: a databook with words
hidden in a dozen places, everything an agent can be handed of it gathered, and each hidden word looked for in all of it. Beside each hidden word
stands one the sheet shows, which has to be there, so that a reader that drops everything fails too. The same for the tables of other companies."""
from __future__ import annotations

import ast
import json
import unittest
import zipfile
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from typing import Any, Dict, List, Sequence, Tuple
from unittest import mock

from fdd_utils import product
from fdd_utils.demo.databook import ENTITY, OTHER_ENTITY, UNIT, _inject
from fdd_utils.runtime.brief import task_text
from fdd_utils.runtime.scripted import DemoAnalyst
from fdd_utils.sources import explore
from fdd_utils.ui.record import Record

from tests import analysts as A
from tests.left_out import left_out, sent
from tests.support import OfflineCase, Script, call, deck_tables, deck_text, hide, say

ACCOUNT_TABS = ("Cash", "AR", "OR", "IP", "AP", "OP", "Loans", "Sales", "Cost", "G&A expenses", "Financial expenses")


class Case(OfflineCase):
    def evidence(self, s: Any, account: str) -> Dict[str, Any]:
        result = self.tool(s, "get_account_evidence", account=account, lines=60)
        self.assertTrue(result["ok"], result)
        return result

    def figures(self, s: Any) -> Dict[str, Any]:
        """{account: its totals and lines, by period}, without the refs: what two readings of one account are compared by."""
        out = {}
        for account in s.source.contracts:
            e = self.evidence(s, account)
            out[account] = ({t["period"]: t["value"] for t in e["totals"]}, {x["line"]: {p: v["value"] for p, v in x["values"].items()} for x in e["lines"]},
                            [(p["period"], p["financials_tie"], p["detail_adds_up"]) for p in e["periods"]])
        return out

    def findings(self, s: Any) -> List[Dict[str, Any]]:
        return product.export_report(s, str(self.tmp / "deck.pptx"))["delivery"]["findings"]

    def handed(self, s: Any, words: Sequence[str] = (), pins: Sequence[Tuple[str, str, str]] = ()) -> Dict[str, str]:
        """{where: text}: everything an agent can be handed of a databook. The task, every tool that reads, asked of every account and every
        sheet, a search for each of `words`, each of `pins` (sheet, cell, unit); and what those answers are cut from, the digest and the accounts'
        evidence."""
        out = {"task": task_text(s), "digest": json.dumps(s.source.digest, ensure_ascii=False, default=str)}

        def ask(name: str, **args: Any) -> None:
            out[f"{name} {list(args.values())}"] = json.dumps(self.tool(s, name, **args), ensure_ascii=False)
        for name in ("book_map", "list_accounts", "check_report", "preview_report"):
            ask(name)
        for account, contract in s.source.contracts.items():
            ask("get_account_evidence", account=account, lines=60)
            out[f"contract {account}"] = json.dumps([contract.facts, contract.derived, contract.notes, contract.issues], ensure_ascii=False, default=str)
        for sheet in explore.visible(s.source):
            ask("read_cells", sheet=sheet, cells="A1:Z70", max_cells=2000, formulas=True)
        for word in words:
            ask("search_workbook", query=word, include_financials=True, max_hits=60)
        for sheet, cell, unit in pins:                                         # a figure the sheet shows: found by its amount, and pinned
            row, col = explore.parse_a1(cell)[0], explore.parse_a1(cell)[2]
            ask("search_workbook", number=float(explore.frames(s.source)[sheet].iat[row, col]), unit=unit, sheet=sheet)
            ask("pin_evidence", sheet=sheet, cells=cell, unit=unit)
        return out


# -- what a sheet hides ----------------------------------------------------------------------------------------------------------------

#: (what it is, sheet, the hidden cell, what the sheet hides, a cell of the same table that it shows)
PLACES = (
    ("the title over a table", "Capex plan", "B2", {"rows": [2]}, "B5"),
    ("the label beside a visible figure", "Group deposits", "B4", {"cols": "B"}, "D4"),
    ("the first column of a list", "Lease schedule", "B5", {"cols": "B"}, "C5"),
    ("the header over a visible figure", "Lease schedule", "H4", {"rows": [4]}, "C6"),
    ("the header of an account's remarks", "OR", "L3", {"rows": [3]}, "L5"),
    ("a line of an account's schedule", "OP", "B7", {"rows": [7]}, "B6"),
    ("the remark on a hidden line", "OP", "L7", {"rows": [7]}, "L6"),
    ("an account's remarks", "Cost", "L7", {"cols": "L"}, "B7"),
    ("a text under an account's schedule", "G&A expenses", "B12", {"rows": [12]}, "B13"),
    ("a row of a table beside the schedule", "AR", "N14", {"rows": [14]}, "N15"),
    ("the remark on that row", "AR", "P14", {"rows": [14]}, "P15"),
    ("the remarks of the QoE table", "QoE", "G6", {"cols": "G"}, "B6"),
    ("an item of the QoE table", "QoE", "B9", {"rows": [9]}, "B13"),
    ("the remarks of the NAV table", "NAV", "E6", {"cols": "E"}, "B6"),
    ("a line of the statements that has no schedule", "Financials", "B23", {"rows": [23]}, "B24"),
)


#: The operating costs as many statements write them: negative there, and positive on their own tab.
COSTS_NEGATIVE = {("Financials", f"{column}33"): -amount for column, amount in zip("CDEFGH", (6920, 7045, 6055) * 2)}


def word(kind: str, number: int) -> str:
    return f"{kind}{chr(65 + number)}WORD"


class Hidden(Case):
    """The second review of 2026-12-22: hidden text came back as a sheet's title, as the label beside a visible figure, as an account's note."""

    entity = ENTITY

    def book_of_places(self) -> str:
        from openpyxl import load_workbook
        plain = load_workbook(self.book("plain.xlsx", other_entity=True))
        edits: Dict[Tuple[str, str], Any] = {}
        for i, (_what, sheet, cell, _hides, beside) in enumerate(PLACES):
            for at, kind in ((cell, "HIDDEN"), (beside, "SHOWN")):
                was = edits.get((sheet, at), plain[sheet][at].value)
                edits[(sheet, at)] = f"{word(kind, i)} {was or 'as noted'}"         # first: a long title is shown cut
        plain.close()
        path = self.book("databook.xlsx", other_entity=True, edits=edits)
        for _what, sheet, _cell, hides, _beside in PLACES:
            hide(path, sheet, **hides)
        return path

    def test_no_answer_holds_a_word_the_sheet_hides_and_each_holds_the_one_beside_it(self):
        s = self.session(self.book_of_places())
        self.assertEqual(sorted(k for k in s.source.contracts if k.startswith("__")), ["__NAV__", "__QoE__"])
        said = self.handed(s, words=[word(kind, i) for i in range(len(PLACES)) for kind in ("HIDDEN", "SHOWN")],
                           pins=[("Group deposits", "C4", "thousand"), ("Lease schedule", "H5", "yuan"), ("AR", "O15", "thousand"), ("Cost", "I7", "thousand")])
        for i, (what, sheet, cell, _hides, beside) in enumerate(PLACES):
            with self.subTest(what, sheet=sheet):
                self.assertEqual([where for where, text in said.items() if word("HIDDEN", i) in text], [], f"{sheet}!{cell} was handed over")
                self.assertTrue([where for where, text in said.items() if word("SHOWN", i) in text and not where.startswith("search")], f"{sheet}!{beside} was not")

    def test_the_deck_shows_a_hidden_row_only_where_a_total_adds_it_and_the_delivery_says_so(self):
        s = self.session(self.book_of_places())
        out = product.export_report(s, str(self.tmp / "deck.pptx"))
        hidden = {word("HIDDEN", i): sheet for i, (_what, sheet, *_more) in enumerate(PLACES)}
        prose = " ".join(line for slide in deck_text(out["deck"]) for line in slide)
        self.assertEqual([w for w in hidden if w in prose], [])
        tables = json.dumps(deck_tables(out["deck"]), ensure_ascii=False)
        self.assertEqual(sorted(hidden[w] for w in hidden if w in tables), ["Financials", "QoE"])      # the statements, and the QoE item its subtotal adds up
        said = {f["code"]: f for f in out["delivery"]["findings"]}
        self.assertIn("row 23", said["STATEMENTS_HIDE_CELLS"]["message"])
        self.assertIn("row 9 of 'QoE'", said["BRIDGE_HIDDEN_ROWS"]["message"])
        self.assertIn("Capex plan: row 2 hidden on the sheet", said["LEFT_OUT_OF_THE_READING"]["message"])
        self.assertEqual((said["HIDDEN_ROWS"]["account"], "row 7" in said["HIDDEN_ROWS"]["message"]), ("OP", True))
        self.assertEqual({said[c]["severity"] for c in ("STATEMENTS_HIDE_CELLS", "BRIDGE_HIDDEN_ROWS", "LEFT_OUT_OF_THE_READING", "HIDDEN_ROWS")}, {"info"})

    def test_a_company_named_only_on_hidden_rows_is_told_to_nobody(self):
        """The titles say whose the tables are, hidden or not. With no name typed the agent was told the one it read there (the third review)."""
        path = self.book(bridges=False, extras=False, edits=titled("HIDDENNAME Storage", *ACCOUNT_TABS))
        self.assertIn("HIDDENNAME", task_text(self.session(path, entity="", include_bridges=False)))
        for tab in ACCOUNT_TABS:
            hide(path, tab, rows=[2])
        s = self.session(path, entity="", include_bridges=False)
        self.assertEqual((set(s.source.contracts), s.source.read_as), (set(ACCOUNT_TABS), ""))
        self.assertEqual([where for where, text in self.handed(s, words=["HIDDENNAME"]).items() if "HIDDENNAME" in text], [])
        names = product.names_in(path)
        self.assertEqual(([c["shown"] for c in names["names"]], names["company"], names["suggested"]), ([False], "", ""))      # listed for the person, offered as nothing

    # -- a row of an account's own schedule --------------------------------------------------------------------------------------------

    def two(self, *rows: int, sheet: str = "AR", **more: Any) -> Tuple[Any, Any]:
        """The same databook read as it is, and with rows of `sheet` hidden."""
        return (self.session(self.book("plain.xlsx", bridges=False, **more), include_bridges=False),
                self.session(hide(self.book("databook.xlsx", bridges=False, **more), sheet, rows=rows), include_bridges=False))

    def test_a_line_the_sheet_hides_counts_in_the_total_and_is_no_line(self):
        """Excel's total counts it, so the account's does, and both checks with it. What it is, the agent is not told: no name, no figure, no ref."""
        plain, hidden = self.two(6, sheet="OP")                                # the shareholder loan, and the remark beside it
        a, b = self.figures(plain)["OP"], self.figures(hidden)["OP"]
        self.assertEqual((a[0], a[2]), (b[0], b[2]))
        self.assertEqual({p[1:] for p in b[2]}, {("pass", "pass")})
        self.assertEqual({name: v for name, v in a[1].items() if name != "Shareholder loan"}, b[1])
        contract = hidden.source.contracts["OP"]
        self.assertFalse([f for f in contract.facts if f.get("row") == 5])
        self.assertFalse([n for n in contract.notes if "Borrowed from" in str(n["text"])])
        self.assertEqual([i["code"] for i in contract.issues], ["HIDDEN_ROWS"])
        self.assertTrue(any("row 6" in issue for issue in self.evidence(hidden, "OP")["issues"]))

    def test_a_breakdown_whose_rows_shown_do_not_add_up_is_not_drawn(self):
        """The deck's breakdown of an account is made of its schedule's own lines. With one of them hidden it would not come to the total under it."""
        lines = {("OP", f"B{row}"): f"{name}公司" for row, name in zip(range(5, 10), "甲乙丙丁戊")}
        nil = {("OP", f"{c}8"): 0 for c in "CDEFGHIJK"} | {("OP", "H10"): 0, ("OP", "K10"): 36575, ("Financials", "H16"): 36575}
        tables = []
        for name, edits, rows in (("shown.xlsx", lines, []), ("hidden.xlsx", lines, [7]), ("nil.xlsx", lines | nil, [8])):       # as it is; a line hidden; one that holds nothing
            s = self.session(hide(self.book(name, bridges=False, edits=edits), "OP", rows=rows), include_bridges=False)
            tables.append(next(r.get("breakdown_table", "none")[:6] for r in self.tool(s, "list_accounts")["accounts"] if r["account"] == "OP"))
        self.assertEqual(tables, ["5 rows", "none", "4 rows"])

    def test_a_table_beside_the_schedule_keeps_the_rows_shown(self):
        """The third review: two rows hidden through it, and the whole table was no evidence any more. Where a table is, the whole sheet says; what it says
        is read from what the sheet shows."""
        regions = {("AR", at): value for at, value in {"S3": "Receivables by region", "S4": UNIT, "T4": "30 September 2024", "S5": "North", "T5": 1500.5, "S6": "East", "T6": 1199.5,
                                                       "S7": "South", "T7": 900.2, "S8": "West", "T8": 699.8, "S9": "Centre", "T9": 420.4, "S10": "Total", "T10": 4720.4}.items()}
        lines = [{(f["line"], f["value"]) for f in s.source.contracts["AR"].facts if f.get("table_title") == "Receivables by region"} for s in self.two(6, 7, edits=regions)]
        self.assertEqual(({name for name, _v in lines[0]}, lines[0] - lines[1]), ({"North", "East", "South", "West", "Centre", "Total"}, {x for x in lines[0] if x[0] in ("East", "South")}))

    def test_a_hidden_line_of_no_amount_is_no_matter(self):
        nothing = {("OR", f"{c}7"): 0 for c in "CDEFGHIJK"}
        _plain, hidden = self.two(7, sheet="OR", edits=nothing)
        contract = hidden.source.contracts["OR"]
        self.assertNotIn("HIDDEN_ROWS", [i["code"] for i in contract.issues])
        self.assertFalse([f for f in contract.facts if f.get("row") == 6])

    def test_a_hidden_total_row_leaves_the_financials_figure(self):
        for sheet, row in (("AR", 7), ("Cost", 9)):
            plain, hidden = self.two(row, sheet=sheet, edits=COSTS_NEGATIVE)
            self.assertEqual(self.figures(plain)[sheet], self.figures(hidden)[sheet])
            self.assertFalse([f for f in hidden.source.contracts[sheet].facts if f.get("row") == row - 1])

    def test_a_period_in_a_hidden_column_is_the_financials_total_and_no_line(self):
        """The column is not read. Left at that, the period before it passed for the account's latest, in a report on a later date."""
        plain = self.figures(self.session(self.book("plain.xlsx", bridges=False, edits=COSTS_NEGATIVE), include_bridges=False))
        path = self.book("databook.xlsx", bridges=False, edits=COSTS_NEGATIVE)
        for sheet in ("AR", "Cost", "Loans"):
            hide(path, sheet, cols="K")
        s = self.session(path, include_bridges=False)
        said = self.figures(s)
        for account in ("AR", "Cost"):
            latest = s.source.contracts[account].periods[-1]
            self.assertEqual((said[account][0], latest[:7]), (plain[account][0], "2024-09"))                              # the same totals, of the same sign
            self.assertEqual(said[account][2], [*plain[account][2][:2], (latest, "missing", "not_checkable")])
            self.assertEqual(said[account][1], {line: {p: v for p, v in values.items() if p != latest} for line, values in plain[account][1].items()})
            self.assertTrue(any("2024-09-30 (column K)" in issue for issue in self.evidence(s, account)["issues"]))
        self.assertEqual(list(said["Loans"][0]), ["2022-12-31", "2023-12-31"])                                           # no line of the statement is matched to it
        self.assertTrue(any("nothing gives its total" in issue for issue in self.evidence(s, "Loans")["issues"]))
        self.assertEqual(said["Cash"], plain["Cash"])
        self.assertEqual({f["account"] for f in self.findings(s) if f["code"] == "HIDDEN_COLUMNS"}, {"AR", "Cost"})

    def test_the_months_hidden_under_a_year_are_no_matter(self):
        """A schedule often has its months in a folded group. The Financials have none of them, so the report is on none of them."""
        months = {("Cash", f"{column}{row}"): value for month, column in enumerate("NOPQRSTUVWXY", start=1)
                  for row, value in ((3, "Indicative adjusted"), (4, datetime(2023, month, 28)), (5, 11.0 * month), (6, 7.0 * month), (7, 18.0 * month))}
        plain = self.session(self.book("plain.xlsx", bridges=False), include_bridges=False)
        path = self.book("databook.xlsx", bridges=False, edits=months)
        self.assertEqual(len(self.session(path, include_bridges=False).source.contracts["Cash"].periods), 3 + 12)
        for column in "NOPQRSTUVWXY":
            hide(path, "Cash", cols=column)
        s = self.session(path, include_bridges=False)
        self.assertEqual(self.figures(s)["Cash"], self.figures(plain)["Cash"])
        self.assertEqual(s.source.contracts["Cash"].issues, plain.source.contracts["Cash"].issues)

    def test_the_columns_shown_keep_the_stage_written_over_a_hidden_one(self):
        """A stage is written once, over the first of its columns. With that one hidden, the columns beside it were read as the stage before."""
        plain = self.figures(self.session(self.book("plain.xlsx", bridges=False), include_bridges=False))["AR"]
        s = self.session(hide(self.book("databook.xlsx", bridges=False), "AR", cols="I"), include_bridges=False)
        said = self.figures(s)["AR"]
        self.assertEqual((said[0], said[2]), (plain[0], [("2022-12-31", "missing", "not_checkable"), *plain[2][1:]]))
        hits = {h["cell"]: h.get("stage") for h in self.tool(s, "search_workbook", number=3460, unit="thousand", sheet="AR")["hits"]}
        self.assertEqual(hits, {"K7": "Indicative adjusted"})
        headers = self.tool(s, "read_cells", sheet="AR", cells="H3:K7")["column_headers_python_read"]
        self.assertEqual({c: headers.get(c) for c in "HIJK"}, {"H": "2024-09-30 (Indicative adjustment)", "I": None, "J": "2023-12-31 (Indicative adjusted)", "K": "2024-09-30 (Indicative adjusted)"})

    def test_a_hidden_header_row_still_says_what_the_columns_are(self):
        """The stages and the dates of a schedule are written on two rows, and a workbook can hide one of them: what a column is, is no text of the sheet."""
        plain, hidden = self.two(3, 4)
        self.assertEqual(self.figures(plain)["AR"], self.figures(hidden)["AR"])

    # -- the bridge pages ----------------------------------------------------------------------------------------------------------

    def test_a_tax_sentence_names_no_line_the_sheet_hides(self):
        """The page's own sentence under a tax item names the lines it adds up from. The taxes left when one is hidden would pass for all of them."""
        edits = {("NAV", "B10"): "Tax risk exposure", ("NAV", "D10"): "=SUM(D11:D11)", ("NAV", "B11"): "Property tax", ("NAV", "D11"): -300.0}
        said = []
        for name, rows in (("shown.xlsx", []), ("hidden.xlsx", [11])):
            path = self.book(name, edits=edits)
            with zipfile.ZipFile(path) as z:
                sheets = len([n for n in z.namelist() if n.startswith("xl/worksheets/sheet")])
            _inject(path, {sheets: {"D10": -300.0}})
            s = self.session(hide(path, "NAV", rows=rows))
            said.append([i.get("the_page_prints") or i.get("databook_remark", "") for i in self.evidence(s, "__NAV__")["page_items"] if "Tax risk" in str(i["item"])])
        self.assertIn("Property tax", said[0][0])
        self.assertEqual(said[1], ["During the due diligence period the target company had a tax exposure; see the key tax findings."])

    def test_the_page_does_not_open_with_a_line_the_sheet_hides(self):
        """The NAV page opens with the figure it starts from, the one it ends at and the adjustments between, said by Python."""
        said = {}
        for hidden in ((), (4,), (6,)):
            s = self.session(hide(self.book(f"nav{len(said)}.xlsx"), "NAV", rows=hidden))
            deck = deck_text(product.export_report(s, str(self.tmp / f"nav{len(said)}.pptx"))["deck"])
            said[hidden] = [" ".join(slide) for slide in deck if any("net assets" in line for line in slide)][-1]
        self.assertIn("the net assets of the management accounts were 42,373", said[()])
        self.assertIn("the adjustments we identified are: 1) Provision for receivables", said[()])
        self.assertNotIn("the net assets of the management accounts", said[(4,)])
        self.assertNotIn("42,373", said[(4,)])
        self.assertNotIn("Provision for receivables", said[(6,)])

    def test_reading_the_workbook_again_does_not_say_everything_twice(self):
        s = self.session(hide(self.book(), "QoE", rows=[9]))
        before = list(s.bridge_notes)
        self.assertEqual([n["code"] for n in before], ["BRIDGE_HIDDEN_ROWS"])
        s.reload()
        self.assertEqual(s.bridge_notes, before)


class Marks(Case):
    """How a file says that a row or a column is not shown. What cannot be read stops the reading: a hidden row would pass for a shown one."""

    def rewritten(self, change: Any) -> str:
        path = self.book("marks.xlsx", bridges=False, extras=False)
        with zipfile.ZipFile(path) as z:
            members = {name: z.read(name) for name in z.namelist()}
        change(members)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in members.items():
                z.writestr(name, data)
        return path

    def test_every_way_of_writing_it_is_read(self):
        from fdd_utils.workbook.visibility import hidden_cells
        path = self.book("marks.xlsx", bridges=False, extras=False)
        for sheet, more, mark in (("Cash", {"rows": [5]}, {"hidden": "1"}), ("AR", {"rows": [5]}, {"hidden": "true"}), ("OR", {"rows": [5]}, {"ht": "0", "customHeight": "1"}),
                                  ("IP", {"cols": "D"}, {"hidden": "true"}), ("AP", {"cols": "D"}, {"width": "0", "customWidth": "1"})):
            hide(path, sheet, **more, **mark)
        s = self.session(path, include_bridges=False)
        for sheet, row, col in (("Cash", 4, None), ("AR", 4, None), ("OR", 4, None), ("IP", None, 3), ("AP", None, 3)):
            rows, cols = explore.hidden(s.source, sheet)
            self.assertEqual((sorted(rows), sorted(cols)), ([row] if row is not None else [], [col] if col is not None else []), sheet)
        self.assertEqual(set(hidden_cells(path)), {"Financials", *ACCOUNT_TABS})

    def test_a_prefix_a_quote_and_a_default_of_hidden_rows_change_nothing(self):
        """Excel writes the main namespace without a prefix; other programs write one, and a hyphen in it was enough to miss every mark. A default of
        hidden rows (zeroHeight) is about the rows the file does not write: the ones it writes are shown unless they say otherwise."""
        def change(members: Dict[str, bytes]) -> None:
            from lxml import etree
            name = "xl/worksheets/sheet3.xml"                                  # AR
            tree = etree.fromstring(members[name])
            ns = tree.nsmap[None]
            again = etree.Element(f"{{{ns}}}worksheet", nsmap={"x-1": ns})
            for child in tree:
                again.append(child)
            for row in again.iter(f"{{{ns}}}row"):
                if row.get("r") == "6":
                    row.set("hidden", "1")
            again.find(f"{{{ns}}}sheetFormatPr").set("zeroHeight", "1")
            etree.cleanup_namespaces(again, top_nsmap={"x-1": ns})
            text = etree.tostring(again).decode("utf-8").replace('hidden="1"', "hidden='1'")
            assert "<x-1:row" in text and "hidden='1'" in text and "zeroHeight" in text
            members[name] = text.encode("utf-8")
        s = self.session(self.rewritten(change), include_bridges=False)
        self.assertEqual(explore.hidden(s.source, "AR"), (frozenset({5}), frozenset()))
        self.assertEqual(list(self.figures(s)["AR"][1]), ["Third-party receivables"])

    def test_marks_that_cannot_be_read_stop_the_reading_with_a_sentence(self):
        from fdd_utils.workbook import visibility
        path = self.book("unread.xlsx", bridges=False, extras=False, edits={("AR", "L5"): "a workbook no other test reads"})
        with mock.patch.object(visibility, "_marks", side_effect=ValueError("not a sheet"), create=True), self.assertRaises(product.ProductError) as stopped:
            self.session(path, include_bridges=False)
        self.assertIn("Open it in Excel and save it again", str(stopped.exception))
        self.assertNotIn("HiddenMarksError", str(stopped.exception))


class Formulas(Case):
    """A formula with no value stored for it, lower or further right than the last value: 'outside the sheet' until the second review."""

    def path(self) -> str:
        from openpyxl import load_workbook
        path = self.book(bridges=False)
        book = load_workbook(path)
        book["AR"]["C40"], book["AR"]["C41"], book["AR"]["W5"] = "=SUM(C5:C6)", "=C40*2", "=C5"
        book.save(path)
        book.close()
        return hide(path, "AR", rows=[41])

    def test_it_is_read_with_no_value_and_one_on_a_hidden_row_is_not(self):
        s = self.session(self.path(), include_bridges=False)
        read = self.tool(s, "read_cells", sheet="AR", cells="B38:D45", formulas=True)
        self.assertTrue(read["ok"], read)
        self.assertEqual((read["formulas"], read["no_stored_value"]), ({"C40": "=SUM(C5:C6)"}, ["C40"]))
        self.assertIn("row 41", read["hidden"])
        self.assertNotIn("C40*2", json.dumps(read))
        self.assertEqual(self.tool(s, "read_cells", sheet="AR", cells="W5", formulas=True)["formulas"], {"W5": "=C5"})
        plain = self.tool(s, "read_cells", sheet="AR", cells="C40")
        self.refused(plain, "EMPTY_RANGE")
        self.assertIn("formulas: true", plain["error"]["message"])
        self.assertIn("outside the sheet", self.tool(s, "read_cells", sheet="AR", cells="C60:D70", formulas=True)["error"]["message"])

    def test_one_in_another_companys_table_is_not_read(self):
        """It holds no value, so it was no cell of anybody's, and its words were handed over from the middle of a sister company's table."""
        from openpyxl import load_workbook
        path = self.book(bridges=False, other_entity=True)
        book = load_workbook(path)
        book["Group deposits"]["D9"], book["Group deposits"]["E4"] = '="SISTERFORMULA one"', '="OWNFORMULA one"'
        only, plain = book.create_sheet("Debts"), book.create_sheet("Plain")
        for row in ([f"Debts - {OTHER_ENTITY}"], ["Item", "2024-09-30"], ["Amount", 1000.0], [None, None, '="SISTERFORMULA two"']):
            only.append(row)
        plain.append(["Item", 5.0])
        plain["H40"] = '="OWNFORMULA two"'                                     # far from anything, on a sheet that is titled for nobody
        book.save(path)
        book.close()
        s = self.session(path, entity=ENTITY, include_bridges=False)
        read = json.dumps([self.tool(s, "read_cells", sheet=sheet, cells=cells, formulas=True) for sheet, cells in
                           (("Group deposits", "A1:H12"), ("Debts", "A1:H12"), ("Debts", "C4"), ("Plain", "A1:H40"))])
        self.assertEqual([w in read for w in ("SISTERFORMULA", "OWNFORMULA one", "OWNFORMULA two")], [False, True, True])


# -- whose the tables are --------------------------------------------------------------------------------------------------------------------

def titled(company: str, *tabs: str, first: bool = False) -> Dict[Tuple[str, str], str]:
    """The edits that title these account tabs for `company`, or with it `first`: "<company> - Accounts receivable"."""
    from fdd_utils.demo.databook import _figures
    names = {name: tab["title"] for name, tab in _figures(0)["tabs"].items()}
    return {(tab, "B2"): (f"{company} - {names[tab]}" if first else f"{names[tab]} - {company}") if company else names[tab] for tab in tabs}


STATEMENT_TITLES = {("Financials", "B2"): "Indicative adjusted balance sheet", ("Financials", "B29"): "Indicative adjusted income statement"}


def statements(name: str) -> Dict[Tuple[str, str], str]:
    return {at: f"{title} - {name}" for at, title in STATEMENT_TITLES.items()}


class WhichCompany(Case):
    """Whose the tables are is settled once, for the whole workbook, before anything is read, and by a person wherever the workbook leaves it open.
    One report had been made of three companies' accounts. Python then chose among several by the number of tables, by the totals, by a word of the name
    typed, and the third review the same day had a workbook for each on which it read another company's: that is a suggestion now."""

    def read(self, entity: str, edits: Dict[Tuple[str, str], Any], own: Any = None, **more: Any) -> Any:
        return self.session(self.book(bridges=False, edits=edits, **more), entity=entity, include_bridges=False, **({} if own is None else {"own": own}))

    def asked(self, entity: str, edits: Dict[Tuple[str, str], Any], **more: Any) -> str:
        """What the person is told when the reading stops to ask."""
        with self.assertRaises(product.ProductError) as stopped:
            self.read(entity, edits, **more)
        said = str(stopped.exception)
        self.assertIn("--own NAME", said)
        self.assertNotIn("EntityError", said)
        return said

    def left(self, s: Any) -> Dict[str, str]:
        return {r["sheet"]: r["left_out"] for r in self.tool(s, "book_map")["sheets"] if r.get("left_out")}

    def test_a_workbook_of_two_companies_is_asked_about_and_read_as_the_person_says(self):
        """Twelve of its tables are the one company's and one is the other's. It is still for the person to say."""
        said = self.asked("", {}, other_entity=True)
        self.assertTrue(f"{OTHER_ENTITY} (Group deposits)" in said and f"point to {ENTITY}" in said, said)
        for answer in ({"entity": ENTITY}, {"entity": "", "own": [ENTITY]}):
            s = self.read(edits={}, other_entity=True, **answer)
            self.assertEqual((s.source.entity_name, s.source.read_as), (answer["entity"], ENTITY))
            self.assertIn(f"Entity: {ENTITY} (only this entity's figures are evidence)", task_text(s))
            self.assertEqual(self.left(s), {"Group deposits": f"rows 7-9 of {OTHER_ENTITY}"})
            self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C9"), "OTHER_ENTITY")
        # a name no table has is no answer, and one that says something else than the name of the report is asked about again
        for entity, own, why in ((ENTITY, ["Alder Logistics"], "no table of the workbook is titled for Alder Logistics"), (ENTITY, [OTHER_ENTITY], "is not among the names said to be its own"),
                                 ("", [], "write the name of the company")):
            with self.assertRaises(product.ProductError) as stopped:
                self.read(entity, {}, own=own, other_entity=True)
            self.assertIn(why, str(stopped.exception))

    def test_companies_with_as_many_tables_each_are_asked_about(self):
        half = titled(OTHER_ENTITY, *ACCOUNT_TABS[:5]) | titled("", ACCOUNT_TABS[-1])
        said = self.asked("", half)
        self.assertTrue(ENTITY in said and OTHER_ENTITY in said and "point to" not in said, said)      # nothing is ahead: no suggestion
        self.assertEqual(set(self.read(ENTITY, half).source.contracts), {*ACCOUNT_TABS[5:]})
        self.assertEqual(set(self.read(OTHER_ENTITY, half).source.contracts), {*ACCOUNT_TABS[:5], ACCOUNT_TABS[-1]})
        # the Financials sheet the report follows says whose it is: that is what is suggested, and a report on the other company is told to take its own
        self.assertIn(f"point to {OTHER_ENTITY}", self.asked("", half | statements(OTHER_ENTITY)))
        self.assertEqual(self.read(OTHER_ENTITY, half | statements(OTHER_ENTITY)).source.read_as, OTHER_ENTITY)
        with self.assertRaises(product.ProductError) as stopped:
            self.read(ENTITY, half | statements(OTHER_ENTITY))
        self.assertIn(f"is {OTHER_ENTITY}'s", str(stopped.exception))

    def test_a_projects_name_on_the_statements_is_no_company(self):
        for typed in (ENTITY, "", "Project Alder"):
            s = self.read(typed, statements("Project Alder"))
            self.assertEqual((s.source.read_as, self.left(s), set(s.source.contracts)), (ENTITY, {}, set(ACCOUNT_TABS)), typed)

    def test_a_loan_titled_with_its_bank_is_asked_about(self):
        """ "Loans - Bank of Birch" is written as a sister company's table is. It is read once the person says that it is the report's, or left out."""
        banks = titled("", *ACCOUNT_TABS) | titled("Bank of Birch", "Loans")
        for more, own in (({}, ["Bank of Birch"]), (titled("Bank of Cedar", "OP"), ["Bank of Birch", "Bank of Cedar"])):
            for typed in (ENTITY, "", "Project Birch"):                       # one word shared with the bank's name
                self.assertIn("Bank of Birch (Loans)", self.asked(typed, banks | more), typed)
            s = self.read(ENTITY, banks | more, own=own)
            self.assertEqual((self.left(s), set(s.source.contracts)), ({}, set(ACCOUNT_TABS)))
            self.assertIn(f"Entity: {ENTITY} (only this entity's figures are evidence; tables titled for Bank of Birch are its own)", task_text(s))
            found = [f for f in self.findings(s) if f["code"] == "ENTITY_NAMED_OTHERWISE"]
            self.assertEqual([(f["severity"], "as a person said" in f["message"]) for f in found], [("info", True)])
            self.assertTrue(all(name in found[0]["message"] for name in own), found)
        s = self.read(ENTITY, banks, own=[])                                  # said to be none of the report's: left out, and its total is a figure of the report's Financials
        self.assertEqual((set(ACCOUNT_TABS) - set(s.source.contracts), list(self.left(s))), ({"Loans"}, ["Loans"]))
        self.assertIn("titled for Bank of Birch", next(f for f in self.findings(s) if f["code"] == "LEFT_OUT_HOLDS_ITS_FIGURES")["message"])

    def test_a_shared_word_settles_nothing(self):
        """ "Project Northgate" and Northgate Cold Chain share a word: until the third review that was enough to read the workbook as that company's."""
        half = titled(OTHER_ENTITY, *ACCOUNT_TABS[:5]) | titled("", ACCOUNT_TABS[-1])
        for more in ({}, statements(ENTITY), statements(OTHER_ENTITY)):
            self.asked("Project Northgate", half | more)
        s = self.read("Project Northgate", half, own=[OTHER_ENTITY])
        self.assertEqual((s.source.entity_name, s.source.read_as, set(s.source.contracts)), ("Project Northgate", OTHER_ENTITY, {*ACCOUNT_TABS[:5], ACCOUNT_TABS[-1]}))

    def test_the_command_line_asks_and_takes_the_answer(self):
        import contextlib
        import io
        from fdd_utils import cli
        path = self.book(bridges=False, extras=False, other_entity=True)

        def ran(*args: str) -> Tuple[int, str]:
            with contextlib.redirect_stdout(io.StringIO()) as out, contextlib.redirect_stderr(out):
                code = cli.main([*args])
            return code, out.getvalue()
        code, said = ran("inspect", path)
        self.assertEqual((code, json.loads(said)["titled"]["ask"], json.loads(said)["titled"]["suggested"]), (0, True, ENTITY))
        run = ["run", path, "--entity", "Project Alder", "--model", product.OFFLINE_DEMO, "--no-bridges", "--max-calls", "4"]
        code, said = ran(*run)
        self.assertTrue(code and "--own NAME" in said, said)
        code, said = ran(*run, "--own", ENTITY)
        self.assertIn("read databook.xlsx: 10 accounts", said)
        self.assertIn("no schedule is left to read", ran(*run, "--own", "none")[1])

    def test_a_title_can_name_the_company_first(self):
        """ "<company> - Accounts receivable" is as usual as the other order. Read in that one, each account was taken for a company of its own."""
        titles = titled(ENTITY, *ACCOUNT_TABS, first=True) | {at: f"{ENTITY} - {title}" for at, title in STATEMENT_TITLES.items()}
        for typed in (ENTITY, "", "Project Alder"):
            s = self.read(typed, titles)
            self.assertEqual((s.source.read_as, self.left(s), set(s.source.contracts)), (ENTITY, {}, set(ACCOUNT_TABS)), typed)
        self.assertEqual(product.open_workbook(s.source.workbook_path)["entities"], [])                # "Indicative adjusted balance sheet" was offered for the entity
        s = self.read(ENTITY, titles | titled(OTHER_ENTITY, "OR", "OP", first=True))
        self.assertEqual(set(ACCOUNT_TABS) - set(s.source.contracts), {"OR", "OP"})
        self.assertIn(f"of {OTHER_ENTITY}", self.left(s)["OP"])

    def test_what_stands_after_the_dash_can_be_no_company(self):
        """ "- Ageing", "- Breakdown": written like companies, so the reading stops to ask. The person chooses the three, and the workbook is read whole."""
        cuts = titled("Ageing", *ACCOUNT_TABS[:4]) | titled("Breakdown", *ACCOUNT_TABS[4:8]) | titled("Detail", *ACCOUNT_TABS[8:])
        for typed in (ENTITY, "Project Alder", ""):
            self.asked(typed, cuts)
        for typed in (ENTITY, "Project Alder"):
            s = self.read(typed, cuts, own=["Ageing", "Breakdown", "Detail"])
            self.assertEqual((self.left(s), set(s.source.contracts)), ({}, set(ACCOUNT_TABS)), typed)
        self.assertEqual([f["severity"] for f in self.findings(s) if f["code"] == "ENTITY_NAMED_OTHERWISE"], ["info"])

    def test_the_figures_of_the_financials_suggest_whose_it_is(self):
        """As many tables for each company, no name on the statements, a project's name given: the report's own tables come to its Financials. An equal
        total is no proof of whose a table is, so that is suggested and the person says it."""
        from openpyxl import load_workbook

        def made(name: str, times: Dict[str, float]) -> str:
            path = self.book(name, bridges=False, extras=False, edits=titled(OTHER_ENTITY, *ACCOUNT_TABS[:5]) | titled("", ACCOUNT_TABS[-1]))
            book = load_workbook(path)
            for sheet, factor in times.items():
                for cell in (c for row in book[sheet].iter_rows() for c in row if isinstance(c.value, (int, float))):
                    cell.value = round(cell.value * factor, 2)
            book.save(path)
            book.close()
            return path
        path = made("hers.xlsx", {tab: 3.7 for tab in ACCOUNT_TABS[:5]})
        for typed in ("", "Project Alder"):
            with self.assertRaises(product.ProductError) as stopped:
                self.session(path, entity=typed, include_bridges=False)
            self.assertIn(f"point to {ENTITY}", str(stopped.exception))
            s = self.session(path, entity=typed, own=[ENTITY], include_bridges=False)
            self.assertEqual((s.source.read_as, set(s.source.contracts)), (ENTITY, set(ACCOUNT_TABS[5:])), typed)
        nobodys = made("nobodys.xlsx", {tab: 3.7 for tab in ACCOUNT_TABS})       # and where nobody's tables do, nothing is suggested
        self.assertEqual([product.names_in(p, "Project Alder")[k] for p in (path, nobodys) for k in ("ask", "suggested")], [True, ENTITY, True, ""])

    def test_what_was_left_out_and_holds_the_reports_own_figures_is_for_a_person_to_look_at(self):
        """An equal total is no proof of whose a table is, so it stays out. That it may be no company at all, only a person can tell."""
        s = self.read(ENTITY, titled("Breakdown", "IP", "Cost"))
        self.assertEqual(set(ACCOUNT_TABS) - set(s.source.contracts), {"IP", "Cost"})
        found = {f["code"]: f for f in self.findings(s)}
        self.assertEqual(found["LEFT_OUT_HOLDS_ITS_FIGURES"]["severity"], "review")
        self.assertIn("titled for Breakdown", found["LEFT_OUT_HOLDS_ITS_FIGURES"]["message"])
        self.assertIn("titled for Breakdown", [step.why for step in Record(s.folder).follow().steps if step.state == "note"][0])      # on the page before the run
        self.assertNotIn("LEFT_OUT_HOLDS_ITS_FIGURES", [f["code"] for f in self.findings(self.read(ENTITY, {}, other_entity=True))])
        # an account of a few thousand is told of too: its figures are three and four digits, which one by one say little (the third review)
        s = self.read(ENTITY, titled("Bank of Cedar", "AR"))
        self.assertIn("titled for Bank of Cedar", {f["code"]: f["message"] for f in self.findings(s)}["LEFT_OUT_HOLDS_ITS_FIGURES"])

    def test_a_title_that_stands_over_no_table_is_for_a_person_to_look_at(self):
        """The review of e49c431: a sister company's title three columns left of her table. The table has no title Python can see, is read as this report's, and nothing said so."""
        from openpyxl import load_workbook

        def book(name, title, at):
            path = self.book(name, bridges=False)
            work = load_workbook(path)
            sheet = work.create_sheet("Yard rents")
            sheet["A1"] = title
            for r, row in enumerate((("CNY'000", "2023-12-31", "2024-09-30"), ("North yard", 410.0, 415.0), ("South yard", 220.0, 230.0), ("Total", 630.0, 645.0)), start=2):
                for c, value in enumerate(row):
                    sheet.cell(r, at + c, value)
            work.save(path)
            return self.session(path, entity=ENTITY, include_bridges=False, own=[ENTITY])
        hers = f"Yard rents - {OTHER_ENTITY}"
        astray = book("astray.xlsx", hers, 5)
        self.assertEqual(self.tool(astray, "read_cells", sheet="Yard rents", cells="E3:G3")["ok"], True)         # it is read as this report's: nobody can say that it is not
        (found,) = [f for f in self.findings(astray) if f["code"] == "TITLE_OVER_NO_TABLE"]
        self.assertEqual(found["severity"], "review")
        self.assertIn(f"Yard rents!A1 ({OTHER_ENTITY})", found["message"])
        self.assertIn("Yard rents!A1", " ".join(step.why for step in Record(astray.folder).follow().steps if step.state == "note"))      # on the page before the run
        # over its table it is that table's title, and the report's own name tells of nobody else
        placed = book("placed.xlsx", hers, 2)
        self.assertIn("Yard rents", self.left(placed))
        for s in (placed, book("own.xlsx", f"Yard rents - {ENTITY}", 5)):
            self.assertNotIn("TITLE_OVER_NO_TABLE", {f["code"] for f in self.findings(s)})

    def test_a_part_of_a_name_settles_only_the_workbooks_own_company(self):
        """ "Alder" was enough to read the one table titled for Alder East Storage into a report on Alder West, whose own tables have no title."""
        one = titled("", *ACCOUNT_TABS) | titled("Alder East Storage", "Loans")
        self.assertIn("'Alder' is none of them as written", self.asked("Alder", one))
        self.assertNotIn("Loans", self.read("Alder", one, own=[]).source.contracts)
        self.assertEqual(self.read("Alder East Storage", one).source.read_as, "Alder East Storage")            # written in full, it is an answer
        self.assertEqual(self.read("Alder", titled("Alder East Storage", *ACCOUNT_TABS)).source.read_as, "Alder East Storage")      # and so is a part, of the name on every tab

    def test_a_second_name_in_the_headings_is_asked_about(self):
        """A group's name over its company's tables, or a word that is no company ("Alder Group - Databook", beside the link back to the index). One such
        name closed every table, and nothing said why."""
        for heading, name in (("Databook - Alder Group", "Alder Group"), ("Alder Group - Databook", "Databook")):
            over = {(tab, "B1"): heading for tab in ACCOUNT_TABS}
            self.assertIn(f'--own "{name}" too when it is', self.asked_beside(over))
            self.assertEqual(product.names_in(self.book(bridges=False, edits=over), ENTITY)["beside"], [name])
            self.assertEqual(self.left(self.read(ENTITY, over, own=[ENTITY, name])), {})
            with self.assertRaises(product.ProductError) as stopped:
                self.read(ENTITY, over, own=[ENTITY])
            self.assertIn(f"no schedule is left to read: the tables of the workbook stand under the name {name}", str(stopped.exception))

    def asked_beside(self, edits: Dict[Tuple[str, str], Any]) -> str:
        with self.assertRaises(product.ProductError) as stopped:
            self.read(ENTITY, edits)
        return str(stopped.exception)

    def test_two_companies_statements_on_one_sheet(self):
        """The sister company's statements stand first and this company's under them: hers were what the accounts were held to."""
        from openpyxl import load_workbook
        path = self.book(bridges=False, other_entity=True)
        plain = self.figures(self.session(path, entity=ENTITY, include_bridges=False))
        book = load_workbook(path)
        sheet = book["Financials"]
        rows = [[c.value for c in row] for row in sheet.iter_rows()]
        sheet.insert_rows(1, len(rows) + 3)
        for r, row in enumerate(rows, start=1):
            for c, value in enumerate(row, start=1):
                sheet.cell(r, c, value * 7 if isinstance(value, (int, float)) else value)
        for r in range(1, sheet.max_row + 1):
            if sheet.cell(r, 2).value in STATEMENT_TITLES.values():
                sheet.cell(r, 2).value += f" - {OTHER_ENTITY if r <= len(rows) else ENTITY}"
        book.save(path)
        book.close()
        for typed, own in ((ENTITY, None), ("", [ENTITY])):
            s = self.session(path, entity=typed, own=own, include_bridges=False)
            self.assertEqual(self.figures(s), plain, typed)
            self.assertIn(f"of {OTHER_ENTITY}", self.left(s)["Financials"])


class Rollup(Case):
    """The Financials of another workbook were read by a door of their own until the third review: with two companies' statements on the sheet the first
    was what the accounts were held to, and a line it hides was named to the agent."""

    entity = ENTITY

    def on(self, rollup: str, **more: Any) -> Any:
        return self.session(self.book(bridges=False), financials_from=rollup, financials_sheet="Financials", include_bridges=False, **more)

    def of_two(self, sister_first: bool, line: str = "") -> str:
        """A workbook of one Financials sheet: this company's statements, and the sister's (three times its figures) over them or under. `line`: a name for
        one of their lines, which the sheet then hides."""
        from openpyxl import Workbook, load_workbook
        source = load_workbook(self.book("statements.xlsx", bridges=False, edits={("Financials", "B23"): line} if line else {}))
        rows = [[c.value for c in row] for row in source["Financials"].iter_rows()]
        source.close()
        out = Workbook()
        out.active.title = "Financials"
        for company, times in ((OTHER_ENTITY, 3), (ENTITY, 1)) if sister_first else ((ENTITY, 1), (OTHER_ENTITY, 3)):
            out.active.append([None, f"Financials - {company}"])
            for row in [[v * times if isinstance(v, (int, float)) else v for v in row] for row in rows]:
                out.active.append(row)
            out.active.append([])
            out.active.append([])
        path, rows = str(self.tmp / "rollup.xlsx"), [c.row for c in out.active["B"] if line and c.value == line]
        out.save(path)
        out.close()
        return hide(path, "Financials", rows=rows)

    def test_two_companies_statements_on_its_sheet(self):
        plain = self.session(self.book(bridges=False), include_bridges=False)
        for sister_first in (True, False):
            s = self.on(self.of_two(sister_first))
            self.assertEqual((self.figures(s), s.source.financials_by_key), (self.figures(plain), plain.source.financials_by_key), sister_first)
            left = next(f["message"] for f in self.findings(s) if f["code"] == "LEFT_OUT_OF_THE_READING")
            self.assertTrue("Financials: rows" in left and f"of {OTHER_ENTITY}" in left, left)
        with self.assertRaises(product.ProductError) as stopped:               # and read for the sister company, whose schedules this workbook has not
            self.on(self.of_two(True), entity=OTHER_ENTITY)
        self.assertIn("no schedule is left to read", str(stopped.exception))

    def test_the_statements_of_another_company_stop_the_reading(self):
        """They name nobody; that they are another's shows in the figures: not one account comes to them."""
        from openpyxl import load_workbook
        path = self.book("sister.xlsx", bridges=False)
        book = load_workbook(path)
        for cell in (c for row in book["Financials"].iter_rows() for c in row if isinstance(c.value, (int, float))):
            cell.value = cell.value * 3
        book.save(path)
        book.close()
        with self.assertRaises(product.ProductError) as stopped:
            self.on(path)
        self.assertIn("comes to a figure of the Financials sheet 'Financials' in any period", str(stopped.exception))

    def test_a_line_it_hides_is_not_named_and_the_delivery_says_so(self):
        path = hide(self.book("rollup.xlsx", bridges=False, edits={("Financials", "B23"): "HIDDENLINE of the statements", ("Financials", "B24"): "SHOWNLINE of the statements"}),
                    "Financials", rows=[23])
        s = self.on(path)
        said = self.handed(s, words=["HIDDENLINE", "SHOWNLINE"])
        self.assertEqual([where for where, text in said.items() if "HIDDENLINE" in text], [])
        self.assertIn("SHOWNLINE", said["list_accounts []"])
        found = {f["code"]: f["message"] for f in self.findings(s)}
        self.assertIn("'Financials' hides row 23", found["STATEMENTS_HIDE_CELLS"])


class PeriodsOfTheStatements(Case):
    """The hand-over of 671045f, F03: four decks printed a year their Financials sheet hides, in yuan among thousands, on a balance sheet that did not balance."""

    entity = ENTITY

    def of(self, s: Any) -> Tuple[List[str], str, Dict[str, str]]:
        """(the periods of the balance sheet, the deck's tables, what the delivery says)"""
        out = product.export_report(s, str(self.tmp / "deck.pptx"))
        return [str(c)[:10] for c in s.source.bs_is_results["balance_sheet"].columns[1:]], json.dumps(deck_tables(out["deck"]), ensure_ascii=False), {f["code"]: f["message"] for f in out["delivery"]["findings"]}

    def test_a_period_the_sheet_hides_is_not_in_the_report(self):
        book = lambda name: self.book(name, bridges=False, edits={("Financials", "F6"): 7777.0, ("Financials", "B23"): "HIDDENLINE of the statements"})
        for cols, left, printed in (("F", ["2023-12-31", "2024-09-30"], False), ("C,D,E", ["2022-12-31", "2023-12-31", "2024-09-30"], True)):
            s = self.session(hide(book(f"cols{cols[0]}.xlsx"), "Financials", rows=[23], cols=cols), include_bridges=False)
            periods, tables, said = self.of(s)
            self.assertEqual((periods, "7,777" in tables), (left, printed), cols)
            self.assertIn("HIDDENLINE", tables)                                          # a hidden line is in the totals: it stays in the table, and the delivery says so
            self.assertIn("row 23", said["STATEMENTS_HIDE_CELLS"])
            self.assertEqual("2022-12-31" in said["STATEMENTS_HIDE_CELLS"], not printed)
        # with every adjusted column hidden there is nothing else to follow: it is read as it was, and the delivery says that too
        s = self.session(hide(book("all.xlsx"), "Financials", cols="F,G,H"), include_bridges=False)
        self.assertEqual(self.of(s)[0], ["2022-12-31", "2023-12-31", "2024-09-30"])

    def test_a_column_the_sheet_heads_with_another_stage_is_named(self):
        """F06 of the same hand-over: three of four periods were headed indicative adjusted and one audited, and the deck's table called all four adjusted."""
        for language, title, other in (("Eng", "Indicative adjusted balance sheet", " (2023-12-31: Audited)"),
                                       ("Chn", "\u793a\u610f\u6027\u8c03\u6574\u540e\u8d44\u4ea7\u8d1f\u503a\u8868", "\uff082023\u5e7412\u670831\u65e5\uff1a\u5ba1\u5b9a\u6570\uff09")):
            for edits, mixed in (({("Financials", "G4"): "Audited"}, True), ({}, False)):
                s = self.session(self.book(f"{language}{mixed}.xlsx", bridges=False, edits=edits), include_bridges=False, language=language)
                periods, tables, said = self.of(s)
                self.assertEqual(periods, ["2022-12-31", "2023-12-31", "2024-09-30"])
                self.assertIn(f'"{title}{other if mixed else ""}"', tables)
                self.assertEqual("PERIOD_OF_ANOTHER_STAGE" in said, mixed)
                told = self.tool(s, "list_accounts").get("columns_of_another_stage")
                self.assertEqual(told, {"balance_sheet": {"2023-12-31": "Audited"}} if mixed else None)
                if mixed:
                    self.assertRegex(said["PERIOD_OF_ANOTHER_STAGE"], "balance sheet of 'Financials' the column of 2023-12-31 is headed Audited")

    def test_a_balance_sheet_that_does_not_balance_is_shown_to_a_person(self):
        self.assertNotIn("DOES_NOT_BALANCE", self.of(self.session(self.book(bridges=False), include_bridges=False))[2])
        for off, said_so in ((0.4, False), (900.0, True)):                                # a rounding, and a period that is off
            from openpyxl import load_workbook
            path = self.book(f"off{off}.xlsx", bridges=False)
            book = load_workbook(path)
            book["Financials"]["F13"].value += off
            book.save(path)
            book.close()
            said = self.of(self.session(path, include_bridges=False))[2]
            self.assertEqual("DOES_NOT_BALANCE" in said, said_so, off)
        self.assertRegex(said["DOES_NOT_BALANCE"], "2022-12-31")
        self.assertNotRegex(said["DOES_NOT_BALANCE"], "2023-12-31|2024-09-30")


class SeveralCompanies(Case):
    """The real databook that showed it: three companies on every tab, one table under the other, and a Financials sheet for each."""

    entity = ENTITY

    def stacked(self) -> str:
        """Every account's tab with the sister company's table over this company's, whose headers begin on row 23; and two Financials sheets, the sister's
        under the name that is looked for first."""
        from openpyxl import load_workbook
        path = self.book(bridges=False, extras=False)
        book = load_workbook(path)

        def hers(value: Any) -> Any:
            return value * 3 if isinstance(value, (int, float)) else value.replace(ENTITY, OTHER_ENTITY) if isinstance(value, str) else value
        for name in ACCOUNT_TABS:
            sheet = book[name]
            rows = [[c.value for c in row] for row in sheet.iter_rows(max_col=12)]
            sheet.insert_rows(1, 20)
            for r, row in enumerate(rows, start=1):
                for c, value in enumerate(row, start=1):
                    sheet.cell(r, c, hers(value))
        own = book["Financials"]
        sister = book.copy_worksheet(own)
        own.title, sister.title = "Statements (Financials)", "Financials"
        for sheet, company in ((own, ENTITY), (sister, OTHER_ENTITY)):
            for (_sheet, at), title in STATEMENT_TITLES.items():
                sheet[at] = f"{title} - {company}"
        for row in sister.iter_rows():
            for cell in row:
                cell.value = hers(cell.value)
        book.move_sheet(sister, -(len(book.sheetnames) - 1))
        book.save(path)
        book.close()
        return path

    def test_each_company_is_read_from_its_own_tables(self):
        plain = self.figures(self.session(self.book("plain.xlsx", bridges=False, extras=False), include_bridges=False))
        path = self.stacked()
        s = self.session(path, entity=ENTITY, include_bridges=False)
        self.assertEqual(s.source.financials_sheet, "Statements (Financials)")
        self.assertEqual(self.figures(s), plain)
        self.assertEqual({f["row"] < 20 for c in s.source.contracts.values() for f in c.facts if f.get("row") is not None and f["sheet"] != s.source.financials_sheet}, {False})
        # the sister's name stands only where a tool says what it does not read, and none of her figures anywhere
        said = self.handed(s, words=["Tenant deposits", OTHER_ENTITY])
        self.assertEqual({where.split(" [")[0] for where, text in said.items() if OTHER_ENTITY in text}, {"digest", "book_map", "read_cells"})
        self.assertEqual([where for where, text in said.items() if "114075" in text.replace(",", "")], [])            # her other payables, three times this company's
        hits = self.tool(s, "search_workbook", query="Shareholder loan")["hits"]
        self.assertTrue(hits and all(explore.parse_a1(h["cell"])[0] >= 20 for h in hits), hits)
        hers = self.figures(self.session(path, entity=OTHER_ENTITY, include_bridges=False))
        self.assertEqual({a: {p: round(v * 3, 2) for p, v in totals.items()} for a, (totals, _lines, _checks) in plain.items()}, {a: totals for a, (totals, _l, _c) in hers.items()})

    def test_a_small_table_titled_with_the_company_does_not_take_the_accounts_place(self):
        """On a real databook the account's own table had no company in its title and a small one far right of it had: with the company named, the small
        one was read as the account, which lost its total."""
        beside = {("AR", "B2"): "Accounts receivable", ("AR", "N12"): f"Received after the period end - {ENTITY}", ("AR", "O12"): "Indicative adjusted", ("AR", "P13"): None}
        plain = self.figures(self.session(self.book("plain.xlsx", bridges=False), include_bridges=False))["AR"]
        for typed in (ENTITY, ""):
            s = self.session(self.book(bridges=False, edits=beside), entity=typed, include_bridges=False)
            self.assertEqual(self.figures(s)["AR"], plain, typed)

    def test_a_remark_in_another_companys_table_does_not_open_it(self):
        """ "Comment - <this company>" under the sister company's figures read as a title: what stood below it came back as this company's."""
        s = self.session(self.book(bridges=False, other_entity=True, edits={("Group deposits", "D9"): "SISTERREMARK one", ("Group deposits", "D10"): f"Comment - {ENTITY}",
                                                                            ("Group deposits", "C11"): 4321.0, ("Group deposits", "D11"): "SISTERREMARK two"}), include_bridges=False)
        for cells in ("D9", "D10", "D11", "C11"):
            self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells=cells, **({"what": "text"} if cells[0] == "D" else {"unit": "thousand"})), "OTHER_ENTITY")
        self.assertEqual([where for where, text in self.handed(s, words=["SISTERREMARK"]).items() if "SISTERREMARK" in text or "4321" in text], [])
        self.assertTrue(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C4")["ok"])

    def test_a_date_after_the_dash_is_when_however_it_is_written(self):
        """The hand-over of 671045f, F16 and X1: "as at - 30 Sptember 2022" was offered as the company's name."""
        from fdd_utils.workbook.titles import read_title
        for title in ("Balance sheet - as at - 30 Sptember 2022", "Balance sheet - as at 30 Sptember 2022", "Fit-out budget - as at 31 Jan 26", "Balance sheet - as at 31 Dec 24",
                      "Fit-out budget by floor - as at 31 Jan 26", "Balance sheet - 30 September 2024"):
            self.assertEqual(read_title(title), ("", ""), title)
        for name in ("Alder Logistics", "May Logistics Ltd", "Studio 26 Ltd", "As At Holdings", "Unit 12 Harbour 2020"):
            self.assertEqual(read_title(f"Cash - {name}"), (name, "cash"))
        self.assertEqual(read_title("Cash - Alder Logistics as at 30 Sptember 2024"), ("Alder Logistics", "cash"))

    def test_a_date_after_the_companys_name_does_not_make_her_table_this_reports(self):
        """The review of e49c431: a title with a date in it named nobody, so "Accounts receivable - <sister> as at 30 September 2024", as most databooks write it, was this
        report's own. Her tenants were lines beside the account's, her figure was pinned and printed with no mark, and the delivery did not speak of the rows."""
        hers = {"B23": "CNY'000", "C23": datetime(2023, 12, 31), "D23": datetime(2024, 9, 30), "B24": "Receivable from SISTERTENANT", "C24": 81230.0, "D24": 86230.0,
                "B25": "Receivable from another", "C25": 4000.0, "D25": 5000.0, "B26": "Total", "C26": 85230.0, "D26": 91230.0}
        for title in (f"Accounts receivable - {OTHER_ENTITY} as at 30 September 2024", f"\u5e94\u6536\u8d26\u6b3e - {OTHER_ENTITY}\uff08\u622a\u81f32024\u5e749\u670830\u65e5\uff09"):
            with self.subTest(title):
                s = self.session(self.book(bridges=False, edits={("AR", at): value for at, value in {"B22": title, **hers}.items()}), own=[ENTITY], include_bridges=False)
                said = self.handed(s, words=["SISTERTENANT"])
                self.assertEqual([where for where, text in said.items() if "SISTERTENANT" in text or "91230" in text.replace(",", "")], [])
                self.refused(self.tool(s, "pin_evidence", sheet="AR", cells="D26", unit="thousand"), "OTHER_ENTITY")
                left = next(f["message"] for f in self.findings(s) if f["code"] == "LEFT_OUT_OF_THE_READING")
                self.assertIn(f"AR: rows 22-26 of {OTHER_ENTITY}", left)

    def test_a_list_of_companies_with_no_title_is_read_for_the_one(self):
        """A sheet of balances with a column headed Company, titled for nobody: the sister company alone on it, or both. And the report's company known by
        its Financials only, or by one tab of many."""
        from openpyxl import load_workbook
        for name, edits, options in (("titles", {}, {"other_entity": True}), ("statements", titled("", *ACCOUNT_TABS) | {("Financials", "B1"): f"Balance sheet - {ENTITY}"}, {}),
                                     ("one tab", titled("", *ACCOUNT_TABS[1:]), {})):
            path = self.book(f"{name}.xlsx", bridges=False, edits=edits, **options)
            book = load_workbook(path)
            for title, rows in (("Both", [[ENTITY, 501.0, "OWNREMARK"], [OTHER_ENTITY, 702.0, "SISTERREMARK"], ["Total", 1203.0, None]]), ("Hers", [[OTHER_ENTITY, 802.0, "SISTERREMARK"]])):
                sheet = book.create_sheet(title)
                for row in [["Company", "Balance", "Remark"], *rows]:
                    sheet.append(row)
            book.save(path)
            book.close()
            s = self.session(path, include_bridges=False)
            both, hers = (json.dumps(self.tool(s, "read_cells", sheet=sheet, cells="A1:C6")) for sheet in ("Both", "Hers"))
            self.assertEqual([w in both for w in ("501", "OWNREMARK", "702", "1203", "SISTERREMARK")], [True, True, False, False, False], name)
            if options:                                                        # a company no title and no person names is not known for one: LIMITS.md
                self.assertEqual([w in hers for w in ("802", "SISTERREMARK")], [False, False], name)

    def test_a_table_of_several_companies_is_read_for_the_one(self):
        """One table, a column that names the company of each row, or a header that names the company of each column."""
        by_row = {"B2": "Deposits by company", "B4": "Company", "C4": UNIT, "D4": "Remark", "B5": ENTITY, "C5": 501.0, "D5": "OWNREMARK", "B6": OTHER_ENTITY, "C6": 702.0,
                  "D6": "SISTERREMARK", "B7": "Total", "C7": 1203.0}
        by_column = {"H4": UNIT, "I4": ENTITY, "J4": OTHER_ENTITY, "K4": "Total", "H5": "Rent", "I5": 311.0, "J5": 412.0, "K5": 723.0, "H6": "Fees", "I6": 21.0, "J6": 32.0, "K6": 53.0}
        s = self.session(self.book(bridges=False, other_entity=True, edits={("Capex plan", at): value for at, value in {**{c: None for c in ("B8", "C8")}, **by_row, **by_column}.items()}),
                         include_bridges=False)
        read = self.tool(s, "read_cells", sheet="Capex plan", cells="A1:L10")
        cells = {at: v for row in read["rows"] for at, v in row["cells"].items()}
        self.assertEqual({at: v for at, v in cells.items() if isinstance(v, float)}, {"C5": 501.0, "I5": 311.0, "I6": 21.0})
        self.assertIn("rows 5-7", read["other_entity"])
        self.assertEqual([len(self.tool(s, "search_workbook", query=q)["hits"]) for q in ("OWNREMARK", "SISTERREMARK")], [1, 0])
        self.assertTrue(self.tool(s, "pin_evidence", sheet="Capex plan", cells="C5", unit="thousand")["ok"])
        for cells in ("C6", "C7", "J5", "K5", "I5:K5"):
            self.refused(self.tool(s, "pin_evidence", sheet="Capex plan", cells=cells, unit="thousand", total=":" in cells), "OTHER_ENTITY")


#: Every function outside workbook/scope.py that opens a workbook's file or takes what is in it whole, and what for. A reader that is not here works
#: from the frames scope.py hands out. Each of three reviews found one that had gone to the file by itself.
OPENS_THE_FILE = {
    "workbook/inspector.py::load_workbook_frames": "the one reading of the cells, which scope.py divides",
    "workbook/inspector.py::profile_workbook": "what kind of tab each one is, for scope.py",
    "workbook/inspector.py::_preflight_sheet_metadata": "the size of each tab, and whether it is hidden",
    "workbook/preflight.py::_build_workbook_preflight_cached": "the tabs, their sizes and the names on them",
    "workbook/preflight.py::build_workbook_preflight": "the same",
    "workbook/visibility.py::sheet_states": "which tabs are hidden",
    "workbook/visibility.py::hidden_cells": "which rows and columns are hidden",
    "workbook/databook.py::_extract_normalized_data_from_excel": "the time the reading takes; what it works on are own_frames'",
    "workbook/databook.py::detect_databook_language": "answers 'Eng' or 'Chi'",
    "workbook/digest.py::_shown_sheet": "whether the frame it was given is the whole sheet: then the index of it is made already",
    "workbook/schedules.py::_build_workbook_style_index": "how far each label is indented, by its row",
    "workbook/bridges.py::block": "the formulas and the number formats of a tab; read_bridge takes out what the frame leaves out",
    "workbook/bridges.py::_read_styles": "bold, filled, indented: no text",
    "workbook/reconcile.py::find_reconciliation_example": "the example of the module when it is run by itself",
    "sources/explore.py::formulas": "the formulas of a sheet; read_range gives those of the cells the report is shown",
    "product.py::open_workbook": "what a person is offered before a report is started",
    "demo/databook.py::_inject": "writes the synthetic databook",
    "usage_ledger.py::build_logs_zip": "a zip of the logs",
}


class WhoOpensTheFile(unittest.TestCase):
    def test_a_workbook_is_read_whole_only_where_it_is_said_what_for(self):
        import fdd_utils
        package, found = Path(fdd_utils.__file__).parent, set()
        whole = {"read_excel", "ExcelFile", "load_workbook", "ZipFile", "load_workbook_frames", "profile_workbook", "build_workbook_preflight", "_build_workbook_preflight_cached"}

        def look(node: ast.AST, where: str, name: str) -> None:
            for child in ast.iter_child_nodes(node):
                if isinstance(child, ast.Call):
                    called = getattr(child.func, "attr", "") or getattr(child.func, "id", "")
                    if called in whole or (called == "index" and isinstance(child.func, ast.Name)):
                        found.add(f"{name}::{where}")
                look(child, child.name if isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef)) else where, name)
        for path in sorted(package.rglob("*.py")):
            name = path.relative_to(package).as_posix()
            if name != "workbook/scope.py":
                look(ast.parse(path.read_text(encoding="utf-8")), "", name)
        self.assertEqual(sorted(found), sorted(OPENS_THE_FILE))


class Sent(Case):
    """The last defence, and the one that asks no reader: everything a model is sent over a whole run, looked through for what the workbook holds only
    in cells left out of the report (tests/left_out.py). Three reviews each found a way round the judgement, by a place nobody had written down."""

    entity = ENTITY

    def looked_through(self, book: str, texts: int, figures: int, **how: Any) -> None:
        """A run that asks every tool that reads for every sheet and every account, then writes, previews and submits. `texts`, `figures`: how many the
        workbook leaves out at least, so that this cannot pass by looking at nothing."""
        s, views = self.session(book, **how), []

        def play(_view: Any) -> Any:
            yield say("The book.", call("book_map"), call("list_accounts"), call("check_report"), call("read_report"))
            for sheet in explore.visible(s.source):
                yield say("A sheet.", call("read_cells", sheet=sheet, cells="A1:Z80", max_cells=2000, formulas=True), *(call("search_workbook", query=q, sheet=sheet, max_hits=60) for q in "ae"))
            for account in s.source.contracts:
                yield say("An account.", call("get_account_evidence", account=account, lines=60), call("read_playbook", name=f"account:{account}"))
        script = Script(play, DemoAnalyst())

        def policy(view: Any, tools: Any) -> Any:
            views.append(json.dumps(view, ensure_ascii=False))
            return script(view, tools)
        self.assertEqual(self.run_agent(s, policy)["status"], "submitted")
        what = left_out(s.source, digits=5)
        found = sent(what, views)
        self.assertEqual((found.texts, found.figures), ([], []))
        self.assertGreaterEqual((len(what.texts) >= texts, len(what.figures) >= figures), (True, True), (len(what.texts), len(what.figures)))
        self.assertGreater(len(found.shown), 0.9 * len(what.shown))            # and nearly all of what the sheets show is

    def test_a_run_on_hidden_cells_and_the_financials_of_another_file(self):
        rollup = Rollup.of_two(self, True, line="HIDDENLINE of the statements")      # type: ignore[arg-type]
        self.looked_through(Hidden.book_of_places(self), 20, 40, financials_from=rollup, financials_sheet="Financials")      # type: ignore[arg-type]

    def test_a_run_on_two_companies_tables_one_under_the_other(self):
        self.looked_through(SeveralCompanies.stacked(self), 12, 40, include_bridges=False)      # type: ignore[arg-type]


class Layouts(Case):
    """Layouts met in real databooks, each a small sheet: the rows (1-based) that are another company's."""

    def others(self, rows: Sequence[Sequence[Any]], chosen: str = "Alder Logistics", also: Sequence[str] = (), **where: Any) -> List[int]:
        from openpyxl import Workbook
        from fdd_utils.sources.entities import other_entity
        from fdd_utils.workbook import load_workbook_frames, profile_workbook
        from fdd_utils.workbook.digest import build_workbook_digest
        book = Workbook()
        for name, grid in [("T", rows)] + [(f"Tab {i}", [[f"{'Deposits' if i % 2 else 'Loans'} - {company}"], ["", "2024-09-30"], ["Rent", 5.0]]) for i, company in enumerate(also)]:
            sheet = book.create_sheet(name)
            for row in grid:
                sheet.append(list(row))
        book.remove(book.worksheets[0])
        self.made = getattr(self, "made", 0) + 1
        path = str(self.tmp / f"layout{self.made}.xlsx")
        book.save(path)
        source = SimpleNamespace(workbook_path=path, digest=build_workbook_digest(path, profile_workbook(path), {}, load_workbook_frames(path)), entity_name=chosen, dfs={}, source_version="")
        return [r + 1 for r in other_entity(source, "T", 0, len(rows) - 1, **where)[1]]

    def test_what_names_a_company_and_what_does_not(self):
        table = [["", "2024-09-30"], ["Rent", 5.0], ["Total", 5.0]]
        own, sister, x = "AR - Alder Logistics", "AR - Birch Storage", None
        self.assertEqual(self.others([[own], *table, [], [sister], *table]), [6, 7, 8, 9])
        for cut in ("by project", "按项目", "accrual basis", "30 September 2024"):                 # a way of cutting the figures, a basis, a date
            self.assertEqual(self.others([[own], *table, [], [f"AR - {cut}"], *table]), [], cut)
        # a date in a title says when, wherever it stands, and what is left of the title says whose
        for when in ("AR - {} as at 30 September 2024", "AR - {} (30 September 2024)", "AR - {} - 30 September 2024", "AR - {} at 31 Dec 2023", "AR - {} FOR THE YEAR ENDED 31 DECEMBER 2024",
                     "AR - {} (CNY'000) as at 30 Sep 24", "AR - {} 2024-09-30 (continued)", "AR - {}2024\u5e749\u670830\u65e5", "AR - {}\uff08\u622a\u81f32024\u5e749\u670830\u65e5\uff09",
                     "AR - 2024\u5e749\u670830\u65e5 - {}", "{} as at 30 September 2024"):
            stacked = [[own], *table, [], [when.format("Birch Storage")], *table, [], [when.format("Alder Logistics")], *table]
            self.assertEqual(self.others(stacked, also=["Birch Storage", "Birch Storage", "Alder Logistics", "Alder Logistics"]), [6, 7, 8, 9], when)
        for alone in ("\u622a\u81f32024\u5e749\u670830\u65e5", "1 January 2024 to 30 September 2024", "2024\u5e749\u670830\u65e5\u4f59\u989d", "ZZ ZZZ 20ZZ", "FY2024", "by project as at 30 September 2024"):
            self.assertEqual(self.others([[own], *table, [], [f"AR - {alone}"], *table]), [], alone)
        # an account's own table has no title and one far right of it has: nothing left of that one goes with it
        far = [[], ["", "2024-09-30", x, x, x, x, x, sister], ["Rent", 5.0, x, x, x, x, x, "", "2024-09-30"], ["Total", 5.0, x, x, x, x, x, "Rent", 6.0]]
        self.assertEqual((self.others(far, also=["Alder Logistics"], right=2), self.others(far, also=["Alder Logistics"], left=6)), ([], [2, 3, 4]))
        # a company two of the workbook's tables are titled for is known by its name alone, and over however many blank rows
        for heading in ("Birch Storage", "Company: Birch Storage Ltd"):
            self.assertEqual(self.others([[own], *table, [], [heading], *table], also=["Birch Storage"] * 2), [6, 7, 8, 9], heading)
        self.assertEqual(self.others([[own], *table, [], ["Birch Storage"], *table], also=["Birch Storage"]), [])
        self.assertEqual(self.others([[own], *table, [], [sister], *[[]] * 6, *table], also=["Birch Storage"] * 2), [6, 13, 14, 15])
        # one company's name, however much of it a title has; and in a title of three parts it is the part known for a company
        for same in ("Alder Logistics Co., Ltd.", "Alder Logistics Limited", "ALDER LOGISTICS"):
            self.assertEqual(self.others([[own], *table, [], [f"OR - {same}"], *table]), [], same)
        self.assertEqual(self.others([[own], *table, [], ["AR - Alder Logistics - Breakdown"], *table, [], ["AR - Birch Storage - Breakdown"], *table],
                                     also=["Alder Logistics", "Alder Logistics", "Birch Storage", "Birch Storage"]), [11, 12, 13, 14])
        # a link back to the index beside the title: it stands in a column of its own
        self.assertEqual(self.others([["Back", own], *[[x, *row] for row in table], [], ["Back", sister], *[[x, *row] for row in table]]), [6, 7, 8, 9])
        # and a Chinese company goes by two characters in a column headed for companies, where by themselves they can be a place
        short = [["余额"], ["公司", "2024-09-30"], ["港湾", 5.0], ["北门", 6.0], ["合计", 11.0]]
        chinese = dict(chosen="港湾物流有限公司", also=["港湾物流有限公司", "北门冷链有限公司"])
        self.assertEqual(self.others(short, **chinese), [4, 5])
        self.assertEqual(self.others([short[0], ["城市", "2024-09-30"], *short[2:]], **chinese), [])
        # a list of customers is no table of several companies, though the report's own company is on it
        customers = [["Receivables by customer"], ["Customer", "2024-09-30"], ["Alder Logistics", 5.0], ["Cedar Trading", 6.0], ["Total", 11.0]]
        self.assertEqual(self.others(customers), [])
        self.assertEqual(self.others([customers[0], ["Company", "2024-09-30"], *customers[2:]]), [4, 5])      # and this one says that it is
        self.assertEqual(self.others([customers[0], ["", "2024-09-30"], *customers[2:]], also=["Cedar Trading"]), [4, 5])     # or the names under it are titles elsewhere


class PinsHeld(Case):
    """A pin is held against the workbook as it reads now: whose the cells are and whether the sheet shows them, not only what they hold."""

    entity = ENTITY

    def test_a_pin_ends_when_its_table_becomes_another_companys_or_its_row_is_hidden(self):
        options = dict(bridges=False, other_entity=True)
        retitled = {**options, "edits": {("Group deposits", "B2"): f"Tenant deposits held - {OTHER_ENTITY}"}}
        for why, change in (("OTHER_ENTITY", lambda: self.book("databook.xlsx", **retitled)), ("HIDDEN_CELLS", lambda: hide(self.path, "Group deposits", rows=[4]))):
            with self.subTest(why):
                self.path = self.book("databook.xlsx", **options)
                s = self.session(self.path, include_bridges=False)
                e = self.evidence(s, "OP")
                deposits = A.line_at(e, "Tenant deposits")["ref"]
                pin = self.tool(s, "pin_evidence", sheet="Group deposits", cells="C4", ties_to=f"OP:{deposits}", account="OP")
                made = self.tool(s, "compute", kind="share", refs=[pin["ref"], f"OP:{A.total_ref(e)}"], account="OP")
                self.assertTrue(pin["ok"] and made["ok"], (pin, made))
                written = self.tool(s, "write_section", section="OP", paragraphs=[{"text": "A balance of {{%s}} was held for tenants at {{%s|period}}." % (pin["ref"], pin["ref"])}])
                self.assertTrue(written["ok"], written)
                change()
                s.reload()
                self.assertIn("no evidence any more", s.evidence.pins[pin["ref"]].get("stale", ""))       # at once: it was seen only when the report was checked
                for ref in (pin["ref"], made["ref"]):
                    self.refused(self.tool(s, "write_section", section="AR", paragraphs=[{"text": "The figure was {{%s}}." % ref}]), "STALE_REF", inside=True)
                check = self.tool(s, "check_report")
                self.assertIn(("SOURCE_CHANGED", "OP"), [(f["code"], f.get("section")) for f in check["findings"]])

    def test_a_pin_ends_when_the_workbook_calls_its_cells_something_else(self):
        """The review of e49c431: the number stood, and the date over it, the unit of its sheet or the name of its row was another. The pin was still good, the paragraph
        still backed, and a run that only checked and submitted handed the report over."""
        before = {("Capex plan", "B4"): "CNY'000", ("Capex plan", "C4"): "31 December 2025"}
        for why, edit in (("is of the period", {("Capex plan", "C4"): "31 December 2026"}), ("is in CNY million now", {("Capex plan", "B4"): "CNY million"}),
                          ("its row is called 'Sprinkler lease' now", {("Capex plan", "B5"): "Sprinkler lease"}), ("its column is headed 'Actual, 31 December 2025' now", {("Capex plan", "C4"): "Actual, 31 December 2025"})):
            for saved_before in (False,) if why.startswith("its ") else (False, True):      # what it was called was not kept before, so nobody can say (LIMITS.md)
                with self.subTest(why, saved_before=saved_before):
                    self.path = self.book("databook.xlsx", edits=before)
                    s = self.session(self.path, include_bridges=False)
                    pin = self.tool(s, "pin_evidence", sheet="Capex plan", cells="C5", period="2025-12-31")
                    self.assertTrue(pin["ok"], pin)
                    kept = s.evidence.pins[pin["ref"]]
                    if saved_before:                                         # by a version that did not keep how it was asked for, nor what the sheet calls the cells
                        for name in ("asked", "rows", "headed"):
                            kept.pop(name)
                    self.evidence(s, "OP")
                    self.assertTrue(self.tool(s, "write_section", section="OP", paragraphs=[{"text": "The budget has {{%s}} for it at {{%s|period}}." % (pin["ref"], pin["ref"])}])["ok"])
                    s.reload()
                    self.assertNotIn("stale", kept)                          # the same workbook read again: nothing is any different
                    self.book("databook.xlsx", edits={**before, **edit})
                    s.reload()
                    self.assertIn(why, kept.get("stale", ""))
                    done = self.tool(s, "submit_report", leave_open=True)
                    self.assertEqual(done["status"], "blocked", done)
                    self.assertIn(("SOURCE_CHANGED", "OP"), [(f["code"], f.get("section")) for f in self.tool(s, "check_report")["findings"]])


if __name__ == "__main__":
    unittest.main()
