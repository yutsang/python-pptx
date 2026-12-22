"""ACCEPTANCE C, the workbook's side: what of a databook is this report's (2026-12-22, two scope reviews and a real databook of three companies).

The judgement is made once (fdd_agentic/workbook/scope.py) and every reader works from it, so it is asked that way here: a databook with words
hidden in a dozen places, everything an agent can be handed of it gathered, and each hidden word looked for in all of it. Beside each hidden word
stands one the sheet shows, which has to be there, so that a reader that drops everything fails too. The same for the tables of other companies."""
from __future__ import annotations

import json
import unittest
import zipfile
from datetime import datetime
from types import SimpleNamespace
from typing import Any, Dict, List, Sequence, Tuple
from unittest import mock

from fdd_agentic import product
from fdd_agentic.demo.databook import ENTITY, OTHER_ENTITY, UNIT, _inject
from fdd_agentic.runtime.brief import task_text
from fdd_agentic.sources import explore
from fdd_agentic.ui.record import Record

from tests import analysts as A
from tests.support import OfflineCase, deck_tables, deck_text, hide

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
        from fdd_agentic.workbook.visibility import hidden_cells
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
        from fdd_agentic.workbook import visibility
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


# -- whose the tables are --------------------------------------------------------------------------------------------------------------------

def titled(company: str, *tabs: str, first: bool = False) -> Dict[Tuple[str, str], str]:
    """The edits that title these account tabs for `company`, or with it `first`: "<company> - Accounts receivable"."""
    from fdd_agentic.demo.databook import _figures
    names = {name: tab["title"] for name, tab in _figures(0)["tabs"].items()}
    return {(tab, "B2"): (f"{company} - {names[tab]}" if first else f"{names[tab]} - {company}") if company else names[tab] for tab in tabs}


STATEMENT_TITLES = {("Financials", "B2"): "Indicative adjusted balance sheet", ("Financials", "B29"): "Indicative adjusted income statement"}


def statements(name: str) -> Dict[Tuple[str, str], str]:
    return {at: f"{title} - {name}" for at, title in STATEMENT_TITLES.items()}


class WhichCompany(Case):
    """The company the report is on is settled once, for the whole workbook, before anything is read; when nothing settles it, the person is asked.
    One report had been made of three companies' accounts."""

    def read(self, entity: str, edits: Dict[Tuple[str, str], Any], **more: Any) -> Any:
        return self.session(self.book(bridges=False, edits=edits, **more), entity=entity, include_bridges=False)

    def left(self, s: Any) -> Dict[str, str]:
        return {r["sheet"]: r["left_out"] for r in self.tool(s, "book_map")["sheets"] if r.get("left_out")}

    def test_nobody_named_is_settled_by_the_tables(self):
        s = self.read("", {}, other_entity=True)
        self.assertEqual((s.source.entity_name, s.source.read_as), ("", ENTITY))
        self.assertIn(f"Entity: {ENTITY}", task_text(s))
        self.assertEqual(self.left(s), {"Group deposits": f"rows 7-9 of {OTHER_ENTITY}"})
        self.refused(self.tool(s, "pin_evidence", sheet="Group deposits", cells="C9"), "OTHER_ENTITY")

    def test_companies_with_as_many_tables_each_are_asked_about(self):
        half = titled(OTHER_ENTITY, *ACCOUNT_TABS[:5]) | titled("", ACCOUNT_TABS[-1])
        with self.assertRaises(product.ProductError) as stopped:
            self.read("", half)
        self.assertTrue(ENTITY in str(stopped.exception) and OTHER_ENTITY in str(stopped.exception), str(stopped.exception))
        self.assertNotIn("EntityError", str(stopped.exception))
        self.assertEqual(set(self.read(ENTITY, half).source.contracts), {*ACCOUNT_TABS[5:]})
        self.assertEqual(set(self.read(OTHER_ENTITY, half).source.contracts), {*ACCOUNT_TABS[:5], ACCOUNT_TABS[-1]})
        # the Financials sheet the report follows says whose it is: that settles it, and a report on the other company is told to take its own
        s = self.read("", half | statements(OTHER_ENTITY))
        self.assertEqual(s.source.read_as, OTHER_ENTITY)
        with self.assertRaises(product.ProductError) as stopped:
            self.read(ENTITY, half | statements(OTHER_ENTITY))
        self.assertIn(f"is {OTHER_ENTITY}'s", str(stopped.exception))

    def test_a_projects_name_on_the_statements_is_no_company(self):
        for typed in (ENTITY, "", "Project Alder"):
            s = self.read(typed, statements("Project Alder"))
            self.assertEqual((s.source.read_as, self.left(s), set(s.source.contracts)), (ENTITY, {}, set(ACCOUNT_TABS)), typed)

    def test_a_loan_titled_with_its_bank_leaves_nothing_out(self):
        """A workbook that titles nothing else tells no companies apart by title. Nothing is left out, and the person is told that nothing was."""
        banks = titled("", *ACCOUNT_TABS) | titled("Bank of Birch", "Loans")
        for more in ({}, titled("Bank of Cedar", "OP")):
            for typed in (ENTITY, "", "Project Birch"):                       # one word shared with the bank's name
                s = self.read(typed, banks | more)
                self.assertEqual((s.source.read_as, self.left(s), set(s.source.contracts)), ("", {}, set(ACCOUNT_TABS)), typed)
        found = [f for f in self.findings(s) if f["code"] == "COMPANY_NOT_SETTLED"]
        self.assertEqual([f["severity"] for f in found], ["review"])
        self.assertTrue("Bank of Birch" in found[0]["message"] and "Bank of Cedar" in found[0]["message"], found)

    def test_a_shared_word_settles_only_what_nothing_else_does(self):
        half = titled(OTHER_ENTITY, *ACCOUNT_TABS[:5]) | titled("", ACCOUNT_TABS[-1])
        self.assertEqual(self.read("Project Northgate", half).source.read_as, OTHER_ENTITY)
        with self.assertRaises(product.ProductError):                         # the statements say one company and the name typed leans to the other
            self.read("Project Northgate", half | statements(ENTITY))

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
        """ "- Ageing", "- Breakdown": written like companies, and the reading stopped to ask which of them the report was on. The tables come to the
        Financials whatever they are titled, so with a name given that is none of these the workbook is read whole, and the person is told."""
        cuts = titled("Ageing", *ACCOUNT_TABS[:4]) | titled("Breakdown", *ACCOUNT_TABS[4:8]) | titled("Detail", *ACCOUNT_TABS[8:])
        for typed in (ENTITY, "Project Alder"):
            s = self.read(typed, cuts)
            self.assertEqual((s.source.read_as, self.left(s), set(s.source.contracts)), ("", {}, set(ACCOUNT_TABS)), typed)
        self.assertEqual([f["severity"] for f in self.findings(s) if f["code"] == "COMPANY_NOT_SETTLED"], ["review"])
        with self.assertRaises(product.ProductError):
            self.read("", cuts)

    def test_the_figures_of_the_financials_say_whose_it_is(self):
        """As many tables for each company, no name on the statements, a project's name given: the report's own tables come to its Financials."""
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
            s = self.session(path, entity=typed, include_bridges=False)
            self.assertEqual((s.source.read_as, set(s.source.contracts)), (ENTITY, set(ACCOUNT_TABS[5:])), typed)
        with self.assertRaises(product.ProductError) as stopped:                 # and where nobody's tables do, the person is asked
            self.session(made("nobodys.xlsx", {tab: 3.7 for tab in ACCOUNT_TABS}), entity="Project Alder", include_bridges=False)
        self.assertTrue(ENTITY in str(stopped.exception) and OTHER_ENTITY in str(stopped.exception), str(stopped.exception))

    def test_what_was_left_out_and_holds_the_reports_own_figures_is_for_a_person_to_look_at(self):
        """An equal total is no proof of whose a table is, so it stays out. That it may be no company at all, only a person can tell."""
        s = self.read(ENTITY, titled("Breakdown", "IP", "Cost"))
        self.assertEqual(set(ACCOUNT_TABS) - set(s.source.contracts), {"IP", "Cost"})
        found = {f["code"]: f for f in self.findings(s)}
        self.assertEqual(found["LEFT_OUT_HOLDS_ITS_FIGURES"]["severity"], "review")
        self.assertIn("titled for Breakdown", found["LEFT_OUT_HOLDS_ITS_FIGURES"]["message"])
        self.assertIn("titled for Breakdown", [step.why for step in Record(s.folder).follow().steps if step.state == "note"][0])      # on the page before the run
        self.assertNotIn("LEFT_OUT_HOLDS_ITS_FIGURES", [f["code"] for f in self.findings(self.read(ENTITY, {}, other_entity=True))])

    def test_two_companies_statements_on_one_sheet(self):
        """The sister company's statements stand first and this company's under them: hers were what the accounts were held to."""
        from openpyxl import load_workbook
        path = self.book(bridges=False, other_entity=True)
        plain = self.figures(self.session(path, include_bridges=False))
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
        for typed in (ENTITY, ""):
            s = self.session(path, entity=typed, include_bridges=False)
            self.assertEqual(self.figures(s), plain, typed)
            self.assertIn(f"of {OTHER_ENTITY}", self.left(s)["Financials"])


class SeveralCompanies(Case):
    """The real databook that showed it: three companies on every tab, one table under the other, and a Financials sheet for each."""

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


class Layouts(Case):
    """Layouts met in real databooks, each a small sheet: the rows (1-based) that are another company's."""

    def others(self, rows: Sequence[Sequence[Any]], chosen: str = "Alder Logistics", also: Sequence[str] = (), **where: Any) -> List[int]:
        from openpyxl import Workbook
        from fdd_agentic.sources.entities import other_entity
        from fdd_agentic.workbook import load_workbook_frames, profile_workbook
        from fdd_agentic.workbook.digest import build_workbook_digest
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
        # a list of customers is no table of several companies, though the report's own company is on it
        customers = [["Receivables by customer"], ["Customer", "2024-09-30"], ["Alder Logistics", 5.0], ["Cedar Trading", 6.0], ["Total", 11.0]]
        self.assertEqual(self.others(customers), [])
        self.assertEqual(self.others([customers[0], ["Company", "2024-09-30"], *customers[2:]]), [4, 5])      # and this one says that it is
        self.assertEqual(self.others([customers[0], ["", "2024-09-30"], *customers[2:]], also=["Cedar Trading"]), [4, 5])     # or the names under it are titles elsewhere


class PinsHeld(Case):
    """A pin is held against the workbook as it reads now: whose the cells are and whether the sheet shows them, not only what they hold."""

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


if __name__ == "__main__":
    unittest.main()
