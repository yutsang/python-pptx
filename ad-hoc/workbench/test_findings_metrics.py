"""Findings metrics: comparable source P×Q, safe debt scope and actual-tab cues. Free."""
from __future__ import annotations

import copy
import json
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from fdd_utils.agent import findings as F
from fdd_utils.agent import findings_metrics as M
from fdd_utils.agent.state import BookState
from fdd_utils.run_identity import offline_provider_block


def observation(period, item="A", quantity=100, price=20, months=12, **extra):
    return dict(period=period, item=item, quantity=quantity, quantity_unit="kg", price=price,
                price_unit="CNY/kg", revenue_yuan=quantity*price, months=months, basis="Indicative adjusted",
                scope="Target / net sales", refs={"quantity": f"Sales!C{period}", "price": f"Sales!D{period}", "revenue": f"Sales!E{period}"}, **extra)


def source(bs, contracts=None):
    return SimpleNamespace(bs_is_results={"balance_sheet": bs, "income_statement": None}, contracts=contracts or {},
                           candidates={}, language="Eng", reconciliation=None, digest={}, mappings={}, dfs={})


class PriceVolume(unittest.TestCase):
    def setUp(self):
        self.obs = [observation("2024", quantity=100, price=20), observation("2025", quantity=120, price=25)]

    def test_exact_price_volume_interaction_bridge_with_references(self):
        result = M.price_volume_bridge(self.obs)
        self.assertEqual(result["status"], "ok")
        self.assertEqual(result["effects"], {"volume": 0.04, "price": 0.05, "interaction": 0.01, "residual": 0.0})
        self.assertEqual(result["revenue_change"], 0.1)
        self.assertAlmostEqual(result["bridge_gap"], 0)
        self.assertIn("Aggregate ASP is price/mix", result["mix"])
        for f in result["figures"]:
            self.assertAlmostEqual(F.evaluate(f["expr"])[0], f["value"])
            self.assertTrue(f["sources"])

    def test_incomparable_periods_units_basis_and_scope_are_gaps_not_annualised(self):
        for key, value in (("months", 1), ("quantity_unit", "tonne"), ("basis", "Management"), ("scope", "Different entity")):
            obs = copy.deepcopy(self.obs)
            obs[-1][key] = value
            self.assertEqual(M.price_volume_bridge(obs)["status"], "gap", key)
        obs = copy.deepcopy(self.obs)
        obs[-1]["price_unit"] = "CNY/tonne"
        self.assertEqual(M.price_volume_bridge(obs)["status"], "gap")

    def test_missing_refs_new_items_totals_duplicates_nonfinite_and_blank_metadata(self):
        for mutate in (lambda o: o[0]["refs"].pop("price"), lambda o: o[1].update(item="B"),
                       lambda o: o.append(copy.deepcopy(o[0])), lambda o: o[0].update(item="Total"),
                       lambda o: o[0].update(quantity=float("nan")), lambda o: o[0].update(scope=pd.NA)):
            obs = copy.deepcopy(self.obs)
            mutate(obs)
            self.assertEqual(M.price_volume_bridge(obs)["status"], "gap")
        self.assertEqual(M.price_volume_bridge([])["status"], "gap")

    def test_residual_is_unexplained_and_mixed_units_are_not_added(self):
        obs = copy.deepcopy(self.obs)
        obs[-1]["revenue_yuan"] += 500
        result = M.price_volume_bridge(obs)
        self.assertEqual(result["status"], "unreconciled")
        self.assertAlmostEqual(result["effects"]["residual"], 0.05)
        self.assertAlmostEqual(result["bridge_gap"], 0)
        self.assertIn("unexplained", result["why"])
        mixed = self.obs + [observation("2024", "B"), observation("2025", "B")]
        mixed[2] = dict(mixed[2], quantity_unit="m2", price_unit="CNY/m2")
        mixed[3] = dict(mixed[3], quantity_unit="m2", price_unit="CNY/m2")
        self.assertEqual(M.price_volume_bridge(mixed)["status"], "gap")

    def test_product_mix_does_not_masquerade_as_pure_price(self):
        obs = [observation("2024", "A", 100, 10), observation("2025", "A", 50, 10),
               observation("2024", "B", 100, 30), observation("2025", "B", 150, 30)]
        r = M.price_volume_bridge(obs)
        self.assertEqual(r["status"], "ok")
        self.assertEqual(r["effects"]["price"], 0)
        self.assertAlmostEqual(r["effects"]["volume"], 0.1)
        self.assertIn("includes mix", r["mix"])

    def table(self):
        heads = ["period", "item", "quantity", "quantity unit", "unit price", "price unit", "revenue", "revenue unit", "months", "basis", "scope"]
        return pd.DataFrame([heads, ["2024", "A", 100, "kg", 20, "CNY/kg", 2, "CNY'000", 12, "Indicative adjusted", "Target"],
                             ["2025", "A", 120, "kg", 25, "CNY/kg", 3, "CNY'000", 12, "Indicative adjusted", "Target"]])

    def test_source_range_reads_cells_and_rejects_headers_or_hidden_sources(self):
        from fdd_utils.agent import explore as X
        frame = self.table()
        with mock.patch.object(X, "_sheet_or_fail", return_value=frame):
            r = M.price_volume_from_range(SimpleNamespace(), "Sales", "A1:K3")
            self.assertEqual(r["status"], "ok")
            self.assertIn("Sales!C2", r["sources"])
            self.assertIn("Sales!K3", r["sources"], "scope metadata is sourced too")
            self.assertAlmostEqual(r["details"][0]["revenue_yuan"][1], 3000)
            self.assertEqual(M.price_volume_from_range(None, "Sales", "A2:K3")["status"], "gap")
        with mock.patch.object(X, "_sheet_or_fail", side_effect=ValueError("hidden sheet: not evidence")):
            self.assertIn("hidden sheet", M.price_volume_from_range(None, "Sales", "A1:K3")["why"])

    def test_action_is_available_without_explore_and_working_paper_is_retained(self):
        from fdd_utils.agent import explore as X
        src = source(pd.DataFrame({"Description": ["Cash"], "2025": [10000]}))
        class Router:
            roles = ("primary",)
            def call_as(self, *args):
                return {"content": json.dumps({"actions": [{"action": "price_volume", "sheet": "Sales", "range": "A1:K3"}, {"action": "done"}]})}
        state = BookState()
        with offline_provider_block() as attempts, mock.patch.object(X, "_sheet_or_fail", return_value=self.table()):
            result = F.investigate(src, Router(), state=state, max_steps=1)
        self.assertEqual(attempts, [])
        self.assertEqual(result["metrics"]["price_volume"]["status"], "ok")
        self.assertIs(state.inquiry["metrics"], result["metrics"])
        self.assertIn("price_volume", [x["kind"] for x in result["steps"]])


class NetDebt(unittest.TestCase):
    def test_missing_cash_or_debt_period_is_not_zero_and_payables_are_not_loans(self):
        bs = pd.DataFrame({"Description": ["Long-term loans", "Cash", "Other payables", "Total liabilities"],
                           "2024": [1000000, None, 9000000, 10000000], "2025": [None, 50000, 9000000, 9000000]})
        metrics = {}
        F.panel(source(bs), metrics=metrics)
        paper = metrics["net_debt"]
        self.assertEqual(paper["parts"], ["Long-term loans"])
        self.assertIsNone(paper["periods"][0]["net_debt"])
        self.assertIsNone(paper["periods"][1]["identified_debt"])
        self.assertIsNone(paper["periods"][1]["net_debt"])
        text, _ = F.panel(source(bs))
        self.assertIn("never all liabilities", text)
        self.assertIn("No missing balance is zero", text)

    def test_generic_current_liabilities_are_not_automatically_loans(self):
        bs = pd.DataFrame({"Description": ["Long-term loans", "Non-current liabilities due within one year", "Cash"],
                           "2025": [1000000, 2000000, 100000]})
        metrics = {}
        F.panel(source(bs), metrics=metrics)
        self.assertEqual(metrics["net_debt"]["unclassified_current_portion"], ["Non-current liabilities due within one year"])
        self.assertIsNone(metrics["net_debt"]["periods"][0]["net_debt"])

    def test_no_identified_loans_is_not_a_zero_debt_assertion(self):
        bs = pd.DataFrame({"Description": ["Cash", "Total liabilities"], "2025": [100000, 500000]})
        m = {}
        F.panel(source(bs), metrics=m)
        self.assertIsNone(m["net_debt"]["periods"][0]["net_debt"])
        self.assertIsNone(m["net_debt"]["periods"][0]["identified_debt"])

    def test_old_saved_session_keeps_legacy_findings_and_adds_missing_areas_open(self):
        src = source(pd.DataFrame({"Description": ["Cash"], "2025": [10000]}))
        old = {"label": "Debt and debt-like items", "state": "cleared", "why": "legacy reviewed", "findings": []}
        finding = {"title": "Legacy", "what": "Kept", "accounts": [], "areas": ["debt"], "figures": []}
        state = BookState(areas={"debt": old}, findings=[finding], inquiry={"steps": [{"kind": "done", "text": "old"}]})
        class Router:
            roles = ("primary",)
            def call_as(self, *args):
                return {"content": '{"action":"done"}'}
        out = F.investigate(src, Router(), state=state, explore=True, max_steps=1)
        self.assertIs(out["findings"][0], finding)
        self.assertEqual(out["areas"]["debt"], old)
        for key in ("price_volume", "net_debt", "loans"):
            self.assertEqual(out["areas"][key]["state"], "not_looked")

    def test_older_findings_without_an_area_ledger_are_not_erased(self):
        src = source(pd.DataFrame({"Description": ["Cash"], "2025": [10000]}))
        kept = {"title": "Older finding", "what": "Retain this", "accounts": [], "figures": []}
        state = BookState(findings=[kept])
        class Router:
            roles = ("primary",)
            def call_as(self, *args):
                return {"content": '{"action":"done"}'}
        out = F.investigate(src, Router(), state=state, explore=True, max_steps=1)
        self.assertIs(out["findings"][0], kept)
        self.assertEqual(set(out["areas"]), set(F.AREA_LABEL))


class RealBook(unittest.TestCase):
    @unittest.skipUnless((ROOT / "real-book-a.databook.xlsx").exists(), "real workbook not present")
    def test_real_source_reclassification_restricted_cash_loan_notes_and_price_volume_gap(self):
        from fdd_utils.agent.session import SourceSession
        with offline_provider_block() as attempts:
            src = SourceSession.load(str(ROOT / "real-book-a.databook.xlsx"))
            metrics = {}
            text, _ = F.panel(src, metrics=metrics)
        self.assertEqual(attempts, [])
        debt = metrics["net_debt"]
        self.assertEqual(debt["unclassified_current_portion"], [])
        self.assertIn("Non-current liabilities due within one year", debt["parts"])
        latest = debt["periods"][-1]
        self.assertAlmostEqual(latest["identified_debt"], 19887.0)
        self.assertAlmostEqual(latest["book_cash"], 790.1)
        self.assertAlmostEqual(latest["net_debt"], 19096.9)
        self.assertGreater(latest["adjusted_indicative_net_debt"], latest["net_debt"])
        self.assertTrue(any(x["source"] == "Cash!AB11" for x in debt["cash_restrictions"]))
        self.assertTrue(any(x["source"] == "Long-term loans!Z5" and "refinancing" in x["text"] for x in debt["terms"]))
        self.assertFalse(any(x["source"].startswith("Financials!") for x in debt["terms"]))
        self.assertTrue(debt["interest_evidence"])
        self.assertEqual(metrics["price_volume"]["status"], "gap")
        self.assertEqual(metrics["price_volume"]["figures"], [])
        self.assertIn("occupied area-days", metrics["price_volume"]["why"])
        self.assertIn("Operating income!X56", metrics["price_volume"]["sources"])
        self.assertTrue(any("Other payables" in x and "OP!" in x for x in metrics["cues"]))
        self.assertTrue(any("MATERIAL MOVEMENT CUE Cash" in x and "Cash row" in x for x in metrics["cues"]))
        self.assertIn("secured status/collateral", text)
        self.assertIn("contractual maturity", text)
        self.assertIn("not a contractual rate", text)


if __name__ == "__main__":
    unittest.main()
