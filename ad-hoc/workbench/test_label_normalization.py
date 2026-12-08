"""The label normalization the sheet resolver scores with (workbook/resolver.py), now cached (2026-12-08, speed work order item D).

    python ad-hoc/workbench/test_label_normalization.py

It is a pure function of the text, asked for the same sheet names and aliases tens of thousands of times a book. The cache must give what
the function gave before for any input a caller can pass, not only strings.
"""
from __future__ import annotations

import re
import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))

from fdd_utils.workbook import resolver  # noqa: E402


def before_the_cache(text) -> str:
    """The function as it was written before it was cached."""
    if not text:
        return ""
    normalized = str(text).strip().lower()
    normalized = normalized.replace("&", " and ")
    normalized = re.sub(r"[\W_]+", " ", normalized, flags=re.UNICODE)
    normalized = re.sub(r"\bexpenses\b", "expense", normalized)
    normalized = re.sub(r"\bpayables\b", "payable", normalized)
    normalized = re.sub(r"\breceivables\b", "receivable", normalized)
    normalized = re.sub(r"\bproperties\b", "property", normalized)
    normalized = re.sub(r"\s+", " ", normalized).strip()
    return normalized


INPUTS = ["Accounts Receivables", "  Other  Payables_(Related) ", "Non-current assets & liabilities", "Investment Properties", "Selling expenses",
          "应收账款", "其他应付款—关联方", "Cash 货币资金", "", " ", None, 0, 0.0, float("nan"), 12, 3.5, ["a", "b"], ("x",), "Tax\tand\nSurcharge",
          "ＡＢＣ　全角", "a_b-c.d", "PAYABLES payables Payables", "Receivables.", "propertiesX properties"]


class Normalization(unittest.TestCase):
    def test_every_kind_of_input_gives_what_it_gave_before_the_cache(self):
        for text in INPUTS:
            with self.subTest(repr(text)):
                self.assertEqual(resolver._normalize_label(text), before_the_cache(text))
                self.assertEqual(resolver._normalize_label(text), before_the_cache(text), "and the second time, from the cache")

    def test_the_scores_that_decide_a_mapping_are_those_of_the_uncached_function(self):
        pairs = [("Accounts receivables", "应收账款"), ("Other payables", "Other payable"), ("Non current assets", "Current assets"),
                 ("Cash", "Cash and cash equivalents"), ("应付账款", "应付账款明细"), ("Taxes payable", "Tax payable")]
        scored = [resolver._score_candidate(a, b) for a, b in pairs]
        resolver._normalize_label_text.cache_clear()
        self.assertEqual([resolver._score_candidate(a, b) for a, b in pairs], scored)

    def test_the_cache_is_used_and_is_bounded(self):
        resolver._normalize_label_text.cache_clear()
        for _ in range(3):
            resolver._normalize_label("Accounts Receivables")
        info = resolver._normalize_label_text.cache_info()
        self.assertEqual((info.hits, info.misses), (2, 1))
        self.assertIsNotNone(info.maxsize, "a server that stays up across uploads must not keep every label it ever saw")


if __name__ == "__main__":
    unittest.main()
