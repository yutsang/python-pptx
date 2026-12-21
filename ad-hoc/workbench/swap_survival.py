"""How often a sentence the verifier passes still passes with two of its amounts exchanged (the third review of 2026-12-20, A.5 and 7.2). Free, no model.

    python ad-hoc/workbench/swap_survival.py [-v]

The corpus is every sentence the unit tests of SUITES see come out `verified` (claims.verify_claim watched while they run), the same sentence on the same
evidence counted once, a sentence held with a second model's verdict (`judged`) left out. Each two of its amounts of different value are exchanged and the
sentence is verified again on the same evidence (claims._verify_claim, so verify_claim's own exchange check does not run on the exchanged text).

Two rates, the review's: of the exchanges tried, how many still pass; of the sentences with two different amounts, how many have an exchange that passes. The
review measured 15.9% and 40.0% on 7490578, the code before stage 0; this script gives the same 186 of 1,173 and 84 of 210 on that commit in a clean clone.
A third count is what R_PERIOD and R_LINE would hold back if claims.STRUCTURAL_SEVERITY were "review": an exchange that passes and that one of them
notices, and the verified sentences themselves that one of them notices. -v prints each exchange that passes and no rule notices.
"""
from __future__ import annotations

import hashlib
import io
import json
import sys
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
for p in (str(ROOT), str(HERE)):
    if p not in sys.path:
        sys.path.insert(0, p)

from fdd_utils.ai import claims as cl  # noqa: E402

SUITES = ("test_claims", "test_agent_research", "test_adaptive_research", "test_bridge_contract", "test_nav_qoe_research")
#: classes left out of the corpus. The measurement takes every sentence it is given as right, so that its exchange is a wrong one; these classes verify
#: sentences they know to be wrong (what the structural rules are for), and a wrong sentence exchanged is the right one, which passes. Counted, they raised the
#: rates to 16.6% and 41.2% with nothing in the verifier changed (2026-12-20: eleven new pairs, all from this class, and none of the review's 186 gone).
EXCLUDED = ("test_claims.StructuralRulesNoticeWhatTheVerdictPasses",)
#: the review's measurement on 7490578, in a clean clone (no template: the tests that export a deck skip, as in CI). A checkout with the template has a few
#: more sentences (186 of 1,176 and 84 of 213 on the code of 2026-12-20). test_swap_survival held the counts as well as the rates until 2026-12-21: a clean clone was
#: exactly at the baseline, and one sentence fewer in a corpus (another pandas, a skipped test) would move a rate past it with nothing in the verifier changed. It now
#: holds the rates only (regressions): the corpus is the unit tests' own sentences, so a test that is added for a fix adds sentences, and exchanges that survive with
#: them, while the rate falls; held to 186 the ceiling failed the third feedback's own N3 fix (188 of 1,188, 15.8%), and it would have failed any change that makes
#: the verifier read more amounts. The counts are printed (report).
BASELINE = {"tried": 1173, "survived": 186, "with_pair": 210, "sentences_survived": 84, "by_exchange": 186 / 1173, "by_sentence": 84 / 210}
#: how far above the review's rates a measurement may be (half a point: a corpus that shrank by a sentence or two moves a rate that far with nothing changed)
RATE_SLACK = 0.005
RULES = ("R_PERIOD", "R_LINE")


#: which file the evidence was read from, not what it says: a test that writes its workbook again writes a new timestamp into it, so with these in the key the
#: corpus was 550 to 560 sentences from one run to the next (two tests in the same second were one case, a second apart two)
_PROVENANCE = ("workbook_sha256", "source_version")


def _content(x):
    if isinstance(x, dict):
        return {k: _content(v) for k, v in x.items() if k not in _PROVENANCE}
    if isinstance(x, (list, tuple)):
        return [_content(v) for v in x]
    return x


def _evidence(contracts, args, kwargs) -> str:
    """The same sentence on the same evidence is one case, whichever test asked."""
    try:
        blob = json.dumps(_content([{name: c.to_dict() for name, c in sorted(contracts.items())}, args, kwargs]), sort_keys=True, default=str)
    except Exception:                                   # a contract that does not serialise is its own case
        blob = str(id(contracts))
    return hashlib.sha1(blob.encode("utf-8")).hexdigest()


def _without(suite, excluded) -> unittest.TestSuite:
    out = unittest.TestSuite()
    for test in suite:
        if isinstance(test, unittest.TestSuite):
            out.addTest(_without(test, excluded))
        elif test.id().rsplit(".", 1)[0] not in excluded:           # module.Class.test_method: the class is what is left out
            out.addTest(test)
    return out


def collect(suites=SUITES, excluded=EXCLUDED) -> list:
    """(claim, contracts, args, kwargs) of each sentence the suites see verified, once, in the order of their text."""
    seen, real = [], cl.verify_claim

    def spy(claim, contracts, *args, **kwargs):
        out = real(claim, contracts, *args, **kwargs)
        if out.get("verdict") == "verified" and not claim.get("judged"):
            seen.append((json.loads(json.dumps(claim, default=str)), contracts, args, kwargs))
        return out

    cl.verify_claim = spy
    try:
        for name in suites:
            tests = _without(unittest.defaultTestLoader.loadTestsFromName(name), excluded)
            unittest.TextTestRunner(stream=io.StringIO(), verbosity=0).run(tests)
    finally:
        cl.verify_claim = real
    cases: dict = {}
    for claim, contracts, args, kwargs in seen:
        key = (str(claim.get("account")), str(claim.get("text")), json.dumps(claim.get("cites") or [], default=str), _evidence(contracts, args, kwargs))
        cases.setdefault(key, (claim, contracts, args, kwargs))
    return sorted(cases.values(), key=lambda c: str(c[0].get("text")))


def exchanges(text: str) -> list:
    """Each two amounts of different value, exchanged: the text it gives (the pairs claims._exchanges_that_pass tries)."""
    spans = sorted(cl.text_amounts(text), key=lambda s: s["start"])
    out = []
    for i, x in enumerate(spans):
        for y in spans[i + 1:]:
            if x["end"] > y["start"] or abs(abs(x["value"]) - abs(y["value"])) <= max(x["tolerance"], y["tolerance"]) + 1.0:
                continue
            out.append(text[:x["start"]] + text[y["start"]:y["end"]] + text[x["end"]:y["start"]] + text[x["start"]:x["end"]] + text[y["end"]:])
    return out


def measure(cases, verbose: bool = False) -> dict:
    n = {"sentences": len(cases), "with_pair": 0, "tried": 0, "survived": 0, "sentences_survived": 0, "noticed": 0, "unnoticed_sentences": 0, "flagged": 0}
    for claim, contracts, args, kwargs in cases:
        own = cl._verify_claim(claim, contracts, *args, **kwargs)
        n["flagged"] += any(s.get("code") in RULES for s in own.get("structural") or [])      # a sentence taken as right that a rule notices
        swaps = exchanges(str(claim.get("text") or ""))
        n["with_pair"] += bool(swaps)
        hit = unnoticed = False
        for swapped in swaps:
            n["tried"] += 1
            v = cl._verify_claim(dict(claim, text=swapped), contracts, *args, **kwargs)
            if v.get("verdict") != "verified":
                continue
            n["survived"] += 1
            hit = True
            if any(s.get("code") in RULES for s in v.get("structural") or []):
                n["noticed"] += 1
            else:
                unnoticed = True
                if verbose:
                    print("  ", claim.get("text"), "\n     ->", swapped)
        n["sentences_survived"] += hit
        n["unnoticed_sentences"] += unnoticed
    n["by_exchange"] = n["survived"] / max(n["tried"], 1)
    n["by_sentence"] = n["sentences_survived"] / max(n["with_pair"], 1)
    n["unnoticed_by_exchange"] = (n["survived"] - n["noticed"]) / max(n["tried"], 1)
    n["unnoticed_by_sentence"] = n["unnoticed_sentences"] / max(n["with_pair"], 1)
    return n


def regressions(n: dict, baseline: dict = BASELINE, slack: float = RATE_SLACK) -> list:
    """What a measurement says is worse than the review's: a rate more than `slack` above the baseline's, one line each; [] when neither is. The counts are not compared
    (the note at BASELINE): more sentences in the corpus and more exchanges that survive are no regression while the rates do not rise."""
    out = []
    for key, what in (("by_exchange", "exchanges"), ("by_sentence", "sentences with two different amounts")):
        if n[key] > baseline[key] + slack:
            out.append(f"{100 * n[key]:.1f}% of the {what} still pass, more than {100 * slack:.1f} points above the review's {100 * baseline[key]:.1f}%")
    return out


def report(n: dict) -> str:
    return (f"swap survival: {n['survived']} of {n['tried']} exchanges still verified ({100 * n['by_exchange']:.1f}%, baseline "
            f"{100 * BASELINE['by_exchange']:.1f}%), in {n['sentences_survived']} of {n['with_pair']} sentences with two different amounts "
            f"({100 * n['by_sentence']:.1f}%, baseline {100 * BASELINE['by_sentence']:.1f}%); {n['sentences']} verified sentences. "
            f"R_PERIOD/R_LINE notice {n['noticed']} of the {n['survived']}: as findings they would leave {100 * n['unnoticed_by_exchange']:.1f}% "
            f"and {100 * n['unnoticed_by_sentence']:.1f}%, and hold back {n['flagged']} of the {n['sentences']} verified sentences themselves")


if __name__ == "__main__":
    print(report(measure(collect(), verbose="-v" in sys.argv)))
