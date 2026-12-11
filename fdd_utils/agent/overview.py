"""The executive summary of each statement, written from the finished paragraphs and checked like them.

The deck's summary band held, on the agent path, a splice of each account's first sentence. This writes it instead: one call
per statement, given every finished account's latest balance and movement (with their refs) and its verified opening sentence.
Each sentence names its account and cites that account's refs, so the verifier checks it against that account's evidence,
exactly as a paragraph sentence is checked. A sentence that fails gets one repair; what still fails is left out, and the
result says how many were. About three thousand tokens in and a few hundred out per statement, so the stronger model is the
default and the cheaper one can be compared at almost no cost.
"""
from __future__ import annotations

import json
import re
from typing import Any, Dict, List, Optional

from ..ai import claims as cl
from ..ai import evidence_contract as ec
from . import harness as H

SECTIONS = {"BS": "资产负债表", "IS": "利润表"}
#: what write_overview asks the model for; a band written at less than OVERVIEW_FLOOR of it is not used (see too_short)
DEFAULT_CHARS = 140
OVERVIEW_FLOOR = 0.5


def overview_prompt(section: str, language: str, chars: int) -> str:
    chinese = language in ("Chi", "Chn")
    name = SECTIONS[section] if chinese else {"BS": "balance sheet", "IS": "income statement"}[section]
    size = f"at most {chars} Chinese characters" if chinese else f"at most {max(40, chars * 3 // 4)} words"
    return (
        f"You write the executive summary of the {name} section of a financial due diligence report, {size}, in "
        f"{'简体中文' if chinese else 'English'}.\n"
        "ACCOUNTS lists each finished account: its latest balance and movement (with refs) and the opening of its verified\n"
        "paragraph. Lead with what matters most to a buyer: the largest balances, the largest movements, and items the\n"
        + ("paragraphs flag. Amounts as 万元 or 亿元 with one decimal; periods as the account's period label gives them.\n" if chinese else
           "paragraphs flag. Amounts in CNY as the paragraphs write them (CNY5.98 million, CNY190.1 million, CNY598k; never 万元 or 亿元; ACCOUNTS gives\n"
           "万元, 100万元 = CNY1 million); periods as the account's period label gives them. No Chinese character in the text.\n") +
        "Every sentence is one claim about ONE account and cites only that account's refs. No refs or internal names in the text.\n"
        "Every sentence NAMES its account in the text, in the account's own name (as ACCOUNTS gives it, or its usual name in the\n"
        "report's language), so that a reader of the summary alone knows what each figure is; a figure of one account is never\n"
        "written under the name of another.\n"
        + (("For the income statement, lead with " + ("营业收入 and 营业成本" if chinese else "operating income and operating costs") +
            " (the direction and the size), then the expense and profit lines\n"
            "that moved most, each with its direction.\n") if section == "IS" else "") +
        'Reply with exactly one JSON object: {"claims": [{"account": "<account>", "kind": "amount|movement|descriptive", '
        '"text": "...", "periods": [ISO dates], "cites": ["F/D refs of that account"]}]}'
    )


def eligible(session: Any, key: str, cand: Any) -> bool:
    """A paragraph the overview may be written from: every sentence verified or, with agent.harness "grade", no sentence a fact of the databook
    contradicts. An orange paragraph is in the deck for a person to read; the overview takes the account's balance and movement from the facts and
    its words from the sentences that did verify, so it stands on nothing the paragraph's orange sentences say. Until 2026-12-11 only an account
    with every sentence verified was an input, and the accounts of a real balance sheet that carried one orange sentence each (the largest ones)
    were left out of it, so that its band was one small account's sentence of 36 characters (review of 1e0f2ca)."""
    if cand is None or getattr(cand, "invalid_reason", ""):
        return False                    # a paragraph the sources moved away from: its sentences are about figures that are no longer there
    if getattr(cand, "validated", False):
        return True
    if not H.on(session, "grade") or not getattr(cand, "claims", None) or not getattr(cand, "outcome", None):
        return False
    from .export import kept_claims
    result = cl.to_legacy_result(key, cand.claims, cand.outcome, flags=getattr(cand, "flags", None), grade=True, kept=kept_claims(cand))
    return not any(r.get("category") == "hallucination" for r in ((result.get("agent_4_validation") or {}).get("clause_reviews") or []))


def too_short(text: str, language: str, chars: int = DEFAULT_CHARS) -> bool:
    """A written overview under half of what the model was asked for. One that short (36 characters for a balance sheet whose band holds 300) is a
    band that reads as unfinished; the exporter's own splice of each account's first sentence is used instead and the delivery says so."""
    chinese = str(language or "").strip().lower() in ("chi", "chn", "chinese", "zh")        # the codes session.language and the exporter accept
    size = len(re.sub(r"\s+", "", str(text or ""))) if chinese else len(str(text or "").split())
    wanted = chars if chinese else max(40, chars * 3 // 4)
    return size < OVERVIEW_FLOOR * wanted


def _account_line(session: Any, key: str, labels: Dict[str, str]) -> Optional[Dict[str, Any]]:
    c = session.contracts.get(key)
    cand = session.candidates.get(key)
    if c is None or cand is None or not eligible(session, key, cand) or not c.periods:
        return None
    cl.standard_derived(c)
    latest = c.periods[-1]
    total = next((f for f in c.facts if f["period"] == latest and f["role"] == ec.ROLE_TOTAL and f["basis"] == ec.BASIS_ADJUSTED), None)
    if total is None or abs(float(total["value"])) < 0.5:
        return None                     # a nil balance is not a summary point ("营业外支出为0.0万元" on the client file)
    move = next((d for d in c.derived if d.get("kind") == cl.KIND_MOVEMENT and (d.get("periods") or [])[-1:] == [latest]
                 and d.get("valid", True)), None)
    verified = [cl_text for cl_text, v in zip((x.get("text") for x in cand.claims), cand.outcome.get("verdicts") or [])
                if v.get("verdict") in ("verified", "verified_inference")]
    line = {"account": key, "period_label": labels.get(latest, latest),
            "balance": {"ref": total["ref"], "period": latest, "wan": cl._wan(total["value"])},
            "paragraph": "".join(str(t) for t in verified[:2])[:180],
            "flags": len(cand.flags or [])}
    if move is not None:
        line["movement"] = {"ref": move["ref"], "periods": move.get("periods"), "wan": cl._wan(float(move.get("value") or 0)),
                            "pct": move.get("pct")}
    return line


def _account_names(session: Any, key: str) -> List[str]:
    """What a sentence may call the account: its key, and the names the mapping gives it (aliases, both languages)."""
    names = [key]
    mappings = getattr(session, "mappings", None) or {}
    try:
        from ..workbook import find_mapping_key
        mapped = find_mapping_key(key, mappings)
    except Exception:                                                   # noqa: BLE001  a mapping that cannot be read leaves the key alone
        mapped = None
    if mapped:
        names.append(str(mapped))
        aliases = (mappings.get(mapped) or {}).get("aliases") or []
        names.extend([aliases] if isinstance(aliases, str) else [str(a) for a in aliases])
    return [n for n in dict.fromkeys(re.sub(r"\s+", "", n).lower() for n in names) if len(n) >= 2]


def names_account(text: str, names: List[str]) -> bool:
    """The text carries one of the names. A short Latin name (OP, AR) is a word of its own, so that 'operating income' is not 'OP'."""
    low = re.sub(r"\s+", "", str(text or "")).lower()
    spaced = str(text or "").lower()
    for name in names:
        if name.isascii() and len(name) <= 4:
            if re.search(r"(?<![a-z])" + re.escape(name) + r"(?![a-z])", spaced):
                return True
        elif name in low:
            return True
    return False


def _check(session: Any, claims: List[Dict[str, Any]], allowed: Dict[str, set]) -> List[Dict[str, Any]]:
    """Each claim against its own account's evidence; refs outside what that account was shown fail, and so does a sentence that does
    not name the account whose refs it cites (2026-12-09: the figure of one line sat under the name of a fixed-asset summary, and every
    check passed, because the figure was the cited account's and the name was nobody's)."""
    out = []
    for claim in claims:
        key = session.resolve_account(str(claim.get("account") or "")) or ""
        cites = [str(r) for r in claim.get("cites") or []]
        if key not in allowed or not cites or any(r not in allowed[key] for r in cites):
            out.append({"verdict": "failed", "findings": [{"code": "UNKNOWN_REF", "severity": "failed", "dimension": "citations",
                                                           "message": "cite only the refs listed for that account"}]})
            continue
        names = _account_names(session, key)
        if not names_account(str(claim.get("text") or ""), names):
            out.append({"verdict": "failed", "findings": [{"code": "SUBJECT_NOT_NAMED", "severity": "failed", "dimension": "citations",
                                                           "message": f"the sentence cites {key} and must say so: name it in the text ({key})"}]})
            continue
        c = session.contracts[key]
        periods = sorted({p for r in cites for p in ((c.fact(r) or {}).get("periods") or [(c.fact(r) or {}).get("period")]) if p})
        out.append(cl.verify_claim(dict(claim, account=key, cites=cites, periods=periods or list(claim.get("periods") or [])),
                                   session.contracts))
    return out


#: a figure with a decimal or a thousands comma, or a whole number that stands before a unit ("10万元", "CNY598k"), which the first form missed
_AMOUNT_TOKEN = re.compile(r"\d[\d,]*\.\d+|\d{1,3}(?:,\d{3})+|\d+(?=\s*(?:万|亿|元|million|billion|k\b))")


#: words and characters that carry no fact of their own: a sentence that differs from an earlier one by these alone says the same thing
_STOP_WORDS = frozenset({"a", "an", "the", "in", "on", "at", "of", "for", "to", "by", "and", "or", "was", "were", "is", "are", "be", "been", "as", "with", "from",
                        "that", "which", "its", "it", "this", "these", "month", "ended"})
_NEGATIONS = frozenset("未无不非没否")


def _letters(text: str) -> set:
    """What a sentence says besides its figures, as units that can be compared: the characters of Chinese text, the pair of characters around each
    negation (未确认 is not 已确认), and the words of the rest with a plural taken off ("month" and "months" are one) and the words that carry nothing
    left out. A set of single characters alone read "目标公司未确认4,509.8万元利润分配" as said by "未分配利润累计亏损4,509.8万元，目标公司已确认利润分配"
    (未 is in 未分配) and dropped the opposite sentence (a review of 59763de); pairs of all neighbouring characters, the first version, let a short new fact
    at the end of a repeated sentence ("，逾期", "已全部受限", "... nil") count as a repeat because it added two pairs (review of fc289d7) and then split
    a plain paraphrase into new units ("2024年度…为10万元" and "2024年…10万元")."""
    bare = re.sub(r"[\d,.%:：，。；;、()（）]", " ", text.lower())
    units = {ch for ch in bare if "\u4e00" <= ch <= "\u9fff"}
    for run in re.findall(r"[\u4e00-\u9fff]+", bare):
        units |= {run[i:i + 2] for i in range(len(run) - 1) if run[i] in _NEGATIONS or run[i + 1] in _NEGATIONS}
    units |= {w for w in ((w[:-1] if len(w) > 3 and w.endswith("s") else w) for w in re.findall(r"[a-z]+", bare)) if w not in _STOP_WORDS}
    return units


def kept_sentences(claims: List[Dict[str, Any]], verdicts: List[Dict[str, Any]], budget: float) -> List[tuple]:
    """The verified sentences that go into the band: each once, in the order written, up to the band's size. A sentence is left out when it says
    again what an earlier one said: the same text, or the same amounts about the same cited figures (the same operating costs written twice as "the
    1 month ended" and "the 1 months ended" on a client deck, 2026-12-11)."""
    kept: List[tuple] = []
    seen: set = set()
    said: List[tuple] = []                       # (account, amounts, cites, letters) of each kept sentence
    used = 0
    for c, v in zip(claims, verdicts):
        text_ = str(c.get("text") or "").strip()
        if v.get("verdict") not in ("verified", "verified_inference") or text_ in seen:
            continue                # a sentence written twice was kept twice on the client file
        account = str(c.get("account") or "")
        amounts, cites, letters = frozenset(_AMOUNT_TOKEN.findall(text_)), frozenset(c.get("cites") or []), _letters(text_)
        # Again, and not another sentence: the same ACCOUNT (a ref is only meant within its account: F1 of the long-term loans is not F1 of the
        # loans due in a year, review of 2026-12-11), the same amounts out of the same cited figures, and nothing said in it that the earlier one did
        # not say (a second sentence about the same 1.90亿元 that gives the security and says nothing is overdue is new). "Nothing" is no new
        # character of Chinese text and no new word (a plural is not one): a share of the sentence let "... is frozen" and "已全部受限" go unsaid, and a
        # count of new pairs of letters let "，逾期" go (reviews of 1e0f2ca and fc289d7, 2026-12-11).
        if amounts and any(account == acct and amounts <= a and cites <= k and not (letters - seen_letters)
                           for acct, a, k, seen_letters in said):
            continue
        if kept and used + len(text_) > budget * 1.15:
            break                   # the band's size, not the prompt's request: one model wrote 271 characters for 140
        kept.append((c, v))
        seen.add(text_)
        said.append((account, amounts, cites, letters))
        used += len(text_)
    return kept


def write_overview(session: Any, router: Any, *, role: str, language: str, accounts: List[str], period_labels: Dict[str, Dict[str, str]],
                   chars: int = DEFAULT_CHARS) -> Dict[str, Any]:
    """{section: {"text", "claims", "dropped", "calls", "error"}} for BS and IS, written by `role` (primary / escalation)."""
    result: Dict[str, Any] = {}
    for section in SECTIONS:
        lines = [x for x in (_account_line(session, k, period_labels.get(k) or {}) for k in accounts
                             if str(session.contracts[k].statement_type or "").upper().startswith(section)) if x]
        entry: Dict[str, Any] = {"text": "", "claims": [], "dropped": 0, "calls": 0, "error": "", "accounts": len(lines)}
        result[section] = entry
        if not lines:
            continue
        allowed = {x["account"]: {x["balance"]["ref"]} | ({x["movement"]["ref"]} if "movement" in x else set()) for x in lines}
        system = overview_prompt(section, language, chars)
        user = "ACCOUNTS:\n" + "\n".join(json.dumps(x, ensure_ascii=False, separators=(",", ":")) for x in lines)
        claims: List[Dict[str, Any]] = []
        verdicts: List[Dict[str, Any]] = []
        for attempt in range(2):
            try:
                reply = router.call_as(role, system, user, 900, "overview")
            except Exception as exc:                                    # noqa: BLE001
                entry["error"] = f"{type(exc).__name__}: {str(exc)[:200]}"
                break
            entry["calls"] += 1
            text = str((reply or {}).get("content") or "")
            m = re.search(r"\{.*\}", text, re.S)
            try:
                data = json.loads(m.group(0)) if m else {}
            except ValueError:
                data = {}
            new = [c for c in (data.get("claims") or []) if isinstance(c, dict) and c.get("text")]
            if attempt == 0:
                claims = new
            else:                                   # a repair replaces only the claims that failed
                bad = [n for n, v in enumerate(verdicts) if v.get("verdict") not in ("verified", "verified_inference")]
                for n, c in zip(bad, new):
                    claims[n] = c
            verdicts = _check(session, claims, allowed)
            failed = [(n, v) for n, v in enumerate(verdicts) if v.get("verdict") not in ("verified", "verified_inference")]
            if not failed or not claims:
                break
            user = (user + "\n\nREJECTED (rewrite each, same order, as {\"claims\": [...]}):\n"
                    + "\n".join(f"  [{n}] {claims[n].get('text')} -- " + "; ".join(f.get("message", "")[:160] for f in v.get("findings") or []
                                                                                 if f.get("severity") in ("failed", "review"))
                                for n, v in failed))
        budget = chars if language in ("Chi", "Chn") else chars * 4      # the band holds about this much (English: ~4 chars a word)
        kept = kept_sentences(claims, verdicts, budget)
        joiner = "" if language in ("Chi", "Chn") else " "
        entry.update(text=joiner.join(str(c["text"]).strip() for c, _v in kept), claims=[c for c, _v in kept],
                     dropped=len(claims) - len(kept))
    return result
