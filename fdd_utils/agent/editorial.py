"""agent.harness "editor": one editorial reading of the finished book, by a model, before the deck is made.

The owner, 2026-12-10 (and a reviewer's A.8): each account is written alone, so nothing reads the paragraphs side by side. This reads every
finished paragraph of a statement together, as the senior on the engagement reads a report, and says what a person should settle: a point made
twice under two accounts, a sentence that states as fact what the book only suggests, a basis (before or after adjustment) that changes between
accounts, a question to put to management that no paragraph asks. It follows the structure a due diligence paragraph has:

    key observation -> the facts and figures that support it -> what drives it -> what it means for the transaction

and says where one of those is missing; it never invents the missing part.

It rewrites nothing. Its notes sit beside the paragraphs (the page, the delivery sidecar as information, harness_report) and the person decides.
Python holds every note: the account is one that was written, a sentence it points at is the sentence's number, a kind is one of KINDS, and an
amount the note writes is one the paragraphs or the evidence carry (harness.untraced_amounts); a note that fails any of it is dropped, and the
result says how many.
"""
from __future__ import annotations

import json
import re
from typing import Any, Dict, List, Optional

from ..ai import claims as cl
from . import harness as H

SECTIONS = {"BS": "资产负债表", "IS": "利润表"}
KINDS = ("repeat", "basis", "inference", "missing", "confirm", "wording")
MAX_NOTES = 8
MAX_NOTE_CHARS = 240

SYSTEM = (
    "You are the senior editor of a financial due diligence report, reading the finished paragraphs of ONE statement side by side before it\n"
    "goes to the client. Each paragraph was written alone and every figure in it was checked against the workbook; you do not check figures.\n"
    "You say what a person should settle before the report goes out. A good paragraph runs: key observation, the facts and figures that\n"
    "support it, what drives it, what it means for the buyer. Note, with the kind:\n"
    "  repeat     the same point made under two accounts (name both accounts)\n"
    "  basis      a figure on the tab's own basis beside one on the adjusted basis, or the basis not said, so two accounts cannot be compared\n"
    "  inference  a sentence that states as fact what the paragraph only suggests (a cause no note gives, a judgement of quality)\n"
    "  missing    a paragraph that has the figures but not what drives them, or not what they mean for the buyer\n"
    "  confirm    a question to put to management that the paragraphs raise and none asks\n"
    "  wording    a sentence a reader will misread (a subject left out, a figure without its period)\n"
    "Rules: at most {n} notes in all, the ones that matter most first. A note names its account exactly as ACCOUNTS gives it and, when it is about\n"
    "one sentence, that sentence's number. A note is one sentence of at most {chars} characters. Write an amount only if it is written in the\n"
    "paragraphs you were given; never compute one. Do not praise, do not restate a paragraph, do not propose new figures. If the paragraphs need\n"
    "nothing, reply with an empty list.\n"
)
PROTOCOL = (
    'Reply with exactly ONE JSON object: {"notes": [{"account": "<account>", "sentence": <number or null>, "kind": "repeat|basis|inference|missing|confirm|wording", '
    '"note": "<what to settle>", "ask": "<what to ask management, or empty>", "also": "<the other account, for repeat, or empty>"}]}\n'
)


def _paragraphs(session: Any, accounts: List[str], section: str) -> Dict[str, Dict[str, Any]]:
    out: Dict[str, Dict[str, Any]] = {}
    for key in accounts:
        contract = session.contracts.get(key)
        candidate = session.candidates.get(key)
        if contract is None or candidate is None or not candidate.claims:
            continue
        if not str(getattr(contract, "statement_type", "") or "").upper().startswith(section):
            continue
        status = []
        for n, verdict in enumerate(candidate.outcome.get("verdicts") or []):
            status.append({"verified": "ok", "verified_inference": "inference", "failed": "refused", "unverified": "unchecked"}.get(verdict.get("verdict"), "?"))
        out[key] = {"claims": candidate.claims, "status": status, "unresolved": list(getattr(candidate, "unresolved", []) or [])}
    return out


def prompt_for(paragraphs: Dict[str, Dict[str, Any]]) -> str:
    lines = ["ACCOUNTS:"]
    for key, p in paragraphs.items():
        lines.append(f"## {key}")
        for n, claim in enumerate(p["claims"]):
            mark = p["status"][n] if n < len(p["status"]) else "?"
            lines.append(f"  [{n}] ({mark}) {str(claim.get('text') or '').strip()}")
    return "\n".join(lines)


def _pool(session: Any, key: str, paragraphs: Dict[str, Dict[str, Any]]) -> List[Any]:
    """What an amount in a note may come from: the paragraphs it was given (the note may repeat a figure of any of them)."""
    return [str(c.get("text") or "") for p in paragraphs.values() for c in p["claims"]]


def clean(session: Any, reply: Optional[Dict[str, Any]], paragraphs: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
    """{"notes": [...], "dropped": n, "reasons": {...}} from the model's reply, every note held to what Python can see."""
    notes: List[Dict[str, Any]] = []
    reasons: Dict[str, int] = {}

    def drop(why: str) -> None:
        reasons[why] = reasons.get(why, 0) + 1
    seen = set()
    for item in (reply or {}).get("notes") or []:
        if not isinstance(item, dict):
            drop("not an object")
            continue
        key = session.resolve_account(str(item.get("account") or ""))
        if key is None or key not in paragraphs:
            drop("account not written")
            continue
        kind = str(item.get("kind") or "").strip().lower()
        if kind not in KINDS:
            drop("kind")
            continue
        sentence = item.get("sentence")
        if sentence in ("", None):
            sentence = None
        else:
            try:
                sentence = int(sentence)
            except (TypeError, ValueError):
                drop("sentence number")
                continue
            if not 0 <= sentence < len(paragraphs[key]["claims"]):
                drop("sentence number")
                continue
        note = re.sub(r"\s+", " ", str(item.get("note") or "")).strip()
        ask = re.sub(r"\s+", " ", str(item.get("ask") or "")).strip()
        if not note or len(note) > MAX_NOTE_CHARS or len(ask) > MAX_NOTE_CHARS:
            drop("length")
            continue
        also = session.resolve_account(str(item.get("also") or "")) if str(item.get("also") or "").strip() else None
        if kind == "repeat" and (also is None or also == key or also not in paragraphs):
            drop("repeat names no second account")
            continue
        if H.untraced_amounts(note + " " + ask, _pool(session, key, paragraphs)):
            drop("an amount no paragraph writes")
            continue
        ident = (key, sentence, kind)
        if ident in seen:
            drop("repeat of a note")
            continue
        seen.add(ident)
        notes.append({"account": key, "sentence": sentence, "kind": kind, "note": note, "ask": ask, **({"also": also} if also else {})})
        if len(notes) >= MAX_NOTES:
            break
    return {"notes": notes, "dropped": sum(reasons.values()), "reasons": reasons}


def review(session: Any, router: Any, *, role: str, accounts: List[str]) -> Dict[str, Any]:
    """{section: {"notes", "dropped", "reasons", "calls", "error", "accounts"}} for BS and IS; one call a statement by `role`."""
    result: Dict[str, Any] = {}
    for section in SECTIONS:
        paragraphs = _paragraphs(session, accounts, section)
        entry: Dict[str, Any] = {"notes": [], "dropped": 0, "reasons": {}, "calls": 0, "error": "", "accounts": len(paragraphs)}
        result[section] = entry
        if len(paragraphs) < 2:
            continue                       # a statement of one paragraph has nothing to be read beside
        system = SYSTEM.replace("{n}", str(MAX_NOTES)).replace("{chars}", str(MAX_NOTE_CHARS))
        try:
            reply = router.call_as(role, system, prompt_for(paragraphs) + "\n\n" + PROTOCOL + "Your JSON object:", 2500, "editor")
        except Exception as exc:           # noqa: BLE001 -- the editor is an addition: the report goes out without it
            entry["error"] = f"{type(exc).__name__}: {str(exc)[:200]}"
            continue
        entry["calls"] = 1
        text = str((reply or {}).get("content") or "")
        match = re.search(r"\{.*\}", text, re.S)
        try:
            data = json.loads(match.group(0)) if match else {}
        except ValueError:
            data = {}
        entry.update(clean(session, data, paragraphs))
    return result


def by_account(result: Dict[str, Any]) -> Dict[str, List[Dict[str, Any]]]:
    out: Dict[str, List[Dict[str, Any]]] = {}
    for entry in result.values():
        for note in entry.get("notes") or []:
            out.setdefault(note["account"], []).append(note)
    return out
